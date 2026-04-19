# =============================================================================
# Notion Daily Digest
# =============================================================================
# Script Name: NotionDailyDigest.py
# Version Description: Shareable Notion digest generator with YAML-based
#                      configuration, per-database filtering, AI briefing,
#                      and Outlook HTML email output.
# Version: 4.0
# Created: Gernette Wright
# Date: 04-19-26
#
# Description:
#   This script pulls tasks from one or more Notion databases, applies
#   per-database display and filter rules, generates AI-assisted summaries,
#   and builds a polished HTML digest for Outlook delivery.
#
# Usage:
#   - Run directly on a Windows machine:
#       python NotionDailyDigest.py
#   - Configure API keys, providers, and database behavior in
#       NotionDigest_Config.yaml
#   - Outlook desktop must be open and signed in when email sending is used
#
# SPDX-License-Identifier: MIT
#
# Copyright (c) 2026 Gernette Wright
#
# This file is part of a repository that uses a split-license model:
# - Source code is licensed under the MIT License
# - Documentation and non-code assets are licensed under CC BY 4.0
#
# See LICENSE, LICENSE-MIT, and LICENSE-CC-BY-4.0 for details.

import win32com.client
import requests
import json
import logging
import sys
import yaml
from pathlib import Path
from datetime import datetime, timedelta


# -----------------------------------------------------------------------------
# CONFIGURATION
# -----------------------------------------------------------------------------

BASE_DIR = Path(__file__).parent
CONFIG_FILE = BASE_DIR / "NotionDigest_Config.yaml"

DEFAULT_DATABASE = {
    "id": "",
    "label": "Default Database",
}

DEFAULT_DATABASE_CONFIG = {
    "display_mode": "task_list",
    "only_open": True,
    "include_statuses": [],
    "exclude_statuses": [],
    "include_priorities": [],
    "due_window_days": None,
    "include_overdue_only": False,
    "max_items": 25,
    "sort_by": "due",
    "sort_order": "asc",
}

DEFAULT_CONFIG = {
    "recipient_email": "",
    "send_mode": "send",
    "reminder_lookahead_mins": 60,
    "reminder_send_mode": "send",
    "keys": {
        "notion": "",
        "groq": [],
        "openrouter": [],
        "google": [],
        "nvidia": [],
    },
    "providers": {
        "groq": True,
        "openrouter": True,
        "google": False,
        "nvidia": False,
    },
    "models": {
        "groq_model": "llama-3.3-70b-versatile",
        "openrouter_model": "meta-llama/llama-3.3-70b-instruct:free",
        "google_model": "gemini-2.0-flash-lite",
        "nvidia_model": "meta/llama-4-maverick-17b-128e-instruct",
    },
    "default_database": DEFAULT_DATABASE,
    "default_database_config": DEFAULT_DATABASE_CONFIG,
    "database_configs": [],
    "logging": {
        "enabled": True,
        "directory": "LOGS",
        "file_name": "notion_digest.log",
    },
}


def load_runtime_config() -> dict:
    if not CONFIG_FILE.exists():
        return dict(DEFAULT_CONFIG)
    try:
        loaded = yaml.safe_load(CONFIG_FILE.read_text(encoding="utf-8")) or {}
        if not isinstance(loaded, dict):
            return dict(DEFAULT_CONFIG)
    except Exception:
        return dict(DEFAULT_CONFIG)

    config = dict(DEFAULT_CONFIG)
    for key, value in loaded.items():
        if isinstance(value, dict) and isinstance(config.get(key), dict):
            merged = dict(config[key])
            merged.update(value)
            config[key] = merged
        else:
            config[key] = value
    return config


def load_key_sections(config: dict) -> dict:
    raw_keys = config.get("keys") or {}
    sections = {"NOTION": [], "NVIDIA": [], "GOOGLE": [], "GROQ": [], "OPENROUTER": []}
    key_map = {
        "NOTION": raw_keys.get("notion"),
        "GROQ": raw_keys.get("groq"),
        "OPENROUTER": raw_keys.get("openrouter"),
        "GOOGLE": raw_keys.get("google"),
        "NVIDIA": raw_keys.get("nvidia"),
    }
    for section_name, value in key_map.items():
        if isinstance(value, list):
            sections[section_name] = [str(item).strip() for item in value if str(item).strip()]
        elif isinstance(value, str) and value.strip():
            sections[section_name] = [value.strip()]
    return sections


def first_key(section_name: str, fallback: str = "") -> str:
    values = API_KEY_SECTIONS.get(section_name, [])
    if values:
        return values[0]
    return fallback


RUNTIME_CONFIG = load_runtime_config()
API_KEY_SECTIONS = load_key_sections(RUNTIME_CONFIG)

NOTION_API_KEY = first_key("NOTION", "")
NOTION_DATABASE_CONFIGS = RUNTIME_CONFIG.get("database_configs") or []
DEFAULT_DATABASE_ENTRY = RUNTIME_CONFIG.get("default_database") or dict(DEFAULT_DATABASE)
DEFAULT_DATABASE_ENTRY_CONFIG = RUNTIME_CONFIG.get("default_database_config") or dict(DEFAULT_DATABASE_CONFIG)

# Email recipient
RECIPIENT_EMAIL = str(RUNTIME_CONFIG.get("recipient_email") or "")
SEND_MODE = str(RUNTIME_CONFIG.get("send_mode") or "send").strip().lower()

# Reminder alerts are currently disabled for this digest.
REMINDER_LOOKAHEAD_MINS = int(RUNTIME_CONFIG.get("reminder_lookahead_mins", 60) or 60)
REMINDER_SEND_MODE = str(RUNTIME_CONFIG.get("reminder_send_mode") or "send").strip().lower()

# AI provider configuration
_PROVIDERS = RUNTIME_CONFIG.get("providers") or {}
_MODELS = RUNTIME_CONFIG.get("models") or {}
PROVIDER_GROQ = bool(_PROVIDERS.get("groq", True))
PROVIDER_OPENROUTER = bool(_PROVIDERS.get("openrouter", True))
PROVIDER_GOOGLE = bool(_PROVIDERS.get("google", False))
PROVIDER_NVIDIA = bool(_PROVIDERS.get("nvidia", False))

GROQ_API_KEY = first_key("GROQ", "")
GROQ_MODEL = str(_MODELS.get("groq_model") or "llama-3.3-70b-versatile")
GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"

OPENROUTER_API_KEY = first_key("OPENROUTER", "")
OPENROUTER_MODEL = str(_MODELS.get("openrouter_model") or "meta-llama/llama-3.3-70b-instruct:free")
OPENROUTER_URL = "https://openrouter.ai/api/v1/chat/completions"

GOOGLE_API_KEY = first_key("GOOGLE", "")
GOOGLE_MODEL = str(_MODELS.get("google_model") or "gemini-2.0-flash-lite")
GOOGLE_URL = "https://generativelanguage.googleapis.com/v1beta/models"

NVIDIA_API_KEY = first_key("NVIDIA", "")
NVIDIA_MODEL = str(_MODELS.get("nvidia_model") or "meta/llama-4-maverick-17b-128e-instruct")
NVIDIA_URL = "https://integrate.api.nvidia.com/v1/chat/completions"

# Logging
_LOGGING = RUNTIME_CONFIG.get("logging") or {}
LOG_ENABLED = bool(_LOGGING.get("enabled", True))
LOGS_DIR = BASE_DIR / str(_LOGGING.get("directory") or "LOGS")
LOG_FILE = LOGS_DIR / str(_LOGGING.get("file_name") or "notion_digest.log")


# -----------------------------------------------------------------------------
# LOGGING
# -----------------------------------------------------------------------------

handlers = []
if LOG_ENABLED:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    handlers.append(logging.FileHandler(LOG_FILE, encoding="utf-8"))
handlers.append(logging.StreamHandler(sys.stdout))
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=handlers,
)
log = logging.getLogger(__name__)


# -----------------------------------------------------------------------------
# AI PROVIDER MANAGER  (mirrors your MultiProviderManager)
# -----------------------------------------------------------------------------

class MultiProviderManager:
    def __init__(self):
        def get_keys(section, fallback):
            return API_KEY_SECTIONS.get(section) or ([fallback] if fallback and "YOUR_" not in fallback else [])

        self.providers = []
        if PROVIDER_GROQ:
            for key in get_keys("GROQ", GROQ_API_KEY):
                self.providers.append(("Groq", key, GROQ_URL, GROQ_MODEL, "openai"))
        if PROVIDER_OPENROUTER:
            for key in get_keys("OPENROUTER", OPENROUTER_API_KEY):
                self.providers.append(("OpenRouter", key, OPENROUTER_URL, OPENROUTER_MODEL, "openai"))
        if PROVIDER_GOOGLE:
            for key in get_keys("GOOGLE", GOOGLE_API_KEY):
                self.providers.append(("Google", key, GOOGLE_URL, GOOGLE_MODEL, "google"))
        if PROVIDER_NVIDIA:
            for key in get_keys("NVIDIA", NVIDIA_API_KEY):
                self.providers.append(("NVIDIA", key, NVIDIA_URL, NVIDIA_MODEL, "openai"))

    def _call_openai_style(self, url, key, model, system, user, max_tokens):
        headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json"}
        payload = {
            "model": model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user",   "content": user},
            ],
            "max_tokens": max_tokens,
            "temperature": 0.5,
            "stream": False,
        }
        response = requests.post(url, headers=headers, json=payload, timeout=60)
        response.raise_for_status()
        return response.json()["choices"][0]["message"]["content"].strip()

    def _call_google(self, key, model, system, user, max_tokens):
        url = f"{GOOGLE_URL}/{model}:generateContent?key={key}"
        payload = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": [{"parts": [{"text": user}]}],
            "generationConfig": {"maxOutputTokens": max_tokens, "temperature": 0.5},
        }
        response = requests.post(url, json=payload, timeout=60)
        response.raise_for_status()
        return response.json()["candidates"][0]["content"]["parts"][0]["text"].strip()

    def call(self, system: str, user: str, max_tokens: int = 800) -> str:
        for (name, key, url, model, style) in self.providers:
            try:
                log.info(f"  Using provider: {name}")
                if style == "google":
                    return self._call_google(key, model, system, user, max_tokens)
                else:
                    return self._call_openai_style(url, key, model, system, user, max_tokens)
            except requests.exceptions.HTTPError as e:
                status = e.response.status_code if e.response is not None else "?"
                if status == 429:
                    log.warning(f"  {name} returned 429 (rate limited), trying next provider...")
                else:
                    log.warning(f"  {name} returned {status}, trying next provider...")
            except Exception as e:
                log.warning(f"  {name} error: {e}, trying next provider...")
        raise RuntimeError("All enabled AI providers failed.")


# -----------------------------------------------------------------------------
# NOTION API HELPERS
# -----------------------------------------------------------------------------

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_API_KEY}",
    "Notion-Version": "2022-06-28",
    "Content-Type": "application/json",
}


def notion_get_database_title(database_id: str, fallback_label: str = "") -> str:
    """Fetch the human-readable title of a Notion database."""
    if fallback_label:
        return fallback_label
    try:
        r = requests.get(
            f"https://api.notion.com/v1/databases/{database_id}",
            headers=NOTION_HEADERS, timeout=15
        )
        r.raise_for_status()
        data = r.json()
        title_parts = data.get("title", [])
        if title_parts:
            return "".join(t.get("plain_text", "") for t in title_parts) or database_id
    except Exception as e:
        log.warning(f"Could not fetch title for {database_id}: {e}")
    return database_id


def normalize_database_configs() -> list:
    """Normalize per-database config entries and fill safe defaults."""
    base_defaults = dict(DEFAULT_DATABASE_CONFIG)
    if isinstance(DEFAULT_DATABASE_ENTRY_CONFIG, dict):
        base_defaults.update(DEFAULT_DATABASE_ENTRY_CONFIG)

    raw_entries = list(NOTION_DATABASE_CONFIGS)
    if not raw_entries:
        default_entry = {}
        if isinstance(DEFAULT_DATABASE_ENTRY, dict):
            default_entry.update(DEFAULT_DATABASE_ENTRY)
        if str(default_entry.get("id") or "").strip():
            raw_entries = [default_entry]

    normalized = []
    for entry in raw_entries:
        if not isinstance(entry, dict):
            continue
        merged_entry = dict(base_defaults)
        merged_entry.update(entry)
        db_id = str(merged_entry.get("id") or "").strip()
        if not db_id:
            continue
        normalized.append({
            "id": db_id,
            "label": str(merged_entry.get("label") or "").strip(),
            "display_mode": str(merged_entry.get("display_mode") or "task_list").strip().lower(),
            "only_open": bool(merged_entry.get("only_open", True)),
            "include_statuses": [str(v).strip() for v in (merged_entry.get("include_statuses") or []) if str(v).strip()],
            "exclude_statuses": [str(v).strip() for v in (merged_entry.get("exclude_statuses") or []) if str(v).strip()],
            "include_priorities": [str(v).strip() for v in (merged_entry.get("include_priorities") or []) if str(v).strip()],
            "due_window_days": merged_entry.get("due_window_days"),
            "include_overdue_only": bool(merged_entry.get("include_overdue_only", False)),
            "max_items": int(merged_entry.get("max_items", 25) or 0),
            "sort_by": str(merged_entry.get("sort_by") or "due").strip().lower(),
            "sort_order": str(merged_entry.get("sort_order") or "asc").strip().lower(),
        })
    return normalized


def sort_tasks(tasks: list, sort_by: str = "due", sort_order: str = "asc") -> list:
    """Sort tasks for display."""
    reverse = sort_order == "desc"
    today_floor = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    priority_rank = {"high": 0, "medium": 1, "normal": 2, "low": 3, "": 4}

    def sort_key(task: dict):
        if sort_by == "priority":
            return (priority_rank.get(str(task.get("priority", "")).lower(), 99), task.get("title", "").lower())
        if sort_by == "status":
            return (str(task.get("status", "")).lower(), task.get("title", "").lower())
        if sort_by == "title":
            return (task.get("title", "").lower(),)
        due_value = task.get("due") or (today_floor + timedelta(days=3650))
        return (due_value, task.get("title", "").lower())

    return sorted(tasks, key=sort_key, reverse=reverse)


def filter_tasks_for_database(tasks: list, config: dict) -> list:
    """Apply per-database display filters."""
    include_statuses = {v.lower() for v in config.get("include_statuses", [])}
    exclude_statuses = {v.lower() for v in config.get("exclude_statuses", [])}
    include_priorities = {v.lower() for v in config.get("include_priorities", [])}
    due_window_days = config.get("due_window_days")
    today_floor = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    due_cutoff = None
    if due_window_days not in (None, ""):
        try:
            due_cutoff = today_floor + timedelta(days=int(due_window_days))
        except Exception:
            due_cutoff = None

    filtered = []
    for task in tasks:
        status = str(task.get("status") or "").lower()
        priority = str(task.get("priority") or "").lower()

        if config.get("only_open", True) and task.get("done"):
            continue

        if include_statuses and status not in include_statuses:
            continue
        if exclude_statuses and status in exclude_statuses:
            continue
        if include_priorities and priority not in include_priorities:
            continue
        if config.get("include_overdue_only") and not task.get("overdue"):
            continue
        if due_cutoff is not None:
            due_value = task.get("due")
            if not due_value or due_value > due_cutoff:
                continue

        filtered.append(task)

    return filtered


def notion_query_database(database_id: str) -> list:
    """Pull all pages from a Notion database (handles pagination)."""
    pages = []
    url     = f"https://api.notion.com/v1/databases/{database_id}/query"
    payload = {"page_size": 100}
    while True:
        try:
            r = requests.post(url, headers=NOTION_HEADERS, json=payload, timeout=20)
            r.raise_for_status()
            data = r.json()
            pages.extend(data.get("results", []))
            if not data.get("has_more"):
                break
            payload["start_cursor"] = data["next_cursor"]
        except Exception as e:
            log.error(f"Failed to query database {database_id}: {e}")
            break
    return pages


def extract_prop(props: dict, key: str):
    """
    Safely extract a value from a Notion properties dict.
    Handles: title, rich_text, select, multi_select, status,
             date, checkbox, number, url, people, formula.
    Returns a plain string/value or None.
    """
    prop = props.get(key)
    if not prop:
        # Case-insensitive fallback
        for k, v in props.items():
            if k.lower() == key.lower():
                prop = v
                break
    if not prop:
        return None

    ptype = prop.get("type", "")

    if ptype == "title":
        parts = prop.get("title", [])
        return "".join(p.get("plain_text", "") for p in parts).strip() or None

    if ptype == "rich_text":
        parts = prop.get("rich_text", [])
        return "".join(p.get("plain_text", "") for p in parts).strip() or None

    if ptype == "select":
        sel = prop.get("select")
        return sel.get("name") if sel else None

    if ptype == "multi_select":
        items = prop.get("multi_select", [])
        return ", ".join(i.get("name", "") for i in items) or None

    if ptype == "status":
        sel = prop.get("status")
        return sel.get("name") if sel else None

    if ptype == "date":
        d = prop.get("date")
        if d:
            return d.get("start")
        return None

    if ptype == "checkbox":
        return prop.get("checkbox")

    if ptype == "number":
        return prop.get("number")

    if ptype == "url":
        return prop.get("url")

    if ptype == "people":
        people = prop.get("people", [])
        names = [p.get("name", "") for p in people]
        return ", ".join(n for n in names if n) or None

    if ptype == "formula":
        formula = prop.get("formula", {})
        ftype = formula.get("type", "")
        return formula.get(ftype)

    return None


def smart_title(props: dict) -> str:
    """Find the title of a Notion page regardless of property naming."""
    for key, val in props.items():
        if val.get("type") == "title":
            parts = val.get("title", [])
            text = "".join(p.get("plain_text", "") for p in parts).strip()
            if text:
                return text
    return "(Untitled)"


def smart_status(props: dict) -> str:
    """Find the most likely status property."""
    for candidate in ["Status", "status", "State", "state", "Stage", "stage"]:
        v = extract_prop(props, candidate)
        if v:
            return v
    return "Unknown"


def smart_due(props: dict):
    """Find the most likely due date property. Returns datetime or None."""
    for candidate in ["Due", "Due Date", "due_date", "Deadline", "Date", "date"]:
        v = extract_prop(props, candidate)
        if v:
            try:
                return datetime.fromisoformat(v[:10])
            except Exception:
                pass
    return None


def smart_priority(props: dict) -> str:
    """Find the most likely priority property."""
    for candidate in ["Priority", "priority", "Urgency", "urgency", "Importance"]:
        v = extract_prop(props, candidate)
        if v:
            return str(v)
    return ""


def smart_remind(props: dict):
    """Find a Notion reminder/remind date property. Returns datetime or None."""
    for candidate in ["Remind", "Reminder", "remind", "reminder",
                      "Alert", "alert", "Notify", "notify",
                      "Reminder Date", "reminder_date", "Remind At", "remind_at"]:
        v = extract_prop(props, candidate)
        if v and isinstance(v, str):
            try:
                return datetime.fromisoformat(v.replace("Z", ""))
            except Exception:
                pass
    return None


def is_done(status: str) -> bool:
    """Return True if a status string indicates completion."""
    done_keywords = ["done", "complete", "completed", "closed", "finished",
                     "resolved", "archived", "cancelled", "canceled", "won't do"]
    return status.lower() in done_keywords


def parse_tasks(pages: list, db_id: str, db_label: str) -> list:
    """
    Convert raw Notion pages into a normalized task list.
    Each task: {title, status, due, priority, db_label, url, done, overdue, due_today, due_week}
    """
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    week  = today + timedelta(days=7)
    tasks = []
    for page in pages:
        props    = page.get("properties", {})
        title    = smart_title(props)
        status   = smart_status(props)
        due      = smart_due(props)
        priority = smart_priority(props)
        remind   = smart_remind(props)
        url      = page.get("url", "")
        done     = is_done(status)

        # Recency: was it completed in the last 24h?
        last_edited = page.get("last_edited_time", "")
        recently_done = False
        if done and last_edited:
            try:
                edited_dt = datetime.fromisoformat(last_edited.replace("Z", "+00:00")).replace(tzinfo=None)
                recently_done = (datetime.now() - edited_dt) < timedelta(weeks=2)
            except Exception:
                pass

        overdue      = bool(due and not done and due < today)
        due_today    = bool(due and not done and due == today)
        due_week     = bool(due and not done and today < due <= week)
        remind_soon  = bool(remind and not done and
                            remind >= datetime.now() and
                            remind <= datetime.now() + timedelta(minutes=REMINDER_LOOKAHEAD_MINS))
        remind_today = bool(remind and not done and
                            remind.date() == datetime.now().date() if remind else False)

        tasks.append({
            "title":        title,
            "status":       status,
            "due":          due,
            "remind":       remind,
            "priority":     priority,
            "db_id":        db_id,
            "db_label":     db_label,
            "url":          url,
            "done":         done,
            "recently_done": recently_done,
            "overdue":      overdue,
            "due_today":    due_today,
            "due_week":     due_week,
            "remind_soon":  remind_soon,
            "remind_today": remind_today,
        })
    return tasks


# -----------------------------------------------------------------------------
# AI ANALYSIS
# -----------------------------------------------------------------------------

def build_ai_briefing(tasks: list, ai: MultiProviderManager) -> str:
    """Ask AI to generate a smart briefing based on the task snapshot."""
    open_tasks     = [t for t in tasks if not t["done"]]
    overdue        = [t for t in open_tasks if t["overdue"]]
    due_today_list = [t for t in open_tasks if t["due_today"]]
    due_week_list  = [t for t in open_tasks if t["due_week"]]

    snapshot_lines = []
    for t in open_tasks[:40]:  # Cap to avoid token overflow
        due_str = t["due"].strftime("%b %d") if t["due"] else "no due date"
        flags   = []
        if t["overdue"]:   flags.append("OVERDUE")
        if t["due_today"]: flags.append("DUE TODAY")
        if t["due_week"]:  flags.append("due this week")
        flag_str = f" [{', '.join(flags)}]" if flags else ""
        snapshot_lines.append(
            f"- [{t['db_label']}] {t['title']} | Status: {t['status']} | Due: {due_str} | Priority: {t['priority'] or 'none'}{flag_str}"
        )

    if not snapshot_lines:
        return "All tasks appear to be complete. Nothing outstanding at this time."

    snapshot = "\n".join(snapshot_lines)
    system = (
        "You are a sharp executive assistant for Gernette Wright, a senior cybersecurity professional. "
        "Gernette is organized and decisive -- she wants clarity, not fluff. "
        "Your job is to analyze her Notion task list and produce a concise, actionable briefing. "
        "Write in second person ('You have...', 'Your top priority...'). "
        "Be direct. No bullet walls. Group insights naturally. 150 words max."
    )
    user = (
        f"Today is {datetime.now().strftime('%A, %B %d, %Y')}.\n"
        f"Task snapshot ({len(open_tasks)} open tasks):\n{snapshot}\n\n"
        f"Summary stats: {len(overdue)} overdue, {len(due_today_list)} due today, {len(due_week_list)} due this week.\n\n"
        "Write a crisp daily briefing: what Gernette should focus on first, what's at risk, "
        "and any patterns worth flagging (stalled tasks, clusters of overdue work, etc.)."
    )
    try:
        return ai.call(system, user, max_tokens=300)
    except Exception as e:
        log.warning(f"AI briefing failed: {e}")
        return (f"Could not generate AI briefing ({e}). "
                f"You have {len(overdue)} overdue tasks and {len(due_today_list)} due today.")


def build_ai_actions(tasks: list, ai: MultiProviderManager) -> str:
    """Ask AI to generate 3-5 specific, prioritized next actions."""
    open_tasks = [t for t in tasks if not t["done"]]
    if not open_tasks:
        return "No open tasks found -- looks like you're all caught up!"

    lines = []
    for t in open_tasks[:30]:
        due_str = t["due"].strftime("%b %d") if t["due"] else "no due date"
        flags   = []
        if t["overdue"]:   flags.append("OVERDUE")
        if t["due_today"]: flags.append("DUE TODAY")
        lines.append(f"- {t['title']} | {t['db_label']} | {t['status']} | Due: {due_str} | {', '.join(flags)}")

    snapshot = "\n".join(lines)
    system = (
        "You are an executive assistant for Gernette Wright. "
        "Generate a numbered list of 3 to 5 specific, actionable next steps based on her open tasks. "
        "Prioritize overdue items and due-today items first. "
        "Each action should be one sentence, concrete, and immediately actionable. "
        "No preamble. No closing remarks. Just the numbered list."
    )
    user = (
        f"Today: {datetime.now().strftime('%A, %B %d, %Y')}\n"
        f"Open tasks:\n{snapshot}\n\n"
        "List 3-5 prioritized next actions."
    )
    try:
        return ai.call(system, user, max_tokens=250)
    except Exception as e:
        log.warning(f"AI actions failed: {e}")
        return "Could not generate AI action items."


# -----------------------------------------------------------------------------
# HTML EMAIL BUILDER  (matches your NAVY/GOLD design system)
# -----------------------------------------------------------------------------

NAVY     = "#0D2B55"
GOLD     = "#C9A84C"
WHITE    = "#FFFFFF"
BG       = "#F0F4FA"
BORDER   = "#D0DAE8"
MUTED    = "#5A6E87"
DARK     = "#1C2B40"
RED      = "#CC0000"
RED_BG   = "#FDECEA"
AMBER    = "#E67E00"
AMBER_BG = "#FFF8EE"
GREEN    = "#155724"
GREEN_BG = "#D4EDDA"
SUBTLE   = "#B7C4D8"
F        = "font-family:Arial,sans-serif;"


def _tbl(content, width="100%", bg="", style=""):
    bg_attr = f' bgcolor="{bg}"' if bg else ""
    return (f'<table width="{width}" cellpadding="0" cellspacing="0" border="0"{bg_attr} '
            f'style="border-collapse:collapse;{style}">{content}</table>')

def _row(cells): return f"<tr>{cells}</tr>"

def _cell(content, bg="", pad="0", style="", align="left", width=""):
    bg_attr = f' bgcolor="{bg}"' if bg else ""
    w_attr  = f' width="{width}"' if width else ""
    return f'<td{bg_attr}{w_attr} align="{align}" style="padding:{pad};{style}">{content}</td>'

def _sec_lbl(text):
    return _tbl(_row(_cell(
        text,
        style=f"{F}font-size:10px;font-weight:bold;text-transform:uppercase;"
              f"letter-spacing:1px;color:{GOLD};padding-bottom:8px;"
    )))

def _wcard(content, mb=14):
    return _tbl(
        _row(_cell(content, bg=WHITE, pad="18px 20px")),
        style=f"border:1px solid {BORDER};margin-bottom:{mb}px;"
    )

def _left_stripe(stripe_color, title, body_html, mb=6):
    return _tbl(_row(
        _cell("&nbsp;", bg=stripe_color, width="5", style="width:5px;font-size:1px;") +
        _cell(
            f'<p style="margin:0 0 3px 0;{F}font-size:10px;font-weight:bold;color:{NAVY};'
            f'text-transform:uppercase;">{title}</p>{body_html}',
            bg=WHITE, pad="6px 10px"
        )
    ), style=f"border:1px solid {BORDER};margin-bottom:{mb}px;")

def _pill(text, fg, bg, border):
    return (f'<span style="{F}font-size:10px;font-weight:bold;color:{fg};'
            f'background:{bg};border:1px solid {border};'
            f'padding:1px 6px;display:inline-block;">{text}</span>')

def _status_pill(status: str) -> str:
    sl = status.lower()
    if any(k in sl for k in ["done", "complete", "closed", "finished"]):
        return _pill(status, GREEN, GREEN_BG, "#28A745")
    if any(k in sl for k in ["in progress", "in-progress", "active", "doing"]):
        return _pill(status, "#004085", "#CCE5FF", "#B8DAFF")
    if any(k in sl for k in ["blocked", "on hold", "paused", "waiting"]):
        return _pill(status, "#721C24", RED_BG, RED)
    if any(k in sl for k in ["not started", "todo", "to do", "backlog", "planned"]):
        return _pill(status, MUTED, "#F0F4FA", BORDER)
    return _pill(status, DARK, "#F0F4FA", BORDER)

def _priority_pill(priority: str) -> str:
    if not priority:
        return ""
    pl = priority.lower()
    if any(k in pl for k in ["high", "urgent", "critical", "p1", "p0"]):
        return _pill(priority, RED, RED_BG, RED)
    if any(k in pl for k in ["medium", "normal", "p2"]):
        return _pill(priority, AMBER, AMBER_BG, AMBER)
    if any(k in pl for k in ["low", "p3", "p4"]):
        return _pill(priority, GREEN, GREEN_BG, "#28A745")
    return _pill(priority, MUTED, "#F0F4FA", BORDER)


def build_task_table(tasks: list, show_database: bool = True) -> str:
    """Build the main task table HTML."""
    open_tasks = [t for t in tasks if not t["done"]]
    if not open_tasks:
        return f'<p style="{F}font-size:12px;color:{MUTED};font-style:italic;">No open tasks found.</p>'

    # Sort: overdue first, then due today, then due this week, then no date
    def sort_key(t):
        if t["overdue"]:   return (0, t["due"] or datetime.max)
        if t["due_today"]: return (1, t["due"] or datetime.max)
        if t["due_week"]:  return (2, t["due"] or datetime.max)
        if t["due"]:       return (3, t["due"])
        return (4, datetime.max)

    open_tasks.sort(key=sort_key)

    header_cells = [
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;">Task</td>'
    ]
    if show_database:
        header_cells.append(
            f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 8px;white-space:nowrap;" width="98">Database</td>'
        )
    header_cells.extend([
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 8px;white-space:nowrap;" width="90">Status</td>',
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 8px;white-space:nowrap;" width="62">Due</td>',
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 8px;white-space:nowrap;" width="76">Priority</td>',
    ])
    header = f'<tr bgcolor="{NAVY}">{"".join(header_cells)}</tr>'

    rows = ""
    for i, t in enumerate(open_tasks):
        row_bg = WHITE if i % 2 == 0 else "#F7FAFF"

        # Due date display
        if t["due"]:
            due_str = t["due"].strftime("%b %d")
        else:
            due_str = "&mdash;"

        # Row flag
        if t["overdue"]:
            flag = f'&nbsp;<span style="{F}font-size:9px;font-weight:bold;color:{RED};">OVERDUE</span>'
            due_color = RED
        elif t["due_today"]:
            flag = f'&nbsp;<span style="{F}font-size:9px;font-weight:bold;color:{AMBER};">TODAY</span>'
            due_color = AMBER
        else:
            flag = ""
            due_color = MUTED

        title_html = (
            f'<a href="{t["url"]}" style="color:{NAVY};text-decoration:none;">{t["title"]}</a>'
            if t["url"] else
            f'<span style="color:{NAVY};">{t["title"]}</span>'
        )

        rows += (
            f'<tr bgcolor="{row_bg}">'
            f'<td style="{F}font-size:12px;color:{DARK};padding:7px 8px;vertical-align:top;">{title_html}{flag}</td>'
        )
        if show_database:
            rows += (
                f'<td style="{F}font-size:11px;color:{MUTED};padding:7px 8px;vertical-align:top;white-space:nowrap;">'
                f'{t["db_label"]}</td>'
            )
        rows += (
            f'<td style="padding:7px 8px;vertical-align:top;white-space:nowrap;">{_status_pill(t["status"])}</td>'
            f'<td style="{F}font-size:11px;color:{due_color};padding:7px 8px;vertical-align:top;white-space:nowrap;font-weight:{"bold" if t["overdue"] or t["due_today"] else "normal"};">{due_str}</td>'
            f'<td style="padding:7px 8px;vertical-align:top;white-space:nowrap;">{_priority_pill(t["priority"])}</td>'
            f'</tr>'
        )

    return (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" '
        f'style="border-collapse:collapse;">'
        f'{header}{rows}</table>'
    )


def build_action_items_block(tasks: list) -> str:
    """Build the ACTION ITEMS block: overdue + due today."""
    overdue    = [t for t in tasks if t["overdue"] and not t["done"]]
    due_today  = [t for t in tasks if t["due_today"] and not t["done"]]

    if not overdue and not due_today:
        return f'<p style="{F}font-size:12px;color:{GREEN};font-weight:bold;">Nothing overdue. All clear!</p>'

    html = ""
    if overdue:
        html += f'<p style="margin:0 0 6px 0;{F}font-size:12px;font-weight:bold;color:{RED};">Overdue ({len(overdue)})</p>'
        for t in overdue:
            days_late = (datetime.now().replace(hour=0, minute=0, second=0, microsecond=0) - t["due"]).days
            html += (
                f'<p style="margin:2px 0;{F}font-size:12px;color:{DARK};">'
                f'&bull; <b>{t["title"]}</b> <span style="color:{RED};">'
                f'&mdash; {days_late}d overdue</span> '
                f'<span style="color:{MUTED};">({t["db_label"]})</span></p>'
            )
    if due_today:
        html += f'<p style="margin:{"10px" if overdue else "0"} 0 6px 0;{F}font-size:12px;font-weight:bold;color:{AMBER};">Due Today ({len(due_today)})</p>'
        for t in due_today:
            html += (
                f'<p style="margin:2px 0;{F}font-size:12px;color:{DARK};">'
                f'&bull; <b>{t["title"]}</b> '
                f'<span style="color:{MUTED};">({t["db_label"]})</span></p>'
            )
    return html


def build_db_breakdown(tasks: list, database_configs: list) -> str:
    """Per-database mini-summary with counts."""
    if not tasks:
        return f'<p style="{F}font-size:12px;color:{MUTED};font-style:italic;">No databases found.</p>'

    html = ""
    for config in database_configs:
        if config.get("display_mode") == "skip":
            continue
        db_task_list = [t for t in tasks if t["db_id"] == config["id"]]
        db_task_list = filter_tasks_for_database(db_task_list, config)
        if not db_task_list:
            continue
        db_label = config["label"]
        total    = len(db_task_list)
        done     = sum(1 for t in db_task_list if t["done"])
        open_ct  = total - done
        overdue  = sum(1 for t in db_task_list if t["overdue"])
        pct      = int((done / total) * 100) if total else 0

        # Mini progress bar
        bar_filled = f'<td width="{pct}" bgcolor="{GOLD}" style="height:6px;"></td>' if pct > 0 else ""
        bar_empty  = f'<td bgcolor="{BORDER}" style="height:6px;"></td>'
        progress   = (
            f'<table width="120" cellpadding="0" cellspacing="0" border="0" '
            f'style="border-collapse:collapse;margin-top:4px;">'
            f'<tr>{bar_filled}{bar_empty}</tr></table>'
        )

        overdue_badge = (
            f' &nbsp;<span style="{F}font-size:9px;font-weight:bold;color:{RED};">{overdue} OVERDUE</span>'
            if overdue else ""
        )

        html += (
            f'<table width="100%" cellpadding="0" cellspacing="0" border="0" '
            f'style="border-collapse:collapse;border:1px solid {BORDER};margin-bottom:6px;">'
            f'<tr>'
            f'<td bgcolor="{WHITE}" style="padding:8px 12px;">'
            f'<p style="margin:0;{F}font-size:12px;font-weight:bold;color:{NAVY};">{db_label}{overdue_badge}</p>'
            f'<p style="margin:2px 0 0 0;{F}font-size:11px;color:{MUTED};">'
            f'{open_ct} open &middot; {done} done &middot; {pct}% complete</p>'
            f'{progress}'
            f'</td>'
            f'</tr></table>'
        )
    return html


def build_database_detail_summary(tasks: list) -> str:
    """Detailed per-database summary for summary mode."""
    total = len(tasks)
    done = sum(1 for t in tasks if t["done"])
    open_ct = total - done
    overdue = sum(1 for t in tasks if t["overdue"])
    due_today = sum(1 for t in tasks if t["due_today"])
    due_week = sum(1 for t in tasks if t["due_week"])
    remind_ct = sum(1 for t in tasks if t.get("remind") and not t["done"])
    pct = int((done / total) * 100) if total else 0

    status_counts = {}
    priority_counts = {}
    for task in tasks:
        status = str(task.get("status") or "Unknown")
        priority = str(task.get("priority") or "None")
        status_counts[status] = status_counts.get(status, 0) + 1
        priority_counts[priority] = priority_counts.get(priority, 0) + 1

    status_line = ", ".join(
        f"{name}: {count}" for name, count in sorted(status_counts.items(), key=lambda item: item[0].lower())
    ) or "None"
    priority_line = ", ".join(
        f"{name}: {count}" for name, count in sorted(priority_counts.items(), key=lambda item: item[0].lower())
    ) or "None"

    return (
        f'<p style="margin:0 0 8px 0;{F}font-size:12px;color:{DARK};">'
        f'<b>{open_ct}</b> open &middot; <b>{done}</b> done &middot; <b>{pct}% complete</b> '
        f'&middot; <b style="color:{RED};">{overdue}</b> overdue &middot; '
        f'<b style="color:{AMBER};">{due_today}</b> due today &middot; '
        f'<b>{due_week}</b> due this week &middot; <b>{remind_ct}</b> reminders</p>'
        f'<p style="margin:0 0 6px 0;{F}font-size:11px;color:{MUTED};"><b>Status:</b> {status_line}</p>'
        f'<p style="margin:0;{F}font-size:11px;color:{MUTED};"><b>Priority:</b> {priority_line}</p>'
    )


def build_database_sections(tasks: list, database_configs: list) -> str:
    """Render dedicated sections per database based on display mode."""
    html = ""
    for config in database_configs:
        if config.get("display_mode") == "skip":
            continue

        db_tasks = [t for t in tasks if t["db_id"] == config["id"]]
        db_tasks = filter_tasks_for_database(db_tasks, config)
        db_tasks = sort_tasks(db_tasks, config.get("sort_by", "due"), config.get("sort_order", "asc"))
        if not db_tasks:
            continue

        mode = config.get("display_mode", "task_list")
        label = config.get("label") or config["id"]
        if mode == "task_summary":
            section_body = build_database_detail_summary(db_tasks)
            html += _wcard(_sec_lbl(f"{label} Summary") + section_body)
            continue

        open_tasks = [t for t in db_tasks if not t["done"]]
        max_items = config.get("max_items", 0)
        if max_items and max_items > 0:
            open_tasks = open_tasks[:max_items]

        overview = build_database_detail_summary(db_tasks)
        table = build_task_table(open_tasks, show_database=False)
        html += _wcard(_sec_lbl(f"{label} Tasks ({len(open_tasks)})") + overview + table)

    if not html:
        return _wcard(
            _sec_lbl("Database Sections") +
            f'<p style="{F}font-size:12px;color:{MUTED};font-style:italic;">No database sections are configured for display.</p>'
        )
    return html


def build_completed_block(tasks: list) -> str:
    """Tasks completed in the last 2 weeks."""
    recent = [t for t in tasks if t["done"] and t["recently_done"]]
    if not recent:
        return f'<p style="{F}font-size:12px;color:{MUTED};font-style:italic;">No tasks completed in the last 2 weeks.</p>'

    html = ""
    for t in recent:
        html += (
            f'<p style="margin:2px 0;{F}font-size:12px;color:{DARK};">'
            f'&#10003; <b>{t["title"]}</b> '
            f'<span style="color:{MUTED};">({t["db_label"]})</span></p>'
        )
    return html


def build_reminders_section(tasks: list) -> str:
    """Build the @Remind section: tasks with reminders set, grouped by timing."""
    open_tasks   = [t for t in tasks if not t["done"]]
    remind_tasks = [t for t in open_tasks if t.get("remind")]

    if not remind_tasks:
        return (f'<p style="{F}font-size:12px;color:{MUTED};font-style:italic;">' 
                f'No @remind dates found on open tasks. ' 
                f'Add a "Reminder" or "Remind" date property in Notion to surface them here.</p>')

    # Sort: soonest first
    remind_tasks.sort(key=lambda t: t["remind"])

    firing_soon  = [t for t in remind_tasks if t.get("remind_soon")]
    today_group  = [t for t in remind_tasks if t.get("remind_today") and not t.get("remind_soon")]
    future_group = [t for t in remind_tasks if not t.get("remind_today") and not t.get("remind_soon")]

    html = ""

    if firing_soon:
        html += (f'<p style="margin:0 0 6px 0;{F}font-size:12px;font-weight:bold;color:{RED};">' 
                 f'Firing Now ({len(firing_soon)})</p>')
        for t in firing_soon:
            remind_str = t["remind"].strftime("%I:%M %p")
            html += (
                f'<table width="100%" cellpadding="0" cellspacing="0" border="0" ' 
                f'style="border-collapse:collapse;border:2px solid {RED};background:{RED_BG};margin-bottom:4px;">' 
                f'<tr>' 
                f'<td width="6" bgcolor="{RED}" style="width:6px;font-size:1px;">&nbsp;</td>' 
                f'<td style="padding:6px 10px;">' 
                f'<p style="margin:0;{F}font-size:12px;font-weight:bold;color:{DARK};">&#9734; {t["title"]}</p>' 
                f'<p style="margin:2px 0 0 0;{F}font-size:11px;color:{RED};">Reminder at {remind_str} &middot; {t["db_label"]}</p>' 
                f'</td></tr></table>'
            )

    if today_group:
        html += (f'<p style="margin:{"10px" if firing_soon else "0"} 0 6px 0;' 
                 f'{F}font-size:12px;font-weight:bold;color:{AMBER};">Later Today ({len(today_group)})</p>')
        for t in today_group:
            remind_str = t["remind"].strftime("%I:%M %p")
            html += (
                f'<p style="margin:2px 0;{F}font-size:12px;color:{DARK};">' 
                f'&#9675; <b>{t["title"]}</b> ' 
                f'<span style="color:{AMBER};">&mdash; {remind_str}</span> ' 
                f'<span style="color:{MUTED};">({t["db_label"]})</span></p>'
            )

    if future_group:
        html += (f'<p style="margin:{"10px" if firing_soon or today_group else "0"} 0 6px 0;' 
                 f'{F}font-size:12px;font-weight:bold;color:{NAVY};">Upcoming Reminders ({len(future_group)})</p>')
        for t in future_group:
            remind_str = t["remind"].strftime("%b %d, %I:%M %p")
            html += (
                f'<p style="margin:2px 0;{F}font-size:12px;color:{DARK};">' 
                f'&#9675; <b>{t["title"]}</b> ' 
                f'<span style="color:{MUTED};">&mdash; {remind_str} &middot; {t["db_label"]}</span></p>'
            )

    return html


def send_reminder_alerts(tasks: list, outlook):
    """
    Send a separate Outlook reminder email for tasks whose @remind fires within
    REMINDER_LOOKAHEAD_MINS. Designed to run on every script execution so Task
    Scheduler can call it hourly for timely alerts.
    """
    firing = [t for t in tasks if t.get("remind_soon") and not t["done"]]
    if not firing:
        log.info("No reminders firing in the next window -- no alert email sent.")
        return

    now      = datetime.now()
    time_str = now.strftime("%I:%M %p")
    subject  = f"Notion Reminder - {len(firing)} task{'s' if len(firing) > 1 else ''} - {time_str}"

    rows = ""
    for i, t in enumerate(firing):
        row_bg     = WHITE if i % 2 == 0 else "#F7FAFF"
        remind_str = t["remind"].strftime("%I:%M %p")
        due_str    = t["due"].strftime("%b %d") if t["due"] else "&mdash;"
        title_html = (f'<a href="{t["url"]}" style="color:{NAVY};font-weight:bold;text-decoration:none;">{t["title"]}</a>'
                      if t["url"] else f'<b>{t["title"]}</b>')
        rows += (
            f'<tr bgcolor="{row_bg}">' 
            f'<td style="{F}font-size:12px;color:{DARK};padding:7px 10px;">{title_html}</td>' 
            f'<td style="{F}font-size:11px;color:{MUTED};padding:7px 10px;">{t["db_label"]}</td>' 
            f'<td style="{F}font-size:11px;font-weight:bold;color:{RED};padding:7px 10px;">{remind_str}</td>' 
            f'<td style="{F}font-size:11px;color:{MUTED};padding:7px 10px;">{due_str}</td>' 
            f'<td style="padding:7px 10px;">{_status_pill(t["status"])}</td>' 
            f'</tr>'
        )

    header_row = (
        f'<tr bgcolor="{NAVY}">' 
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;">Task</td>' 
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;" width="110">Database</td>' 
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;" width="90">Reminder</td>' 
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;" width="80">Due</td>' 
        f'<td style="{F}font-size:11px;font-weight:bold;color:{GOLD};padding:6px 10px;" width="90">Status</td>' 
        f'</tr>'
    )
    table = (f'<table width="100%" cellpadding="0" cellspacing="0" border="0" ' 
             f'style="border-collapse:collapse;">{header_row}{rows}</table>')

    body = (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="{BG}">' 
        f'<tr><td>' 
        f'<table width="640" align="center" cellpadding="0" cellspacing="0" border="0" bgcolor="{BG}">' 
        f'<tr><td style="padding:20px 16px;">' 
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="{RED}" ' 
        f'style="border-collapse:collapse;margin-bottom:14px;">' 
        f'<tr><td style="padding:18px 24px;">' 
        f'<p style="margin:0 0 4px 0;{F}font-size:20px;font-weight:bold;color:{WHITE};">&#9734; Notion Reminders Firing Now</p>' 
        f'<p style="margin:0;{F}font-size:12px;color:#FFD0D0;">{now.strftime("%A, %B %-d, %Y")} &middot; {time_str}</p>' 
        f'</td></tr></table>' 
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" ' 
        f'style="border-collapse:collapse;border:1px solid {BORDER};margin-bottom:14px;">' 
        f'<tr><td bgcolor="{WHITE}" style="padding:16px 18px;">' 
        f'<p style="margin:0 0 10px 0;{F}font-size:10px;font-weight:bold;text-transform:uppercase;' 
        f'letter-spacing:1px;color:{GOLD};">Tasks Requiring Attention</p>' 
        f'{table}' 
        f'</td></tr></table>' 
        f'<p style="margin:0;{F}font-size:10px;color:{MUTED};text-align:center;">' 
        f'Notion Reminder Alert &nbsp;&middot;&nbsp; {time_str} &nbsp;&middot;&nbsp; ' 
        f'Set via Notion @remind date property</p>' 
        f'</td></tr></table>' 
        f'</td></tr></table>'
    )

    try:
        namespace = outlook.GetNamespace("MAPI")
        mail = outlook.CreateItem(0)
        if RECIPIENT_EMAIL:
            mail.To = RECIPIENT_EMAIL
        else:
            accounts = namespace.Accounts
            if accounts.Count > 0:
                mail.To = accounts.Item(1).SmtpAddress
        mail.Subject    = subject
        mail.HTMLBody   = body
        mail.Importance = 2  # olImportanceHigh
        if REMINDER_SEND_MODE == "send":
            mail.Send()
            log.info(f"Reminder alert sent: {len(firing)} task(s) firing now.")
        else:
            mail.Save()
            log.info(f"Reminder alert saved to Drafts: {len(firing)} task(s).")
    except Exception as e:
        log.error(f"Reminder alert send failed: {e}")


def build_html_email(tasks: list, ai_briefing: str, ai_actions: str, database_configs: list) -> str:
    """Assemble the full HTML email body."""
    now      = datetime.now()
    weekday  = now.strftime("%A")
    month    = now.strftime("%B")
    day      = str(int(now.strftime("%d")))
    year     = now.strftime("%Y")
    time_str = now.strftime("%I:%M %p")
    hour     = now.hour
    greeting = ("Good Morning, Gernette" if hour < 12 else
                "Good Afternoon, Gernette" if hour < 17 else
                "Good Evening, Gernette")

    open_tasks  = [t for t in tasks if not t["done"]]
    overdue_ct  = sum(1 for t in open_tasks if t["overdue"])
    today_ct    = sum(1 for t in open_tasks if t["due_today"])
    week_ct     = sum(1 for t in open_tasks if t["due_week"])
    total_open  = len(open_tasks)
    total_done  = sum(1 for t in tasks if t["done"])

    # HEADER
    header = _tbl(
        _row(_cell(
            f'<p style="margin:0 0 4px 0;{F}font-size:22px;font-weight:bold;color:{WHITE};">'
            f'{greeting}</p>'
            f'<p style="margin:0;{F}font-size:13px;color:{GOLD};">'
            f'{weekday}, {month} {day}, {year} &nbsp;&middot;&nbsp; {time_str} &nbsp;&middot;&nbsp; Notion Task Digest'
            f'</p>',
            bg=NAVY, pad="24px 28px"
        ))
    )

    # SUMMARY STATS
    CELL_BLU = "#D6E4F0"
    CELL_WH  = "#FFFFFF"
    CELL_BDR = "#B5D4F4"
    LBL_COL  = "#185FA5"

    def _dash_cell(number, label, bg, is_last=False, num_color=NAVY):
        border = "" if is_last else f"border-right:1px solid {CELL_BDR};"
        return (
            f'<td width="20%" style="width:20%;padding:10px 12px;{border}background:{bg};text-align:center;vertical-align:middle;">'
            f'<p style="margin:0;{F}font-size:10px;color:{LBL_COL};">{label}</p>'
            f'<p style="margin:3px 0 0;{F}font-size:20px;font-weight:bold;color:{num_color};">{number}</p>'
            f'</td>'
        )

    def _pipe_cell(number, label, bg, is_last=False, num_color=NAVY):
        border = "" if is_last else f"border-right:1px solid {CELL_BDR};"
        return (
            f'<td width="20%" style="width:20%;padding:10px 12px;{border}background:{bg};text-align:center;vertical-align:middle;">'
            f'<p style="margin:0;{F}font-size:20px;font-weight:bold;color:{num_color};">{number}</p>'
            f'<p style="margin:3px 0 0;{F}font-size:10px;color:{LBL_COL};">{label}</p>'
            f'</td>'
        )

    databases_shown = sum(1 for cfg in database_configs if cfg.get("display_mode") != "skip")
    task_list_ct = sum(1 for cfg in database_configs if cfg.get("display_mode") == "task_list")
    summary_ct = sum(1 for cfg in database_configs if cfg.get("display_mode") == "task_summary")

    run_metrics_row = (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" '
        f'style="border-collapse:collapse;border:1px solid {CELL_BDR};border-radius:6px;overflow:hidden;margin-bottom:10px;">'
        f'<tr>'
        + _dash_cell(total_open, "Open", CELL_BLU)
        + _dash_cell(overdue_ct, "Overdue", CELL_WH, num_color=RED)
        + _dash_cell(today_ct, "Due Today", CELL_WH, num_color=GOLD)
        + _dash_cell(week_ct, "This Week", CELL_WH)
        + _dash_cell(total_done, "Completed", CELL_WH, is_last=True)
        + f'</tr></table>'
    )

    pipeline_row = (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" '
        f'style="border-collapse:collapse;border:1px solid {CELL_BDR};border-radius:6px;overflow:hidden;">'
        f'<tr>'
        + _pipe_cell(databases_shown, "Databases", CELL_BLU)
        + _pipe_cell(task_list_ct, "Task Lists", CELL_WH, num_color=GOLD)
        + _pipe_cell(summary_ct, "Summaries", CELL_WH)
        + _pipe_cell(sum(1 for t in open_tasks if t.get("priority") and "high" in str(t.get("priority")).lower()), "High Priority", CELL_WH, num_color=RED)
        + _pipe_cell(sum(1 for t in open_tasks if t.get("due") is None), "No Due Date", CELL_WH, is_last=True)
        + f'</tr></table>'
    )

    stat_row = (
        f'<div style="padding:12px 14px;">'
        f'<p style="margin:0 0 4px 0;{F}font-size:9px;font-weight:bold;'
        f'color:{NAVY};letter-spacing:1px;text-transform:uppercase;">Run Metrics</p>'
        + run_metrics_row
        + f'<p style="margin:4px 0 4px 0;{F}font-size:9px;font-weight:bold;'
        f'color:{NAVY};letter-spacing:1px;text-transform:uppercase;">Pipeline Status</p>'
        + pipeline_row
        + f'</div>'
    )

    # AI BRIEFING
    briefing_paras = "".join(
        f'<p style="margin:0 0 8px 0;{F}font-size:13px;color:{DARK};line-height:1.6;">{line}</p>'
        for line in ai_briefing.strip().split("\n") if line.strip()
    )
    briefing_section = _wcard(_sec_lbl("Today's Briefing") + briefing_paras)

    # AI ACTIONS
    action_lines = "".join(
        f'<p style="margin:0 0 6px 0;{F}font-size:12px;color:{DARK};">{line}</p>'
        for line in ai_actions.strip().split("\n") if line.strip()
    )
    actions_section = _wcard(
        _sec_lbl("Recommended Actions") +
        f'<div style="background:{AMBER_BG};border:1px solid {AMBER};padding:12px 16px;">'
        f'{action_lines}</div>'
    )

    # ACTION ITEMS BLOCK
    action_items_html  = build_action_items_block(tasks)
    action_items_box   = _tbl(
        _row(_cell(action_items_html, bg=RED_BG if overdue_ct else GREEN_BG,
                   pad="12px 16px",
                   style=f"border:2px solid {RED if overdue_ct else '#28A745'};")),
        style="margin-bottom:14px;"
    )
    action_items_section = _wcard(_sec_lbl("Action Items") + action_items_box)

    # TASK TABLE
    database_sections = build_database_sections(tasks, database_configs)

    # DATABASE BREAKDOWN
    db_html = build_db_breakdown(tasks, database_configs)
    db_section = _wcard(_sec_lbl("By Database") + db_html)

    # REMINDERS SECTION

    # COMPLETED (last 2 weeks)
    completed_html = build_completed_block(tasks)
    completed_section = _wcard(_sec_lbl("Completed in Last 2 Weeks") + completed_html)

    # FOOTER
    footer = _tbl(_row(_cell(
        f'<p style="margin:0;{F}font-size:10px;color:{MUTED};text-align:center;">'
        f'Notion Task Digest &nbsp;&middot;&nbsp; Generated {time_str} &nbsp;&middot;&nbsp; '
        f'Powered by Claude AI &amp; Groq</p>',
        align="center", pad="16px"
    )))

    # ASSEMBLE: all open tasks > action items > by database > completed > briefing > actions
    body = (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="{BG}">'
        f'<tr><td>'
        f'<table width="680" align="center" cellpadding="0" cellspacing="0" border="0" bgcolor="{BG}">'
        f'<tr><td style="padding:20px 16px;">'
        f'{header}'
        f'<div style="height:14px;"></div>'
        f'{stat_row}'
        f'{action_items_section}'
        f'{db_section}'
        f'{database_sections}'
        f'{completed_section}'
        f'{briefing_section}'
        f'{actions_section}'
        f'{footer}'
        f'</td></tr></table>'
        f'</td></tr></table>'
    )
    return body


# -----------------------------------------------------------------------------
# OUTLOOK SENDER  (win32com -- matches your existing scripts)
# -----------------------------------------------------------------------------

def send_via_outlook(subject: str, html_body: str):
    """Send the digest email using Outlook win32com automation."""
    try:
        outlook   = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")

        mail = outlook.CreateItem(0)  # olMailItem

        # Determine recipient
        if RECIPIENT_EMAIL:
            mail.To = RECIPIENT_EMAIL
        else:
            # Send to self (logged-in Outlook account)
            accounts = namespace.Accounts
            if accounts.Count > 0:
                mail.To = accounts.Item(1).SmtpAddress
            else:
                raise RuntimeError("No Outlook accounts found and RECIPIENT_EMAIL is not set.")

        mail.Subject    = subject
        mail.HTMLBody   = html_body
        mail.Importance = 1  # olImportanceNormal

        if SEND_MODE == "send":
            mail.Send()
            log.info(f"Email sent: {subject}")
        else:
            mail.Save()
            log.info(f"Email saved to Drafts: {subject}")

    except Exception as e:
        log.error(f"Outlook send failed: {e}")
        raise


# -----------------------------------------------------------------------------
# MAIN
# -----------------------------------------------------------------------------

def main():
    log.info("=" * 55)
    log.info("NOTION DAILY DIGEST")
    log.info(f"  {datetime.now().strftime('%A, %B %d, %Y  %I:%M %p')}")
    log.info("=" * 55)

    # 1. Initialize AI
    log.info("Initializing AI provider...")
    ai = MultiProviderManager()
    if not ai.providers:
        log.warning("No AI providers configured -- briefing will be skipped.")

    # 2. Pull Notion databases
    database_configs = normalize_database_configs()
    all_tasks = []
    for config in database_configs:
        db_id = config["id"]
        db_label = notion_get_database_title(db_id, config.get("label", ""))
        config["label"] = db_label
        log.info(f"Fetching database: {db_label} ({db_id})")
        pages = notion_query_database(db_id)
        log.info(f"  {len(pages)} pages retrieved")
        tasks = parse_tasks(pages, db_id, db_label)
        filtered_tasks = filter_tasks_for_database(tasks, config)
        log.info(f"  {len([t for t in filtered_tasks if not t['done']])} open, "
                 f"{len([t for t in filtered_tasks if t['done']])} done after filters")
        all_tasks.extend(filtered_tasks)

    if not all_tasks:
        log.warning("No tasks found across all databases. Exiting.")
        return

    open_ct   = len([t for t in all_tasks if not t["done"]])
    overdue_ct = len([t for t in all_tasks if t["overdue"]])
    log.info(f"Total: {len(all_tasks)} tasks | {open_ct} open | {overdue_ct} overdue")

    # 3. AI analysis
    log.info("Generating AI briefing...")
    ai_briefing = build_ai_briefing(all_tasks, ai) if ai.providers else "AI briefing unavailable."
    log.info("Generating AI action recommendations...")
    ai_actions  = build_ai_actions(all_tasks, ai)  if ai.providers else "AI actions unavailable."

    # 4. Build email
    log.info("Building HTML email...")
    now      = datetime.now()
    weekday  = now.strftime("%A")
    month    = now.strftime("%B")
    day      = str(int(now.strftime("%d")))
    year     = now.strftime("%Y")
    time_str = now.strftime("%I:%M %p")
    subject  = f"Notion Digest - {weekday} {month} {day}, {year} - {time_str}"
    html     = build_html_email(all_tasks, ai_briefing, ai_actions, database_configs)

    # Send main digest via Outlook
    log.info(f"Sending digest via Outlook ({SEND_MODE} mode)...")
    send_via_outlook(subject, html)

    log.info("Done.")
    log.info("=" * 55)


if __name__ == "__main__":
    main()
