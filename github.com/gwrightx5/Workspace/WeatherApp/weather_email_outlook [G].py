#!/usr/bin/env python3
"""
Send an Outlook-friendly visual weather email for three ZIP codes.
"""

from __future__ import annotations

import argparse
import html
import json
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any


RECIPIENTS = [
#    "primary@example.com",
    "recipient1@example.com",
    "recipient2@example.com",
    "",
    "",
]

ZIP_CODES = [
    "10001",
    "30301",
    "60601",
]

EMAIL_SUBJECT_PREFIX = "Today's Weather Outlook"
SEND_MODE = "send"  # "send" or "draft"
UNITS = "fahrenheit"  # "fahrenheit" or "celsius"
TIMEZONE = "auto"
WEATHER_REPORT_URL_TEMPLATE = "https://forecast.weather.gov/zipcity.php?inputstring={zip_code}"
PREVIEW_HTML_FILE = Path(__file__).with_name("weather_email_preview.html")


WEATHER_CODE_MAP = {
    0: ("Clear", "Sunny"),
    1: ("Mainly clear", "Mostly sunny"),
    2: ("Partly cloudy", "Partly cloudy"),
    3: ("Overcast", "Cloudy"),
    45: ("Fog", "Foggy"),
    48: ("Rime fog", "Foggy"),
    51: ("Light drizzle", "Light drizzle"),
    53: ("Drizzle", "Drizzle"),
    55: ("Dense drizzle", "Heavy drizzle"),
    56: ("Freezing drizzle", "Freezing drizzle"),
    57: ("Dense freezing drizzle", "Icy drizzle"),
    61: ("Light rain", "Light rain"),
    63: ("Rain", "Rain"),
    65: ("Heavy rain", "Heavy rain"),
    66: ("Freezing rain", "Freezing rain"),
    67: ("Heavy freezing rain", "Icy rain"),
    71: ("Light snow", "Light snow"),
    73: ("Snow", "Snow"),
    75: ("Heavy snow", "Heavy snow"),
    77: ("Snow grains", "Snow grains"),
    80: ("Rain showers", "Showers"),
    81: ("Rain showers", "Showers"),
    82: ("Heavy showers", "Heavy showers"),
    85: ("Snow showers", "Snow showers"),
    86: ("Heavy snow showers", "Heavy snow showers"),
    95: ("Thunderstorm", "Thunderstorms"),
    96: ("Thunderstorm with hail", "Storms and hail"),
    99: ("Severe thunderstorm", "Severe storms"),
}


def http_get_json(url: str) -> dict[str, Any]:
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": "WeatherEmailClient/1.0",
            "Accept": "application/json",
        },
    )
    with urllib.request.urlopen(request, timeout=25) as response:
        return json.loads(response.read().decode("utf-8"))


def clean_zip(zip_code: str) -> str:
    digits = "".join(ch for ch in str(zip_code) if ch.isdigit())
    if len(digits) != 5:
        raise ValueError(f"ZIP code must be 5 digits: {zip_code!r}")
    return digits


def get_zip_profile(zip_code: str) -> dict[str, Any]:
    zip_code = clean_zip(zip_code)
    data = http_get_json(f"https://api.zippopotam.us/us/{zip_code}")
    places = data.get("places") or []
    if not places:
        raise ValueError(f"No place information found for ZIP {zip_code}")

    place = places[0]
    return {
        "zip_code": zip_code,
        "city": place.get("place name", zip_code),
        "state": place.get("state abbreviation") or place.get("state", ""),
        "latitude": float(place["latitude"]),
        "longitude": float(place["longitude"]),
    }


def get_weather_data(profile: dict[str, Any]) -> dict[str, Any]:
    params = {
        "latitude": profile["latitude"],
        "longitude": profile["longitude"],
        "current": ",".join(
            [
                "temperature_2m",
                "apparent_temperature",
                "relative_humidity_2m",
                "precipitation_probability",
                "weather_code",
                "wind_speed_10m",
                "uv_index",
            ]
        ),
        "daily": ",".join(
            [
                "weather_code",
                "temperature_2m_max",
                "temperature_2m_min",
                "sunrise",
                "sunset",
                "precipitation_probability_max",
            ]
        ),
        "forecast_days": 10,
        "timezone": TIMEZONE,
        "temperature_unit": UNITS,
        "wind_speed_unit": "mph",
    }
    query = urllib.parse.urlencode(params)
    return http_get_json(f"https://api.open-meteo.com/v1/forecast?{query}")


def get_pollen_data(profile: dict[str, Any]) -> dict[str, Any]:
    params = {
        "latitude": profile["latitude"],
        "longitude": profile["longitude"],
        "hourly": "grass_pollen,birch_pollen,alder_pollen,ragweed_pollen",
        "timezone": TIMEZONE,
        "forecast_days": 1,
    }
    query = urllib.parse.urlencode(params)
    try:
        return http_get_json(f"https://air-quality-api.open-meteo.com/v1/air-quality?{query}")
    except Exception:
        return {}


def pollen_category(pollen_data: dict[str, Any]) -> str:
    if not pollen_data:
        return "--"
    hourly = pollen_data.get("hourly", {})
    keys = ["grass_pollen", "birch_pollen", "alder_pollen", "ragweed_pollen"]
    peak = 0.0
    for key in keys:
        vals = [v for v in hourly.get(key, []) if v is not None]
        if vals:
            peak = max(peak, max(vals))
    if peak < 10:
        return "Low"
    if peak < 50:
        return "Moderate"
    if peak < 200:
        return "High"
    return "Very High"


def pollen_color(label: str) -> str:
    return {
        "Low": "#6EE7B7",
        "Moderate": "#FCD34D",
        "High": "#FB923C",
        "Very High": "#F87171",
    }.get(label, "#FFFFFF")


def condition_label(code: int, short: bool = False) -> str:
    long_label, short_label = WEATHER_CODE_MAP.get(code, ("Weather update", "Weather"))
    return short_label if short else long_label


def compact_condition_label(code: int) -> str:
    label = condition_label(code, short=True)
    if label == "Partly cloudy":
        return "Partly Cloudy"
    if label == "Cloudy":
        return "Overcast"
    return label


def temp_unit_symbol() -> str:
    return "F" if UNITS == "fahrenheit" else "C"


def format_temp(value: Any, html_mode: bool = True) -> str:
    if value is None:
        return "--"
    degree = "&deg;" if html_mode else ""
    return f"{round(float(value))}{degree}{temp_unit_symbol()}"


def format_percent(value: Any) -> str:
    if value is None:
        return "--"
    return f"{round(float(value))}%"


def format_wind(value: Any) -> str:
    if value is None:
        return "--"
    return f"{round(float(value))} mph"


def format_time(value: str) -> str:
    if not value:
        return "--"
    dt = datetime.fromisoformat(value)
    return dt.strftime("%I:%M %p").lstrip("0")


def format_day_label(value: str) -> str:
    dt = datetime.fromisoformat(value)
    return dt.strftime("%a")


def icon_for_code(code: int) -> str:
    if code in {0, 1}:
        return "&#9728;"
    if code in {2, 3, 45, 48}:
        return "&#9729;"
    if code in {51, 53, 55, 56, 57, 61, 63, 65, 66, 67, 80, 81, 82}:
        return "&#9730;"
    if code in {71, 73, 75, 77, 85, 86}:
        return "&#10052;"
    if code in {95, 96, 99}:
        return "&#9889;"
    return "&#9729;"


def build_widget_html(profile: dict[str, Any], weather: dict[str, Any]) -> str:
    current = weather["current"]
    daily = weather["daily"]
    code = int(current.get("weather_code", 0))
    destination = WEATHER_REPORT_URL_TEMPLATE.format(zip_code=profile["zip_code"])
    place_label = f'{profile["city"]}, {profile["state"]}'.strip(", ")
    uv_index = current.get("uv_index")
    uv_text = "--" if uv_index is None else str(round(float(uv_index)))

    return f"""
    <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:separate;">
      <tr>
        <td bgcolor="#1A3F73" style="background-color:#1A3F73;padding:16px 16px 14px 16px;height:340px;vertical-align:top;">
          <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%">
            <tr>
              <td style="font-family:Georgia,'Times New Roman',serif;font-size:16px;line-height:20px;font-weight:700;color:#FFFFFF;">
                Weather
              </td>
              <td align="right">
                <a href="{html.escape(destination, quote=True)}" style="font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:12px;font-weight:700;color:#E4EEFF;text-decoration:none;border:1px solid #6E8FBE;padding:6px 10px;display:inline-block;">
                  Open Report
                </a>
              </td>
            </tr>
            <tr>
              <td colspan="2" style="padding-top:14px;font-family:Segoe UI,Arial,sans-serif;font-size:12px;line-height:16px;color:#C7D8F6;">
                {html.escape(profile["zip_code"])}
              </td>
            </tr>
            <tr>
              <td colspan="2" style="padding-top:2px;font-family:Segoe UI,Arial,sans-serif;font-size:16px;line-height:20px;font-weight:700;color:#FFFFFF;">
                {html.escape(place_label)}
              </td>
            </tr>
            <tr>
              <td width="70%" valign="top" style="padding-top:12px;">
                <div style="font-family:Georgia,'Times New Roman',serif;font-size:62px;line-height:62px;font-weight:700;color:#FFFFFF;">{format_temp(current.get("temperature_2m"))}</div>
                <div style="font-family:Segoe UI,Arial,sans-serif;font-size:20px;line-height:24px;color:#F5F8FF;padding-top:8px;">{html.escape(compact_condition_label(code))}</div>
                <div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;padding-top:14px;">
                  Feels like {format_temp(current.get("apparent_temperature"))} &middot; Wind {format_wind(current.get("wind_speed_10m"))}
                </div>
                <div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                  H: {format_temp(daily["temperature_2m_max"][0])} &middot; L: {format_temp(daily["temperature_2m_min"][0])}
                </div>
              </td>
              <td width="30%" align="left" valign="middle" style="padding-top:8px;font-family:Segoe UI Symbol,Arial,sans-serif;font-size:78px;line-height:82px;color:#FFFFFF;">
                {icon_for_code(code)}
              </td>
            </tr>
            <tr>
              <td colspan="2" style="padding-top:14px;">
                <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:collapse;border-top:1px solid #496A9C;">
                  <tr>
                    <td width="50%" style="padding-top:10px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                      Humidity <span style="font-size:14px;font-weight:700;color:#FFFFFF;">{format_percent(current.get("relative_humidity_2m"))}</span>
                    </td>
                    <td width="50%" style="padding-top:10px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                      Precip <span style="font-size:14px;font-weight:700;color:#FFFFFF;">{format_percent(current.get("precipitation_probability"))}</span>
                    </td>
                  </tr>
                  <tr>
                    <td style="padding-top:7px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                      Sunrise <span style="font-size:14px;font-weight:700;color:#FFFFFF;">{format_time(daily["sunrise"][0])}</span>
                    </td>
                    <td style="padding-top:7px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                      Sunset <span style="font-size:14px;font-weight:700;color:#FFFFFF;">{format_time(daily["sunset"][0])}</span>
                    </td>
                  </tr>
                  <tr>
                    <td colspan="2" style="padding-top:7px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#C7D8F6;">
                      UV Index <span style="font-size:14px;font-weight:700;color:#FFFFFF;">{uv_text}</span>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
    """


def build_forecast_rows(weather: dict[str, Any]) -> str:
    daily = weather["daily"]
    rows: list[str] = []
    for index, date_value in enumerate(daily["time"][:10]):
        code = int(daily["weather_code"][index])
        rows.append(
            f"""
            <tr>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;font-weight:700;color:#1F3F6E;">{format_day_label(date_value)}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI Symbol,Arial,sans-serif;font-size:22px;line-height:22px;text-align:left;color:#365D94;">{icon_for_code(code)}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#334155;">{html.escape(compact_condition_label(code))}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#0F172A;font-weight:700;">{format_temp(daily["temperature_2m_max"][index])}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#475569;">{format_temp(daily["temperature_2m_min"][index])}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#475569;">{format_percent(daily["precipitation_probability_max"][index])}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#475569;">{format_time(daily["sunrise"][index])}</td>
              <td style="padding:11px 12px;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:17px;color:#475569;">{format_time(daily["sunset"][index])}</td>
            </tr>
            """
        )
    return "".join(rows)


def build_html_email(weather_packets: list[dict[str, Any]], pollen_packets: list[dict[str, Any]]) -> str:
    now_label = datetime.now().strftime("%A, %B %d, %Y at %I:%M %p").replace(" 0", " ")
    primary = weather_packets[0]
    header_humidity = format_percent(primary["weather"]["current"].get("relative_humidity_2m"))
    primary_pollen_label = pollen_category(pollen_packets[0]) if pollen_packets else "--"
    primary_pollen_clr = pollen_color(primary_pollen_label)
    widget_html = "".join(
        f'<td width="33.33%" valign="top" style="padding:0 6px 12px 0;vertical-align:top;">{build_widget_html(packet["profile"], packet["weather"])}</td>'
        for packet in weather_packets
    )
    primary_place = f'{primary["profile"]["city"]}, {primary["profile"]["state"]}'.strip(", ")
    forecast_rows = build_forecast_rows(primary["weather"])

    return f"""<html>
<body style="margin:0;padding:0;background-color:#E8EEF7;">
  <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" bgcolor="#E8EEF7" style="background-color:#E8EEF7;border-collapse:collapse;">
    <tr>
      <td align="left" style="padding:8px 10px 16px 10px;">
        <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="1240" style="width:1240px;border-collapse:collapse;">
          <tr>
            <td bgcolor="#0D2B55" style="background-color:#0D2B55;padding:16px 18px 14px 18px;">
              <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%">
                <tr>
                  <td width="66%" valign="top" style="font-family:Georgia,'Times New Roman',serif;font-size:24px;line-height:28px;font-weight:700;color:#C9A84C;">
                    Today's Weather Outlook
                  </td>
                  <td width="34%" valign="top" style="padding-left:14px;text-align:right;">
                    <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:collapse;">
                      <tr>
                        <td align="right" style="text-align:right;font-family:Georgia,'Times New Roman',serif;font-size:16px;line-height:20px;font-weight:700;color:#C9A84C;">
                          Humidity Level: <span style="font-family:Segoe UI,Arial,sans-serif;font-size:16px;line-height:20px;font-weight:700;color:#FFFFFF;">{header_humidity}</span>
                        </td>
                      </tr>
                      <tr>
                        <td align="right" style="text-align:right;padding-top:6px;font-family:Georgia,'Times New Roman',serif;font-size:16px;line-height:20px;font-weight:700;color:#C9A84C;">
                          Pollen Level: <span style="font-family:Segoe UI,Arial,sans-serif;font-size:16px;line-height:20px;font-weight:700;color:{primary_pollen_clr};">{primary_pollen_label}</span>
                        </td>
                      </tr>
                    </table>
                  </td>
                </tr>
                <tr>
                  <td style="padding-top:6px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#B7C4D8;">
                    {html.escape(now_label)}
                  </td>
                </tr>
                <tr>
                  <td style="padding-top:6px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#D4E2FA;">
                    Three weather cards below link to the full forecast page for each ZIP code.
                  </td>
                </tr>
              </table>
            </td>
          </tr>
          <tr><td height="8" style="line-height:8px;font-size:8px;">&nbsp;</td></tr>
          <tr>
            <td>
              <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:collapse;">
                <tr>
                  {widget_html}
                </tr>
              </table>
            </td>
          </tr>
          <tr>
            <td bgcolor="#FFFFFF" style="background-color:#FFFFFF;border:1px solid #D5E0EE;padding:14px 0 4px 0;">
              <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:collapse;">
                <tr>
                  <td style="padding:0 16px;font-family:Georgia,'Times New Roman',serif;font-size:22px;line-height:26px;font-weight:700;color:#C9A84C;">
                    10-Day Forecast
                  </td>
                </tr>
                <tr>
                  <td style="padding:4px 16px 0 16px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:18px;color:#657A97;">
                    Primary location: {html.escape(primary_place)} ({html.escape(primary["profile"]["zip_code"])})
                  </td>
                </tr>
                <tr>
                  <td style="padding-top:10px;">
                    <table role="presentation" cellspacing="0" cellpadding="0" border="0" width="100%" style="border-collapse:collapse;">
                      <tr bgcolor="#F5F8FD" style="background-color:#F5F8FD;">
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Day</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Sky</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Conditions</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">High</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Low</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Rain</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Sunrise</th>
                        <th align="left" style="padding:10px 12px;border-top:1px solid #D9E3F1;border-bottom:1px solid #D9E3F1;font-family:Segoe UI,Arial,sans-serif;font-size:11px;line-height:14px;letter-spacing:0.08em;text-transform:uppercase;color:#47658D;">Sunset</th>
                      </tr>
                      {forecast_rows}
                    </table>
                  </td>
                </tr>
              </table>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>"""


def send_via_outlook(html_body: str, subject: str, recipients: list[str], mode: str) -> None:
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise SystemExit("pywin32 is required. Install it with: pip install pywin32") from exc

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = "; ".join(recipients)
    mail.Subject = subject
    mail.BodyFormat = 2
    mail.HTMLBody = html_body

    if mode == "draft":
        mail.Save()
        print("Weather email saved as an Outlook draft.")
    else:
        mail.Send()
        print("Weather email sent through Outlook.")


def build_subject(primary_packet: dict[str, Any]) -> str:
    current = primary_packet["weather"]["current"]
    profile = primary_packet["profile"]
    temp = format_temp(current.get("temperature_2m"), html_mode=False)
    code = int(current.get("weather_code", 0))
    condition = compact_condition_label(code)
    return f"{EMAIL_SUBJECT_PREFIX}: {profile['city']} {temp}, {condition}"


def validate_config() -> tuple[list[str], list[str]]:
    recipients = [item.strip() for item in RECIPIENTS if item.strip()]
    zip_codes = [clean_zip(item) for item in ZIP_CODES if str(item).strip()]

    if not recipients:
        raise ValueError("Add at least one recipient email address to RECIPIENTS.")
    if len(zip_codes) != 3:
        raise ValueError("Configure exactly three ZIP codes in ZIP_CODES.")
    return recipients, zip_codes


def main() -> int:
    parser = argparse.ArgumentParser(description="Send a visual weather email through Outlook.")
    parser.add_argument("--draft", action="store_true", help="Save to Outlook drafts instead of sending.")
    parser.add_argument("--preview-html", action="store_true", help="Write the HTML email to a local preview file.")
    args = parser.parse_args()

    try:
        recipients, zip_codes = validate_config()
        weather_packets: list[dict[str, Any]] = []
        pollen_packets: list[dict[str, Any]] = []
        for zip_code in zip_codes:
            profile = get_zip_profile(zip_code)
            weather = get_weather_data(profile)
            weather_packets.append({"profile": profile, "weather": weather})
            pollen_packets.append(get_pollen_data(profile))

        html_body = build_html_email(weather_packets, pollen_packets)
        subject = build_subject(weather_packets[0])

        if args.preview_html:
            PREVIEW_HTML_FILE.write_text(html_body, encoding="utf-8")
            print(f"Preview HTML written to: {PREVIEW_HTML_FILE}")

        mode = "draft" if args.draft else SEND_MODE.lower().strip()
        if mode not in {"send", "draft"}:
            raise ValueError('SEND_MODE must be "send" or "draft".')

        send_via_outlook(html_body, subject, recipients, mode)
        return 0
    except urllib.error.HTTPError as exc:
        print(f"HTTP error while fetching weather data: {exc.code} {exc.reason}")
        return 1
    except urllib.error.URLError as exc:
        print(f"Network error while fetching weather data: {exc.reason}")
        return 1
    except Exception as exc:
        print(f"Weather email failed: {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())

