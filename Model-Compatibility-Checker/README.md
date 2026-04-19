----------------------------------------------------------------------
RENAME ModelCompatibilityCheck.txt to ModelCompatibilityCheck.py
----------------------------------------------------------------------

# ModelCompatibilityCheck

Quick setup and run guide for the Ollama model compatibility scripts in this folder.

## Quick Start

1. Install Python 3.10 or newer.
2. Install the required Outlook library:
   ```powershell
   pip install pywin32
   ```
3. Make sure Microsoft Outlook desktop is installed, open, and signed in if you want email sending.
4. Open either `ollama_compatible_models_email.py` or `ModelCompatibilityCheck.py`.
5. Set `PROFILE_MODE` to the ranking profile you want.
6. For email sending, set `EMAIL_RECIPIENTS` and `SEND_MODE`.
7. For peer/shared use, leave the peer version with no recipients so it only generates files.
8. Run from PowerShell:
   ```powershell
   python .\ollama_compatible_models_email.py
   ```
   or
   ```powershell
   python .\ModelCompatibilityCheck.py
   ```
9. Review the generated `.md` and `.html` report files in this folder.
10. Check the report header for `Catalog source` to confirm whether live Ollama pages or the fallback catalog were used.

## Files

- `ollama_compatible_models_email.py`
  Personal version that detects laptop hardware, ranks compatible Ollama models, generates report files, and sends the formatted report through Outlook.

- `ModelCompatibilityCheck.py`
  Shareable peer-facing version that detects laptop hardware, generates the same report files, and skips email unless recipients are configured.

## What The Scripts Do

These scripts:

- detect Windows laptop hardware using PowerShell CIM queries
- pull current model/tag information from Ollama library pages when available
- fall back to an embedded model catalog if live parsing is unavailable
- compare model fit against local RAM, VRAM, storage, and usage profile
- generate:
  - `compatible_ollama_models_email.md`
  - `compatible_ollama_models_email.html`

The personal version also sends the HTML report through Outlook automatically.

## Requirements

### Operating system

- Windows

### Python

- Python 3.10 or newer recommended

Check your version:

```powershell
python --version
```

### Python libraries

This specific script requires only:

- standard library modules included with Python
- `pywin32` for Outlook sending

Install `pywin32`:

```powershell
pip install pywin32
```

If you are only generating files and do not need Outlook sending, the peer version can still be useful without email configuration, but `pywin32` is still recommended if you may later enable sending.

### Other dependencies

- Microsoft Outlook desktop installed
- Outlook open and signed in when using email send mode
- internet access if you want live Ollama catalog refresh

## Configuration

Open the script you want to use and update the settings near the top.

### Personal version

File:

- `ollama_compatible_models_email.py`

Key settings:

- `EMAIL_RECIPIENTS`
- `SEND_MODE`
- `PROFILE_MODE`

Current profile options:

- `inbox_coding`
- `coding_heavy`
- `reasoning_heavy`

Example:

```python
EMAIL_RECIPIENTS = ["you@example.com"]
SEND_MODE = "send"     # or "draft"
PROFILE_MODE = "inbox_coding"
```

### Peer version

File:

- `ModelCompatibilityCheck.py`

Recommended default behavior:

- leave `EMAIL_RECIPIENTS = []`
- leave `SEND_MODE = "draft"`

That allows peers to run the script and generate report files without automatically sending email.

## How To Run

From PowerShell in this folder:

### Personal version

```powershell
python .\ollama_compatible_models_email.py
```

### Peer version

```powershell
python .\ModelCompatibilityCheck.py
```

## Output

Both scripts create:

- `compatible_ollama_models_email.md`
- `compatible_ollama_models_email.html`

The personal version also sends or drafts the Outlook email depending on `SEND_MODE`.

## Notes

- If Ollama library pages change format, the script may use the embedded fallback catalog instead of live page data.
- The email/report includes a `Catalog source` line so you can tell which data source was used.
- DeepSeek family entries are marked automatically by family rule rather than by hardcoded version list.

## Troubleshooting

### `pywin32` not installed

Install it:

```powershell
pip install pywin32
```

### Outlook does not send

Check:

- Outlook is installed
- Outlook is open
- Outlook is signed in
- your `SEND_MODE` is set correctly

### Hardware detection fails

The script uses PowerShell CIM queries. Run it on a standard Windows system with permission to query local hardware information.
