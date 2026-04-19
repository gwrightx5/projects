# About

NotionDailyDigest is a Python-based Outlook digest generator for Notion task and workflow databases.

The script pulls items from one or more Notion databases, applies per-database filters, builds AI-assisted summaries, and sends a polished HTML email digest through Outlook desktop.

The current GitHub-safe workflow uses:

- YAML-based configuration in `NotionDigest_Config.yaml`
- Per-database display modes such as `task_list`, `task_summary`, and `skip`
- Default database and default database config inheritance
- Multi-provider AI support with provider toggles and model selection
- Local logging to the `LOGS` folder
- Placeholder values for secrets in the sanitized config

Primary repo file:

- `NotionDailyDigest.py`

# License

This project uses a dual-license model:

- MIT License for source code
- Creative Commons Attribution 4.0 International (CC BY 4.0) for documentation and assets

Copyright (c) 2026 Gernette Wright

License references:

- MIT: <https://opensource.org/licenses/MIT>
- CC BY 4.0: <https://creativecommons.org/licenses/by/4.0/>

For full workspace licensing details, see:

- `C:\Personal Files\OneDrive\IDE_Workspace\LICENSE.txt`
- `C:\Personal Files\OneDrive\IDE_Workspace\LICENSE_PYTHON_HEADER.txt`
