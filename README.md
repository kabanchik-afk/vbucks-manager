# V-Bucks Manager

A Windows desktop application for organizing V-Bucks inventory and orders, with optional Playerok deal monitoring and a local Ollama assistant.

> This repository contains the application source code and an empty Excel starter workbook. Real order history, buyer names, account names, balances, session cookies and local settings are not included.

## Features

- Manage account inventory and V-Bucks balances in an Excel workbook.
- Track orders, delivery deadlines, statuses and countdowns.
- Search, sort and filter orders and accounts.
- Optionally monitor new and updated Playerok deals through the unofficial `PlayerokAPI` package.
- Map Playerok product names to a selected Fortnite account and V-Bucks amount.
- Send incomplete or unmatched deals to a manual-review queue instead of guessing missing information.
- Use a local Ollama model for summaries, order lookup and proposed workbook changes.
- Require explicit user confirmation before AI-proposed workbook changes.
- Store the Playerok session token locally using Windows DPAPI; the token is not sent to Ollama.

## Requirements

- Windows 10/11
- Python 3.11 or newer
- Playerok account and a session token only when enabling the optional Playerok integration
- Ollama and a locally installed model only when using the optional AI assistant

## Run from source

```powershell
py -3 -m pip install -r requirements.txt
py -3 vbucks_manager.py
```

The application copies the blank `assets/uchet_vbucks_template.xlsx` starter workbook into `%LOCALAPPDATA%\\VbucksManager` on first launch. Your working workbook and settings stay outside the repository. You can select a different compatible `.xlsx` file from the application.

## Build a Windows executable

Double-click `build_windows.bat`, or run it from Command Prompt. The script creates `VbucksManager.exe` in the project folder.

## Local AI assistant

The assistant connects only to a local Ollama endpoint (`127.0.0.1`, `localhost` or `::1`). The default model is `qwen3.5:4b`; change the model in the application's settings when needed. The assistant does not receive the Playerok token. Proposed workbook edits remain drafts until the user confirms them in the application.

## Playerok integration and security

The Playerok integration is optional and relies on an unofficial third-party library. Its behavior and availability may change when Playerok changes its service. Review the platform's terms and the library's code before enabling it. A Playerok session token is highly sensitive and may grant access to the account. Never commit it, paste it into an issue, or share it with another person. The application stores it locally using Windows DPAPI.

Never commit real workbooks, customer data, `settings.json`, token files, screenshots containing personal information or build logs. The `.gitignore` file excludes common local artifacts and local Excel workbooks; only the empty starter template is tracked.

## Project status

This repository publishes the current source snapshot for review and further development. It does not claim public download counts, users or production-scale adoption.

## Disclaimer

This is an independent community project. It is not affiliated with, endorsed by or sponsored by Playerok, Epic Games or Fortnite.

## Language

Detailed Russian documentation: [README_RU.md](README_RU.md).
