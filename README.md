# 1C Month-Close Robot

**An unattended robot that runs the month-end closing in 1C:Enterprise every night, without touching the mouse, and reports the result to Telegram.**

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![pywinauto](https://img.shields.io/badge/pywinauto-UI%20Automation-6E4C13)
![Telegram](https://img.shields.io/badge/Telegram-Bot%20API-26A5E4?logo=telegram&logoColor=white)
![1C:Enterprise](https://img.shields.io/badge/1C:Enterprise-8.3%20thin%20client-FFCC00)
![platform](https://img.shields.io/badge/platform-Windows-0078D6)

> **中文简介：** 无人值守机器人：每晚自动在 1C:Enterprise（ERP 系统）中执行月末结账，不占用鼠标，并将结果与截图发送到 Telegram。

## Overview

Month-end closing in 1C is a long chain of scheduled operations that an accountant starts by hand and then watches. This robot opens its own 1C client, goes to *Month-end closing*, selects the right month, starts the operations, waits until they finish, closes its client and posts the result with a screenshot.

## Features

- **Cursor-independent input**: messages are sent to the window, so the physical mouse does not move and the computer stays usable.
- **Careful by design**: the *Run* button is pressed once per run. If someone else has already started the closing, the robot waits instead of pressing.
- **Questions are never answered blindly**: during the operations, Yes / No dialogs are only logged.
- **Never kills a running operation**: on a timeout 1C stays open and the team gets a warning.
- **Fail-over**: if the main server address does not respond, the backup address is used.
- **Telegram bot** to start and stop a run from a phone, plus a watchdog that keeps the server session awake.

## Getting started

```powershell
pip install -r requirements.txt
copy .env.example .env                 # fill in your own 1C login and server
python tools\check_setup.py            # checks login, client, server, Telegram
python close_month.py --dry-run        # everything except pressing the button
python close_month.py                  # full run
```

Exit codes: `0` done, `1` error, `2` not finished in time (1C left open), `3` another run is in progress.

## Structure

```
close_month.py   one full run
bot.py           Telegram control
src/             launcher, month logic, virtual input, screenshots, OData
tools/           setup checks, scheduler, server installer
```

## Note

Server addresses, logins, ids and names in this repository are examples. Real settings live in `.env`, which is not published.
