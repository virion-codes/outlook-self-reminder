# Outlook Self Reminder

Send reminder emails to your own Outlook inbox through Outlook Web automation.

This project is packaged as a Codex skill and also works as a small standalone Playwright utility. For future reminders, it defaults to a manual handoff flow so Outlook opens with the reminder draft and schedule UI ready for the final click.

## What It Does

- Sends reminder emails to your own Outlook inbox
- Resolves immediate sends and future scheduled sends
- Reuses a saved Playwright session when available
- Falls back to a local timer mode if Outlook scheduling cannot be automated

## Requirements

- Node.js 18+
- An Outlook account that can access Outlook Web
- A local environment that can launch Playwright Chromium

## Install

```bash
npm install
```

## Configure

Create a local environment file:

```bash
cp .env.example .env
```

Then set the values you want in `.env`:

- `OUTLOOK_EMAIL`
- `OUTLOOK_PASSWORD`
- `OUTLOOK_TO`
- `OUTLOOK_SUBJECT`
- `OUTLOOK_TIMEZONE`
- `OUTLOOK_SEND_NOW`
- `OUTLOOK_DELIVERY_MODE`
- `OUTLOOK_PREPARE_MS`
- `OUTLOOK_SESSION_FILE`
- `OUTLOOK_HEADLESS`
- `OUTLOOK_TIMEOUT_MS`
- `OUTLOOK_KEEP_OPEN`

Recommended defaults:

- Leave `OUTLOOK_DELIVERY_MODE=manual-handoff`
- Leave `OUTLOOK_SESSION_FILE=.auth/outlook-storage-state.json`
- Set `OUTLOOK_TIMEZONE` to your local timezone

## Usage

Future reminder:

```bash
./scripts/run_outlook_web_reminder.sh \
  --message 'Submit the expense report' \
  --send-at '2026-04-18T15:00:00-06:00' \
  --timezone 'America/Denver'
```

Immediate send:

```bash
./scripts/run_outlook_web_reminder.sh \
  --message 'Stand up and stretch' \
  --send-now true
```

You can also use the underlying Node entrypoint directly:

```bash
node scripts/schedule_outlook_web_reminder.js --help
```

## Output

The script prints JSON with one of these statuses:

- `ready`
- `scheduled`
- `sent`
- `unverified`

Treat `unverified` as a failure to confirm the reminder in Outlook Web.
Treat `ready` as a successful manual-handoff preparation state where the user only needs to complete the final `Schedule send` click in Outlook Web.

## Session Reuse

Saved Playwright state is stored by default at:

```text
.auth/outlook-storage-state.json
```

If the session is still valid, the script can reuse it without prompting for credentials. If Outlook requires a fresh login, the password must still be available.

## Codex Skill Use

This repo includes:

- `SKILL.md` for Codex skill instructions
- `agents/openai.yaml` for the skill interface metadata

When used from Codex, the normal command path is:

```bash
./scripts/run_outlook_web_reminder.sh ...
```

## Known Limitations

- Outlook Web UI labels can vary by tenant and Microsoft rollout
- MFA, CAPTCHA, or conditional access can block automation
- Browser-launch permissions may still be controlled by the host environment, not this repo
- Manual handoff is the most reliable mode for near-term reminders in Outlook Web
- Some tenants may require the `local-timer` fallback when `Schedule send` UI automation is not available

## Publish Checklist

- Verify `.env` is not committed
- Verify `.auth/` is not committed
- Verify `node_modules/` is not committed
- Confirm `.env.example` contains safe placeholder values only
- Run:

```bash
node --check scripts/schedule_outlook_web_reminder.js
./scripts/run_outlook_web_reminder.sh --help
```
