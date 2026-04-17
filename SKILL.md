---
name: outlook-self-reminder
description: Schedule reminder emails to the user's own inbox through Outlook Web. Use when Codex needs to collect reminder details, log into Outlook Web, compose an email to the user's own address, use Outlook Web's Schedule send flow, and confirm whether the reminder was actually scheduled or fall back cleanly when login or UI automation fails.
---

# Outlook Self Reminder

## Overview

Use this skill to send an email reminder to the user's own inbox through Outlook Web.

This skill uses a Playwright script in `scripts/schedule_outlook_web_reminder.js`. By default it uses a manual handoff flow: it opens Outlook Web in a visible browser, fills the draft, opens the scheduling UI, and leaves the final click to the user. It also supports fully automated `schedule` mode and a `local-timer` fallback mode.

The script is optimized for fast turnaround: it opens the compose deeplink directly, reuses the saved session when possible, skips mailbox preflight checks, and uses short polling loops instead of long defensive waits.

If a valid Playwright storage state already exists, the script can reuse it without a password. If Outlook still prompts for sign-in, the password is required.

## Required Inputs

Collect these details before running the script:

- reminder message
- absolute send date and time, or an explicit immediate-send request

Use the current session timezone when the user does not specify one. Only ask for timezone clarification if the user gives a relative time and the active timezone is unknown or clearly wrong.

Use the configured Outlook email, password, and saved Playwright session when available. Do not ask for credentials again unless the script needs them and they are missing.

Only ask for the subject if the user wants a custom one. Otherwise, derive a short subject from the reminder text.

When the user gives a relative time such as `tomorrow at 9`, restate it as an absolute date and time before sending.

## Execution Workflow

1. Identify the reminder content and the exact send time.
2. If the time is relative, resolve it to an absolute timestamp using the active timezone. Only ask follow-up questions when the target time is genuinely ambiguous.
3. Restate the final reminder details in absolute form with timezone. For immediate-send requests, say that it will be sent now.
4. Confirm that the reminder should be sent to the user's own Outlook address unless they explicitly want a different recipient.
5. Run the wrapper command `./scripts/run_outlook_web_reminder.sh` with the collected values.
6. Report `scheduled` or `sent` only if the script returns a confirmed result.
7. If the script returns `unverified` or fails, explain the blocker plainly and include the subject, body, and intended send time.

For future reminders, prefer the manual handoff flow so the user only needs to finish the final schedule click in Outlook. Do not use `local-timer` unless Outlook scheduling fails and the user explicitly wants the local wait behavior.

## Script

Configure `.env` first:

```bash
cd /home/smj825/.codex/skills/outlook-self-reminder
cp .env.example .env
```

Then set the reusable config values you want in `.env` and run:

```bash
cd /home/smj825/.codex/skills/outlook-self-reminder
./scripts/run_outlook_web_reminder.sh \
  --message 'Submit the expense report' \
  --send-at '2026-04-18T15:00:00-06:00' \
  --timezone 'America/Denver'
```

The script loads `.env` automatically. `--message` and `--send-at` must come from the current reminder request, and other CLI flags override environment values.

For immediate sends, prefer:

```bash
cd /home/smj825/.codex/skills/outlook-self-reminder
./scripts/run_outlook_web_reminder.sh \
  --message 'Submit the expense report' \
  --send-now true
```

`manual-handoff` is the default delivery mode. In `schedule` mode the script tries to complete Outlook's scheduling flow automatically. In `local-timer` mode it intentionally waits until the requested send time before clicking `Send`.

For the fastest user experience:

- Use the wrapper command directly.
- Let the active timezone fill in by default unless the user specifies a different one.
- Use `manual-handoff` for future reminders so Outlook opens ready for the user's final scheduling click.
- Use `--send-now true` only for immediate sends.

Optional flags:

- `--delivery-mode 'local-timer'`
- `--delivery-mode 'schedule'`
- `--delivery-mode 'manual-handoff'`
- `--send-now true`
- `--prepare-ms 15000`
- `--subject 'Reminder: expense report'`
- `--to 'user@example.com'`
- `--session-file '/custom/path/outlook-storage-state.json'`
- `--headless true|false`
- `--timeout-ms 30000`
- `--keep-open true`

Environment variables:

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

## Session Handling

The script stores Playwright session state in:

`/home/smj825/.codex/skills/outlook-self-reminder/.auth/outlook-storage-state.json`

Reuse that state on later runs when Microsoft accepts the saved session.

The password is optional only when the saved session is still valid and Outlook does not force a fresh login.

For "send it now" requests, prefer `--send-now true` instead of fabricating a near-future timestamp.

If Microsoft prompts for MFA, CAPTCHA, conditional access, or another challenge that the headless browser cannot complete, do not claim success. Report that Outlook Web sign-in could not be completed automatically.

## Execution Rules

- Never invent the send time, recipient, or credentials.
- When the user says `now`, `right now`, `send it now`, or similar, use `--send-now true`.
- For future reminders, use `manual-handoff` by default.
- Use `schedule` only when you specifically want the script to try the full Outlook scheduling flow automatically.
- Use `local-timer` only when Outlook's scheduling UI cannot be automated reliably and the user accepts the local wait.
- Never claim the reminder was scheduled unless the script returns a confirmed `scheduled` status.
- Report `ready` when the draft is open and the user only needs to complete the final schedule action in Outlook.
- Treat `unverified` as a failure to confirm scheduling, not as success.
- Keep the message concise unless the user asks for more detail.
- Default the recipient to the user's own Outlook address.
- Default the subject to `Reminder: [short topic]`.
- Prefer the wrapper command so the skill always uses one stable executable path.

## Output Format

When you need clarification first, return:

**Follow-up questions**

1. [question]
2. [question]

Use one question when possible, and never ask more than two.

When you have enough information to run the script, restate the plan briefly, run it, and then return:

**Reminder details**

- To: [recipient]
- Subject: [subject]
- Send time: [absolute date and time with timezone]
- Body: [body]

**Status**

[ready, scheduled, unverified, or failed]

If the status is `ready`, tell the user the Outlook window is open and they only need to complete the final schedule click.

If the status is not `scheduled` or `ready`, include one short sentence explaining why Outlook Web automation did not confirm the reminder.

## Failure Modes

Common blockers:

- Microsoft sign-in requires MFA or a human verification step
- Outlook Web changed its compose or `Schedule send` UI labels
- Tenant-specific Outlook Web UI differs from the expected selectors
- Saved session state expired

When blocked, provide the exact subject, body, and send time so the user can finish manually if needed.
