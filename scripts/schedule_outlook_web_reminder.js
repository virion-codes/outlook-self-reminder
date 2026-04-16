#!/usr/bin/env node

const fs = require("fs");
const path = require("path");
const { chromium } = require("playwright");

const ROOT_DIR = path.join(__dirname, "..");
const ENV_FILE = path.join(__dirname, "..", ".env");

loadEnvFile(ENV_FILE);

function parseArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i];
    if (!token.startsWith("--")) {
      continue;
    }
    const key = token.slice(2);
    const next = argv[i + 1];
    if (!next || next.startsWith("--")) {
      args[key] = "true";
      continue;
    }
    args[key] = next;
    i += 1;
  }
  return args;
}

function usage() {
  console.log(`Usage:
  node scripts/schedule_outlook_web_reminder.js \\
    --message 'Submit expense report' \\
    --send-at '2026-04-18T15:00:00-06:00'

Optional:
  --email you@example.com
  --password 'secret'
  --to you@example.com
  --subject 'Reminder: submit expense report'
  --timezone America/Denver
  --send-now true
  --delivery-mode local-timer|schedule
  --prepare-ms 15000
  --session-file /path/to/outlook-state.json
  --headless true|false
  --timeout-ms 30000
  --keep-open true

Environment:
  OUTLOOK_EMAIL
  OUTLOOK_PASSWORD
  OUTLOOK_TO
  OUTLOOK_SUBJECT
  OUTLOOK_TIMEZONE
  OUTLOOK_SEND_NOW
  OUTLOOK_DELIVERY_MODE
  OUTLOOK_PREPARE_MS
  OUTLOOK_SESSION_FILE
  OUTLOOK_HEADLESS
  OUTLOOK_TIMEOUT_MS
  OUTLOOK_KEEP_OPEN
`);
}

function required(args, name) {
  const value = args[name];
  if (!value) {
    throw new Error(`Missing required argument --${name}`);
  }
  return value;
}

function resolveOptions(args) {
  if (args.help === "true") {
    usage();
    process.exit(0);
  }

  const email = args.email || process.env.OUTLOOK_EMAIL;
  const password = args.password || process.env.OUTLOOK_PASSWORD;
  const message = required(args, "message");
  const sendNow = parseBoolean(args["send-now"] ?? process.env.OUTLOOK_SEND_NOW, false);
  const sendAtInput = args["send-at"];
  const to = args.to || process.env.OUTLOOK_TO || email;
  const subject = args.subject || process.env.OUTLOOK_SUBJECT;
  const timezone =
    args.timezone ||
    process.env.OUTLOOK_TIMEZONE ||
    Intl.DateTimeFormat().resolvedOptions().timeZone ||
    "UTC";
  const deliveryMode =
    args["delivery-mode"] || process.env.OUTLOOK_DELIVERY_MODE || "schedule";
  const prepareMs = parseNumber(args["prepare-ms"] ?? process.env.OUTLOOK_PREPARE_MS, 15000);
  const sessionFile =
    resolvePathFromRoot(
      args["session-file"] ||
        process.env.OUTLOOK_SESSION_FILE ||
        path.join(".auth", "outlook-storage-state.json")
    );
  const headless = parseBoolean(args.headless ?? process.env.OUTLOOK_HEADLESS, true);
  const keepOpen = parseBoolean(args["keep-open"] ?? process.env.OUTLOOK_KEEP_OPEN, false);
  const timeoutMs = parseNumber(args["timeout-ms"] ?? process.env.OUTLOOK_TIMEOUT_MS, 30000);
  const hasStoredSession = hasUsableSessionFile(sessionFile);

  if (!message) {
    throw new Error("Missing reminder message. Pass --message.");
  }

  if (!sendNow && !sendAtInput) {
    throw new Error("Missing send time. Pass --send-at or use --send-now true.");
  }

  const sendAt = sendNow ? new Date() : new Date(sendAtInput);
  const sendAtRaw = sendNow ? sendAt.toISOString() : sendAtInput;

  if (Number.isNaN(sendAt.getTime())) {
    throw new Error(
      `Invalid --send-at value "${sendAtRaw}". Use an absolute ISO-8601 timestamp.`
    );
  }

  if (!email) {
    throw new Error("Missing Outlook address. Pass --email or set OUTLOOK_EMAIL.");
  }

  if (!password && !hasStoredSession) {
    throw new Error(
      "Missing Outlook password. Pass --password or set OUTLOOK_PASSWORD, or provide a saved Playwright session file."
    );
  }

  if (!["local-timer", "schedule"].includes(deliveryMode)) {
    throw new Error(
      `Invalid --delivery-mode value "${deliveryMode}". Use "local-timer" or "schedule".`
    );
  }

  if (!sendNow && sendAt.getTime() <= Date.now()) {
    throw new Error(`The requested send time "${sendAtRaw}" is in the past.`);
  }

  return {
    email,
    password,
    to,
    subject: subject || deriveSubject(message),
    message,
    timezone,
    sendAt,
    sendAtRaw,
    sendNow,
    deliveryMode,
    prepareMs,
    sessionFile,
    hasStoredSession,
    headless,
    keepOpen,
    timeoutMs,
  };
}

function loadEnvFile(filePath) {
  if (!fs.existsSync(filePath)) {
    return;
  }

  const envLines = fs.readFileSync(filePath, "utf8").split(/\r?\n/);

  for (const rawLine of envLines) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) {
      continue;
    }

    const separatorIndex = line.indexOf("=");
    if (separatorIndex === -1) {
      continue;
    }

    const key = line.slice(0, separatorIndex).trim();
    if (!key || process.env[key] !== undefined) {
      continue;
    }

    let value = line.slice(separatorIndex + 1).trim();
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      value = value.slice(1, -1);
    }

    process.env[key] = value;
  }
}

function resolvePathFromRoot(filePath) {
  if (path.isAbsolute(filePath)) {
    return filePath;
  }
  return path.join(ROOT_DIR, filePath);
}

function hasUsableSessionFile(filePath) {
  try {
    return fs.existsSync(filePath) && fs.statSync(filePath).size > 0;
  } catch {
    return false;
  }
}

function parseBoolean(value, fallback) {
  if (value === undefined || value === null || value === "") {
    return fallback;
  }
  return String(value).toLowerCase() !== "false";
}

function parseNumber(value, fallback) {
  if (value === undefined || value === null || value === "") {
    return fallback;
  }

  const parsed = Number(value);
  if (Number.isNaN(parsed)) {
    throw new Error(`Invalid numeric value "${value}".`);
  }

  return parsed;
}

function deriveSubject(message) {
  const first = message.trim().replace(/\.$/, "");
  return `Reminder: ${first.charAt(0).toLowerCase() + first.slice(1)}`;
}

function formatScheduleParts(sendAt, timezone) {
  const dateParts = new Intl.DateTimeFormat("en-US", {
    timeZone: timezone,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(sendAt);

  const timeParts = new Intl.DateTimeFormat("en-US", {
    timeZone: timezone,
    hour: "numeric",
    minute: "2-digit",
    hour12: true,
  }).formatToParts(sendAt);

  const dateMap = Object.fromEntries(
    dateParts.filter((part) => part.type !== "literal").map((part) => [part.type, part.value])
  );
  const timeMap = Object.fromEntries(
    timeParts.filter((part) => part.type !== "literal").map((part) => [part.type, part.value])
  );

  const isoDate = `${dateMap.year}-${dateMap.month}-${dateMap.day}`;
  const usDate = `${dateMap.month}/${dateMap.day}/${dateMap.year}`;
  const hour24 = new Intl.DateTimeFormat("en-US", {
    timeZone: timezone,
    hour: "2-digit",
    hour12: false,
  }).format(sendAt);
  const minute = timeMap.minute;
  const ampm = (timeMap.dayPeriod || "").toUpperCase();
  const time24 = `${hour24}:${minute}`;
  const time12 = `${timeMap.hour}:${minute} ${ampm}`.trim();

  return { isoDate, usDate, time24, time12 };
}

async function clickFirst(locatorFactories, label) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }
    const target = locator.first();
    if (await target.isVisible().catch(() => false)) {
      await target.click();
      return;
    }
  }
  throw new Error(`Unable to find clickable element for ${label}`);
}

async function waitForAnyVisible(locatorFactories, timeoutMs, pollMs = 200) {
  const deadline = Date.now() + timeoutMs;

  while (Date.now() < deadline) {
    for (const factory of locatorFactories) {
      const locator = factory();
      const count = await locator.count().catch(() => 0);
      if (!count) {
        continue;
      }

      const target = locator.first();
      if (await target.isVisible().catch(() => false)) {
        return target;
      }
    }

    await new Promise((resolve) => setTimeout(resolve, pollMs));
  }

  return null;
}

async function fillFirst(locatorFactories, value, label) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }
    const target = locator.first();
    if (await target.isVisible().catch(() => false)) {
      await target.fill(value);
      return;
    }
  }
  throw new Error(`Unable to find input for ${label}`);
}

async function fillFirstAndCommit(locatorFactories, value, label, page) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }

    const target = locator.first();
    if (!(await target.isVisible().catch(() => false))) {
      continue;
    }

    try {
      await target.click();
      await target.fill(value);
      await page.keyboard.press("Tab").catch(() => {});
      await page.waitForTimeout(150);
      return;
    } catch {
      // Try the next locator.
    }
  }

  throw new Error(`Unable to find input for ${label}`);
}

async function fillOrTypeFirst(locatorFactories, value, label, page) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }
    const target = locator.first();
    if (!(await target.isVisible().catch(() => false))) {
      continue;
    }

    try {
      await target.fill(value);
      return;
    } catch {
      // Some Outlook recipient editors are contenteditable/combobox elements.
    }

    try {
      await target.click();
      await page.keyboard.press(process.platform === "darwin" ? "Meta+A" : "Control+A").catch(() => {});
      await page.keyboard.type(value);
      return;
    } catch {
      // Try the next locator.
    }
  }

  throw new Error(`Unable to find input for ${label}`);
}

async function captureComposeDiagnostics(page, reason) {
  const diagnostics = {
    reason,
    url: page.url(),
    title: await page.title().catch(() => ""),
    visibleCandidates: [],
  };

  const selectors = [
    '[aria-label^="To"]',
    '[aria-label*="Add recipients"]',
    '[role="combobox"][aria-label*="To"]',
    '[role="textbox"][aria-label*="To"]',
    'input[aria-label^="To"]',
    'div[contenteditable="true"][aria-label*="To"]',
  ];

  for (const selector of selectors) {
    const count = await page.locator(selector).count().catch(() => 0);
    if (!count) {
      continue;
    }
    diagnostics.visibleCandidates.push({
      selector,
      count,
    });
  }

  console.error(JSON.stringify(diagnostics, null, 2));
}

async function typeIntoBody(page, value) {
  const bodyLocators = [
    () => page.locator('[aria-label="Message body"]').filter({ has: page.locator('[contenteditable="true"]') }),
    () => page.locator('[contenteditable="true"][role="textbox"]'),
    () => page.locator('div[contenteditable="true"]'),
  ];

  for (const factory of bodyLocators) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }
    const target = locator.first();
    if (await target.isVisible().catch(() => false)) {
      await target.click();
      await page.keyboard.press(process.platform === "darwin" ? "Meta+A" : "Control+A").catch(() => {});
      await page.keyboard.type(value);
      return;
    }
  }

  throw new Error("Unable to find the Outlook Web message body editor");
}

async function completeMicrosoftLogin(page, opts) {
  const signInIndicators = [
    page.locator('input[type="email"]'),
    page.locator('input[name="loginfmt"]'),
    page.getByRole("button", { name: /sign in/i }),
  ];
  let needsLogin = false;

  for (const locator of signInIndicators) {
    try {
      if (await locator.first().isVisible({ timeout: 3000 })) {
        needsLogin = true;
        break;
      }
    } catch {
      // Keep checking other sign-in indicators.
    }
  }

  if (!needsLogin) {
    return false;
  }

  if (!opts.password) {
    throw new Error(
      "Outlook Web requires sign-in, but no password was provided and the saved session was not sufficient."
    );
  }

  await fillFirst(
    [
      () => page.locator('input[type="email"]'),
      () => page.locator('input[name="loginfmt"]'),
    ],
    opts.email,
    "Microsoft email sign-in"
  );

  await clickFirst(
    [
      () => page.locator('#idSIButton9'),
      () => page.getByRole("button", { name: /next|sign in/i }),
      () => page.locator('input[type="submit"]'),
    ],
    "Microsoft next button"
  );

  await waitForAnyVisible(
    [
      () => page.locator('input[type="password"]'),
      () => page.locator('input[name="passwd"]'),
    ],
    10000
  );

  await fillFirst(
    [
      () => page.locator('input[type="password"]'),
      () => page.locator('input[name="passwd"]'),
    ],
    opts.password,
    "Microsoft password"
  );

  await clickFirst(
    [
      () => page.locator('#idSIButton9'),
      () => page.getByRole("button", { name: /sign in|next/i }),
      () => page.locator('input[type="submit"]'),
    ],
    "Microsoft password submit button"
  );

  const staySignedIn = page.getByRole("button", { name: /yes|no/i });
  if (await staySignedIn.first().isVisible({ timeout: 5000 }).catch(() => false)) {
    const yesButton = page.getByRole("button", { name: /^yes$/i });
    if (await yesButton.count().catch(() => 0)) {
      await yesButton.first().click();
    } else {
      await staySignedIn.first().click();
    }
  }

  return true;
}

async function openComposePage(page, opts) {
  await page.goto("https://outlook.office.com/mail/deeplink/compose", {
    waitUntil: "domcontentloaded",
    timeout: opts.timeoutMs,
  });

  const composeReady = await waitForAnyVisible(
    [
      () => page.locator('[aria-label^="To"]'),
      () => page.locator('[role="combobox"][aria-label*="To"]'),
      () => page.locator('input[aria-label*="Subject"]'),
      () => page.locator('[contenteditable="true"][role="textbox"]'),
      () => page.locator('input[type="email"]'),
      () => page.locator('input[name="loginfmt"]'),
    ],
    Math.min(opts.timeoutMs, 15000)
  );

  if (!composeReady) {
    throw new Error("Outlook Web compose page did not become ready in time.");
  }
}

async function composeEmail(page, opts) {
  try {
    await fillOrTypeFirst(
      [
        () => page.getByRole("combobox", { name: /^to$/i }),
        () => page.getByRole("textbox", { name: /^to$/i }),
        () => page.locator('[aria-label^="To"]').filter({ has: page.locator('[contenteditable="true"]') }),
        () => page.locator('[role="combobox"][aria-label*="To"]'),
        () => page.locator('[role="textbox"][aria-label*="To"]'),
        () => page.locator('input[aria-label^="To"]'),
        () => page.locator('div[aria-label^="To"] input'),
        () => page.locator('div[contenteditable="true"][aria-label*="To"]'),
        () => page.locator('[aria-label*="Add recipients"]'),
      ],
      opts.to,
      "To field",
      page
    );
  } catch (error) {
    await captureComposeDiagnostics(page, error.message);
    throw error;
  }

  await page.keyboard.press("Enter").catch(() => {});

  await fillFirst(
    [
      () => page.getByRole("textbox", { name: /add a subject|subject/i }),
      () => page.locator('input[aria-label*="Subject"]'),
      () => page.locator('input[placeholder*="Add a subject"]'),
    ],
    opts.subject,
    "Subject field"
  );

  const humanTime = new Intl.DateTimeFormat("en-US", {
    timeZone: opts.timezone,
    dateStyle: "full",
    timeStyle: "short",
  }).format(opts.sendAt);
  const body = `Reminder for ${humanTime}: ${opts.message}`;
  await typeIntoBody(page, body);
}

async function openSendMenu(page) {
  // In Outlook's split-send UI, the main Send button and the menu trigger are separate.
  // Never click the plain Send button here or we may send immediately instead of opening scheduling options.
  await clickFirst(
    [
      () => page.locator('button[aria-label*="More send options"]'),
      () => page.locator('[aria-label*="More send options"]'),
      () => page.locator('button[aria-label*="Send options"]'),
      () => page.locator('[aria-label*="Send options"]'),
      () => page.locator('button[title*="Send options"]'),
      () => page.locator('button[aria-haspopup="menu"][aria-label*="Send"]'),
      () => page.locator('button[aria-expanded][aria-label*="Send"]').filter({ hasNotText: /^send$/i }),
      () => page.getByRole("button", { name: /more send options|send options/i }),
    ],
    "Send dropdown"
  );
}

async function captureScheduleDiagnostics(page, reason) {
  const diagnostics = {
    reason,
    url: page.url(),
    title: await page.title().catch(() => ""),
    buttons: [],
    menuitems: [],
  };

  const buttonLocators = [
    page.locator('button:visible'),
    page.locator('[role="button"]:visible'),
  ];

  for (const locator of buttonLocators) {
    const count = Math.min(await locator.count().catch(() => 0), 20);
    for (let i = 0; i < count; i += 1) {
      const candidate = locator.nth(i);
      const text = (await candidate.innerText().catch(() => "")).trim();
      const ariaLabel = (await candidate.getAttribute("aria-label").catch(() => "")) || "";
      const title = (await candidate.getAttribute("title").catch(() => "")) || "";
      if (text || ariaLabel || title) {
        diagnostics.buttons.push({ text, ariaLabel, title });
      }
    }
    if (diagnostics.buttons.length) {
      break;
    }
  }

  const menuitems = page.locator('[role="menuitem"]:visible');
  const menuCount = Math.min(await menuitems.count().catch(() => 0), 20);
  for (let i = 0; i < menuCount; i += 1) {
    const text = (await menuitems.nth(i).innerText().catch(() => "")).trim();
    if (text) {
      diagnostics.menuitems.push(text);
    }
  }

  console.error(JSON.stringify(diagnostics, null, 2));
}

async function openScheduleSend(page) {
  const directSchedule = await waitForAnyVisible(
    [
      () => page.getByRole("button", { name: /schedule send/i }),
      () => page.getByRole("menuitem", { name: /schedule send/i }),
      () => page.locator('[aria-label*="Schedule send"]'),
    ],
    1500
  );
  if (directSchedule) {
    await directSchedule.click();
    return;
  }

  await openSendMenu(page);
  await waitForAnyVisible(
    [
      () => page.getByRole("menuitem", { name: /schedule send/i }),
      () => page.getByRole("button", { name: /schedule send/i }),
      () => page.getByRole("link", { name: /schedule send/i }),
      () => page.locator('[role="menuitem"][aria-label*="Schedule send"]'),
      () => page.locator('text=/^Schedule send$/i'),
    ],
    3000
  );

  try {
    await clickFirst(
      [
        () => page.getByRole("menuitem", { name: /schedule send/i }),
        () => page.getByRole("button", { name: /schedule send/i }),
        () => page.getByRole("link", { name: /schedule send/i }),
        () => page.locator('[role="menuitem"][aria-label*="Schedule send"]'),
        () => page.locator('text=/^Schedule send$/i'),
      ],
      "Schedule send menu item"
    );
  } catch (error) {
    await captureScheduleDiagnostics(page, error.message);
    throw error;
  }
}

async function sendNow(page) {
  await clickFirst(
    [
      () => page.locator('button[aria-label*="Send"]').filter({ hasNotText: /schedule/i }),
      () => page.getByRole("button", { name: /^send$/i }),
      () => page.locator('button[title="Send"]'),
      () => page.locator('[aria-label*="Send"]').filter({ hasNotText: /schedule/i }),
    ],
    "Send button"
  );
}

async function setCustomSchedule(page, opts) {
  const scheduleDialog = () =>
    page
      .locator('[role="dialog"], [aria-modal="true"]')
      .filter({
        has: page.locator(
          'input[type="date"], input[type="time"], input[aria-label*="Date"], input[aria-label*="Time"]'
        ),
      });

  const customChoice = [
    () => page.getByRole("button", { name: /custom time|customized time|pick a date/i }),
    () => page.getByRole("link", { name: /custom time|customized time/i }),
    () => page.locator('text=/custom time|customized time/i'),
  ];

  try {
    await clickFirst(customChoice, "Custom time");
  } catch {
    // Some tenants land directly on editable date and time inputs.
  }

  const parts = formatScheduleParts(opts.sendAt, opts.timezone);

  const dateInputs = [
    () => scheduleDialog().locator('input[type="date"]'),
    () => scheduleDialog().getByRole("textbox", { name: /date/i }),
    () => scheduleDialog().locator('input[aria-label*="Date"]'),
    () => page.locator('input[type="date"]'),
    () => page.getByRole("textbox", { name: /date/i }),
    () => page.locator('input[aria-label*="Date"]'),
  ];

  const timeInputs = [
    () => scheduleDialog().locator('input[type="time"]'),
    () => scheduleDialog().getByRole("textbox", { name: /time/i }),
    () => scheduleDialog().locator('input[aria-label*="Time"]'),
    () => page.locator('input[type="time"]'),
    () => page.getByRole("textbox", { name: /time/i }),
    () => page.locator('input[aria-label*="Time"]'),
  ];

  let dateSet = false;
  for (const value of [parts.isoDate, parts.usDate]) {
    try {
      await fillFirstAndCommit(dateInputs, value, "scheduled date", page);
      dateSet = true;
      break;
    } catch {
      // Try the alternate format.
    }
  }
  if (!dateSet) {
    throw new Error("Unable to set the Outlook Web scheduled date");
  }

  let timeSet = false;
  for (const value of [parts.time24, parts.time12]) {
    try {
      await fillFirstAndCommit(timeInputs, value, "scheduled time", page);
      timeSet = true;
      break;
    } catch {
      // Try the alternate format.
    }
  }
  if (!timeSet) {
    throw new Error("Unable to set the Outlook Web scheduled time");
  }

  await clickFirst(
    [
      () => scheduleDialog().getByRole("button", { name: /^send$/i }),
      () => scheduleDialog().getByRole("button", { name: /schedule send/i }),
      () => scheduleDialog().getByRole("button", { name: /^ok$/i }),
      () => scheduleDialog().locator('button[type="submit"]'),
      () => page.getByRole("button", { name: /schedule send/i }),
      () => page.locator('button[type="submit"]'),
    ],
    "Schedule send confirm button"
  );
}

async function confirmScheduled(page, timeoutMs) {
  const confirmationCandidates = [
    page.locator('text=/scheduled/i'),
    page.locator('text=/will be sent/i'),
    page.locator('text=/message remains in the drafts folder/i'),
  ];
  const sentCandidates = [
    page.locator('text=/^message sent$/i'),
    page.locator('text=/message sent\\.?/i'),
    page.locator('text=/sent\\.?( your message)?/i'),
    page.getByRole("button", { name: /undo/i }),
  ];

  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    for (const locator of confirmationCandidates) {
      try {
        if (await locator.first().isVisible({ timeout: 500 })) {
          return "scheduled";
        }
      } catch {
        // Keep checking.
      }
    }

    for (const locator of sentCandidates) {
      try {
        if (await locator.first().isVisible({ timeout: 500 })) {
          return "sent";
        }
      } catch {
        // Keep checking.
      }
    }

    await page.waitForTimeout(250);
  }

  return "unverified";
}

async function isComposeStillOpen(page) {
  const composeIndicators = [
    page.locator('input[aria-label*="Subject"]'),
    page.locator('input[placeholder*="Add a subject"]'),
    page.locator('[contenteditable="true"][role="textbox"]'),
    page.locator('button[aria-label*="Send"]').filter({ hasNotText: /schedule/i }),
    page.getByRole("button", { name: /^send$/i }),
  ];

  for (const locator of composeIndicators) {
    try {
      if (await locator.first().isVisible({ timeout: 500 })) {
        return true;
      }
    } catch {
      // Keep checking.
    }
  }

  return false;
}

async function confirmSent(page, timeoutMs) {
  const confirmationCandidates = [
    page.locator('text=/^message sent$/i'),
    page.locator('text=/message sent\\.?/i'),
    page.locator('text=/sent\\.?( your message)?/i'),
    page.getByRole("button", { name: /undo/i }),
  ];

  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    let sawConfirmation = false;

    for (const locator of confirmationCandidates) {
      try {
        if (await locator.first().isVisible({ timeout: 500 })) {
          sawConfirmation = true;
          break;
        }
      } catch {
        // Keep checking.
      }
    }

    if (sawConfirmation && !(await isComposeStillOpen(page))) {
      return true;
    }

    await page.waitForTimeout(250);
  }

  return false;
}

async function ensureDirectory(filePath) {
  await fs.promises.mkdir(path.dirname(filePath), { recursive: true });
}

async function waitUntil(targetTime) {
  const remainingMs = targetTime.getTime() - Date.now();
  if (remainingMs <= 0) {
    return;
  }

  await new Promise((resolve) => setTimeout(resolve, remainingMs));
}

async function launchBrowser(opts) {
  try {
    return await chromium.launch({
      headless: opts.headless,
      chromiumSandbox: false,
    });
  } catch (error) {
    const message = String(error && error.message ? error.message : error);
    if (/sandbox_host_linux|Operation not permitted|Target page, context or browser has been closed/i.test(message)) {
      throw new Error(
        "Playwright could not launch Chromium in this environment. Run the skill outside the current sandbox or in a local shell with browser access."
      );
    }
    throw error;
  }
}

async function main() {
  const opts = resolveOptions(parseArgs(process.argv.slice(2)));
  await ensureDirectory(opts.sessionFile);

  const launchAt =
    opts.sendNow
      ? new Date()
      : opts.deliveryMode === "local-timer"
      ? new Date(Math.max(Date.now(), opts.sendAt.getTime() - opts.prepareMs))
      : new Date();

  await waitUntil(launchAt);

  const browser = await launchBrowser(opts);
  const context = await browser.newContext(
    opts.hasStoredSession
      ? { storageState: opts.sessionFile }
      : undefined
  );
  const page = await context.newPage();
  page.setDefaultTimeout(opts.timeoutMs);

  let delivered = false;
  let scheduleOutcome = "unverified";
  try {
    await openComposePage(page, opts);
    const loggedIn = await completeMicrosoftLogin(page, opts);
    if (loggedIn) {
      await openComposePage(page, opts);
    }
    await context.storageState({ path: opts.sessionFile });

    await composeEmail(page, opts);
    if (opts.sendNow) {
      await sendNow(page);
      delivered = await confirmSent(page, 10000);
    } else if (opts.deliveryMode === "local-timer") {
      await waitUntil(opts.sendAt);
      await sendNow(page);
      delivered = await confirmSent(page, 10000);
    } else {
      await openScheduleSend(page);
      await setCustomSchedule(page, opts);
      scheduleOutcome = await confirmScheduled(page, 10000);
      delivered = scheduleOutcome === "scheduled";
    }

    if (delivered) {
      console.log(
        JSON.stringify(
          {
            status: opts.sendNow || opts.deliveryMode === "local-timer" ? "sent" : "scheduled",
            to: opts.to,
            subject: opts.subject,
            sendAt: opts.sendAtRaw,
            timezone: opts.timezone,
            deliveryMode: opts.sendNow ? "immediate" : opts.deliveryMode,
            usedStoredSession: !loggedIn,
            sessionFile: opts.sessionFile,
          },
          null,
          2
        )
      );
    } else {
      if (!opts.sendNow && opts.deliveryMode === "schedule") {
        await captureScheduleDiagnostics(
          page,
          scheduleOutcome === "sent"
            ? "Outlook appears to have sent the message immediately instead of scheduling it."
            : "Outlook Web did not expose a recognizable scheduling confirmation."
        ).catch(() => {});
      }
      console.log(
        JSON.stringify(
          {
            status: "unverified",
            reason:
              opts.sendNow || opts.deliveryMode === "local-timer"
                ? "Outlook Web did not expose a recognizable send confirmation after clicking Send."
                : scheduleOutcome === "sent"
                ? "Outlook appears to have sent the message immediately instead of confirming Schedule send."
                : "Outlook Web did not expose a recognizable scheduling confirmation. Review selectors or tenant-specific UI.",
            to: opts.to,
            subject: opts.subject,
            sendAt: opts.sendAtRaw,
            timezone: opts.timezone,
            deliveryMode: opts.sendNow ? "immediate" : opts.deliveryMode,
            sessionFile: opts.sessionFile,
          },
          null,
          2
        )
      );
      process.exitCode = 2;
    }

    if (opts.keepOpen) {
      await page.waitForTimeout(300000);
    }
  } finally {
    await context.close().catch(() => {});
    await browser.close().catch(() => {});
  }
}

main().catch((error) => {
  console.error(error.message);
  process.exit(1);
});
