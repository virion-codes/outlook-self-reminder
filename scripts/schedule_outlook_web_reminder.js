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
  --delivery-mode local-timer|schedule|manual-handoff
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
    args["delivery-mode"] || process.env.OUTLOOK_DELIVERY_MODE || "manual-handoff";
  const prepareMs = parseNumber(args["prepare-ms"] ?? process.env.OUTLOOK_PREPARE_MS, 15000);
  const sessionFile =
    resolvePathFromRoot(
      args["session-file"] ||
        process.env.OUTLOOK_SESSION_FILE ||
        path.join(".auth", "outlook-storage-state.json")
    );
  const requestedHeadless = parseBoolean(args.headless ?? process.env.OUTLOOK_HEADLESS, true);
  const requestedKeepOpen = parseBoolean(args["keep-open"] ?? process.env.OUTLOOK_KEEP_OPEN, false);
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

  if (!["local-timer", "schedule", "manual-handoff"].includes(deliveryMode)) {
    throw new Error(
      `Invalid --delivery-mode value "${deliveryMode}". Use "local-timer", "schedule", or "manual-handoff".`
    );
  }

  if (!sendNow && sendAt.getTime() <= Date.now()) {
    throw new Error(`The requested send time "${sendAtRaw}" is in the past.`);
  }

  const manualHandoff = !sendNow && deliveryMode === "manual-handoff";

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
    manualHandoff,
    prepareMs,
    sessionFile,
    hasStoredSession,
    headless: manualHandoff ? false : requestedHeadless,
    keepOpen: manualHandoff ? true : requestedKeepOpen,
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

  const longDateParts = new Intl.DateTimeFormat("en-US", {
    timeZone: timezone,
    year: "numeric",
    month: "long",
    day: "numeric",
  }).formatToParts(sendAt);
  const longDateMap = Object.fromEntries(
    longDateParts.filter((part) => part.type !== "literal").map((part) => [part.type, part.value])
  );
  const calendarAriaDate = `${longDateMap.day}, ${longDateMap.month}, ${longDateMap.year}`;

  return { isoDate, usDate, time24, time12, calendarAriaDate };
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

async function findFirstVisible(locatorFactories) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }

    const limit = Math.min(count, 3);
    for (let i = 0; i < limit; i += 1) {
      const target = locator.nth(i);
      if (await target.isVisible().catch(() => false)) {
        return target;
      }
    }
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

async function readFieldValue(target) {
  try {
    return await target.inputValue();
  } catch {
    // Not a native input.
  }

  const value =
    (await target.getAttribute("value").catch(() => null)) ??
    (await target.textContent().catch(() => null)) ??
    "";
  return value.trim();
}

function normalizeUsDate(value) {
  const match = String(value).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) {
    return String(value).trim();
  }
  const [, month, day, year] = match;
  return `${Number(month)}/${Number(day)}/${year}`;
}

async function clearEditableField(target, page) {
  await target.click().catch(() => {});
  await page.keyboard.press(process.platform === "darwin" ? "Meta+A" : "Control+A").catch(() => {});
  await page.keyboard.press("Backspace").catch(() => {});
}

async function trySetFieldValue(target, value, page) {
  await target.click();

  try {
    await target.fill(value);
  } catch {
    await clearEditableField(target, page);
    await page.keyboard.type(value);
  }

  await page.keyboard.press("Enter").catch(() => {});
  await page.keyboard.press("Tab").catch(() => {});
  await page.waitForTimeout(250);

  const actual = await readFieldValue(target);
  return actual.toLowerCase().includes(String(value).trim().toLowerCase());
}

async function setFirstMatchingField(locatorFactories, values, label, page) {
  for (const factory of locatorFactories) {
    const locator = factory();
    const count = await locator.count().catch(() => 0);
    if (!count) {
      continue;
    }

    const limit = Math.min(count, 3);
    for (let index = 0; index < limit; index += 1) {
      const target = locator.nth(index);
      if (!(await target.isVisible().catch(() => false))) {
        continue;
      }

      for (const value of values) {
        try {
          if (await trySetFieldValue(target, value, page)) {
            return;
          }
        } catch {
          // Try the next candidate.
        }
      }
    }
  }

  throw new Error(`Unable to set the Outlook Web ${label}`);
}

async function setScheduleDateFromCalendar(scheduleDialog, value, calendarAriaDate) {
  const dateInput = await findFirstVisible([
    () => scheduleDialog().locator('input[id^="datePicker-input"]'),
    () => scheduleDialog().locator('input[aria-haspopup="dialog"][role="combobox"]'),
    () => scheduleDialog().locator('input[role="combobox"][aria-haspopup="dialog"]'),
    () => scheduleDialog().getByLabel(/select a date/i),
  ]);

  if (!dateInput) {
    throw new Error("Unable to find the Outlook Web custom date input");
  }

  const currentValue = normalizeUsDate(await readFieldValue(dateInput));
  if (currentValue === normalizeUsDate(value)) {
    return;
  }

  const dayButton = scheduleDialog().locator(`button[aria-label="${calendarAriaDate}"]`).first();
  if (!(await dayButton.isVisible().catch(() => false))) {
    throw new Error(`Unable to find calendar day button for ${calendarAriaDate}`);
  }

  await dayButton.click();

  const updatedValue = normalizeUsDate(await readFieldValue(dateInput));
  if (updatedValue !== normalizeUsDate(value)) {
    throw new Error(`Unable to set the Outlook Web scheduled date`);
  }
}

async function setScheduleTimeDirect(scheduleDialog, values, page) {
  const timeInput = await findFirstVisible([
    () => scheduleDialog().locator('.fui-TimePicker input[role="combobox"]'),
    () => scheduleDialog().locator('.fui-TimePicker input'),
    () => scheduleDialog().getByLabel(/select a time/i),
  ]);

  if (!timeInput) {
    throw new Error("Unable to find the Outlook Web custom time input");
  }

  for (const value of values) {
    try {
      await timeInput.click();
      await timeInput.fill(value);
      await page.keyboard.press("Enter").catch(() => {});
      await page.keyboard.press("Tab").catch(() => {});
      await page.waitForTimeout(250);
      const actual = (await readFieldValue(timeInput)).toLowerCase();
      if (actual.includes(String(value).trim().toLowerCase())) {
        return;
      }
    } catch {
      // Try the alternate time format.
    }
  }

  throw new Error("Unable to set the Outlook Web scheduled time");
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
  const toFieldLocators = [
    () => page.getByRole("combobox", { name: /^to$/i }),
    () => page.getByRole("textbox", { name: /^to$/i }),
    () => page.locator('[aria-label^="To"]').filter({ has: page.locator('[contenteditable="true"]') }),
    () => page.locator('[role="combobox"][aria-label*="To"]'),
    () => page.locator('[role="textbox"][aria-label*="To"]'),
    () => page.locator('input[aria-label^="To"]'),
    () => page.locator('div[aria-label^="To"] input'),
    () => page.locator('div[contenteditable="true"][aria-label*="To"]'),
    () => page.locator('[aria-label*="Add recipients"]'),
  ];

  await waitForAnyVisible(toFieldLocators, 10000);

  try {
    await fillOrTypeFirst(
      toFieldLocators,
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
    structuralMatches: [],
    screenshotPath: null,
    htmlPath: null,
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

  const structureLocators = [
    { label: "dialogs", locator: page.locator('[role="dialog"], [aria-modal="true"]') },
    { label: "menus", locator: page.locator('[role="menu"]') },
    { label: "listboxes", locator: page.locator('[role="listbox"]') },
    { label: "options", locator: page.locator('[role="option"]') },
    { label: "comboboxInputs", locator: page.locator('input[role="combobox"]') },
    { label: "dateInputs", locator: page.locator('input[type="date"], input[aria-label*="Date"]') },
    { label: "timeInputs", locator: page.locator('input[type="time"], input[aria-label*="Time"]') },
    { label: "textboxes", locator: page.locator('[role="textbox"]') },
    { label: "contenteditables", locator: page.locator('[contenteditable="true"]') },
  ];

  for (const { label, locator } of structureLocators) {
    const count = Math.min(await locator.count().catch(() => 0), 5);
    for (let i = 0; i < count; i += 1) {
      const candidate = locator.nth(i);
      const visible = await candidate.isVisible().catch(() => false);
      const text = ((await candidate.innerText().catch(() => "")) || "").trim().slice(0, 300);
      const html = ((await candidate.evaluate((el) => el.outerHTML).catch(() => "")) || "").slice(0, 800);
      diagnostics.structuralMatches.push({ label, visible, text, html });
    }
  }

  try {
    const outputDir = path.join(ROOT_DIR, "output", "playwright");
    fs.mkdirSync(outputDir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[:.]/g, "-");
    const screenshotPath = path.join(outputDir, `outlook-schedule-debug-${stamp}.png`);
    const htmlPath = path.join(outputDir, `outlook-schedule-debug-${stamp}.html`);
    await page.screenshot({ path: screenshotPath, fullPage: true }).catch(() => {});
    fs.writeFileSync(htmlPath, await page.content().catch(() => ""), "utf8");
    diagnostics.screenshotPath = screenshotPath;
    diagnostics.htmlPath = htmlPath;
  } catch {
    // Best-effort diagnostics only.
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

async function waitForManualHandoff(page, browser, timeoutMs = 900000) {
  const deadline = Date.now() + timeoutMs;

  while (Date.now() < deadline) {
    if (page.isClosed()) {
      return;
    }

    if (typeof browser.isConnected === "function" && !browser.isConnected()) {
      return;
    }

    await page.waitForTimeout(500).catch(() => null);
  }
}

async function setCustomSchedule(page, opts, options = {}) {
  const confirm = options.confirm !== false;
  const dialogByTitle = (pattern) =>
    page
      .locator('[role="dialog"], [aria-modal="true"]')
      .filter({ has: page.getByText(pattern) })
      .last();
  let scheduleDialog = () => page.locator('[role="dialog"], [aria-modal="true"]').last();

  const customChoice = [
    () => scheduleDialog().locator('button:has-text("Custom time")'),
    () => scheduleDialog().getByRole("button", { name: /custom time|customized time|pick a date/i }),
    () => scheduleDialog().getByRole("menuitem", { name: /custom time|customized time|pick a date/i }),
    () => scheduleDialog().getByRole("option", { name: /custom time|customized time|pick a date/i }),
    () => scheduleDialog().getByRole("link", { name: /custom time|customized time/i }),
    () => scheduleDialog().locator('[role="menuitem"]:has-text("Custom time")'),
    () => scheduleDialog().locator('[role="option"]:has-text("Custom time")'),
    () => scheduleDialog().locator('[data-automationid*="custom" i]'),
    () => scheduleDialog().locator('text=/custom time|customized time/i'),
  ];

  let customChoiceTarget = await findFirstVisible(customChoice);
  if (!customChoiceTarget) {
    customChoiceTarget = await findFirstVisible([
      () => page.getByRole("button", { name: /custom time|customized time|pick a date/i }),
      () => page.locator('button:has-text("Custom time")'),
      () => page.locator('text=/^Custom time$/i'),
    ]);
  }

  if (customChoiceTarget) {
    const transitionTargets = [
      () => dialogByTitle(/^Set custom date and time$/i),
      () => dialogByTitle(/^Set custom date and time$/i).getByLabel(/select a date|date/i),
      () => dialogByTitle(/^Set custom date and time$/i).getByLabel(/select a time|time/i),
    ];

    let transitioned = null;
    for (let attempt = 0; attempt < 2 && !transitioned; attempt += 1) {
      try {
        await customChoiceTarget.click({ timeout: 5000 });
      } catch {
        await customChoiceTarget.evaluate((el) => el.click()).catch(() => {});
        await customChoiceTarget.press("Enter").catch(() => {});
      }

      transitioned = await waitForAnyVisible(transitionTargets, 5000);
    }

    if (!transitioned) {
      await captureScheduleDiagnostics(page, "Custom time click did not expose editable schedule fields").catch(
        () => {}
      );
      throw new Error("Outlook Web did not open the custom schedule editor after clicking Custom time");
    }

    scheduleDialog = () => page.locator('[role="dialog"], [aria-modal="true"]').last();
  }

  const customDialogVisible = await dialogByTitle(/^Set custom date and time$/i)
    .isVisible()
    .catch(() => false);
  if (!customDialogVisible && (await dialogByTitle(/^Schedule send$/i).isVisible().catch(() => false))) {
    await captureScheduleDiagnostics(page, "Custom time button was not reachable from the initial schedule dialog").catch(
      () => {}
    );
    throw new Error("Outlook Web did not transition from Schedule send to the custom date/time dialog");
  }

  const parts = formatScheduleParts(opts.sendAt, opts.timezone);
  const activeDialog = scheduleDialog();

  const ready = await waitForAnyVisible(
    [
      () => activeDialog.locator('input[id^="datePicker-input"]'),
      () => activeDialog.locator('.fui-TimePicker input[role="combobox"]'),
      () => activeDialog.getByText(/^Select a date$/i),
      () => activeDialog.getByText(/^Select a time$/i),
    ],
    10000
  );

  if (!ready) {
    await captureScheduleDiagnostics(page, "Custom date/time dialog appeared but its fields did not become ready").catch(
      () => {}
    );
    throw new Error("Outlook Web custom schedule dialog did not become ready");
  }

  try {
    await setScheduleDateFromCalendar(() => activeDialog, parts.usDate, parts.calendarAriaDate);
    await setScheduleTimeDirect(() => activeDialog, [parts.time24, parts.time12], page);
  } catch (error) {
    await captureScheduleDiagnostics(page, error.message).catch(() => {});
    throw error;
  }

  if (confirm) {
    await clickFirst(
      [
        () => activeDialog.getByRole("button", { name: /^send$/i }),
        () => activeDialog.getByRole("button", { name: /schedule send/i }),
        () => activeDialog.getByRole("button", { name: /^ok$/i }),
        () => activeDialog.locator('button[type="submit"]'),
        () => page.getByRole("button", { name: /schedule send/i }),
        () => page.locator('button[type="submit"]'),
      ],
      "Schedule send confirm button"
    );
  }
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
  let loggedIn = false;
  let failure = null;
  try {
    await openComposePage(page, opts);
    loggedIn = await completeMicrosoftLogin(page, opts);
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
    } else if (opts.manualHandoff) {
      await openScheduleSend(page);
      await setCustomSchedule(page, opts, { confirm: false });
      console.log(
        JSON.stringify(
          {
            status: "ready",
            to: opts.to,
            subject: opts.subject,
            sendAt: opts.sendAtRaw,
            timezone: opts.timezone,
            action: "Review the prefilled date and time, then click Schedule send in the open Outlook window.",
          },
          null,
          2
        )
      );
      await waitForManualHandoff(page, browser);
      return;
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
            status:
              opts.sendNow || opts.deliveryMode === "local-timer" || scheduleOutcome === "sent"
                ? "sent"
                : "scheduled",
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

    if (opts.keepOpen && !opts.manualHandoff) {
      await page.waitForTimeout(300000);
    }
  } catch (error) {
    failure = error;
    throw error;
  } finally {
    if (failure && opts.keepOpen && !opts.headless) {
      await page.waitForTimeout(300000).catch(() => null);
    }
    await context.close().catch(() => {});
    await browser.close().catch(() => {});
  }
}

main().catch((error) => {
  console.error(error.message);
  process.exit(1);
});
