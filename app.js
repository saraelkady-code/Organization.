const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];

const app = {
  state: null,
  database: null,
  storageFallback: false,
  microsoftClient: null,
  microsoftClientId: null,
  microsoftRedirectPromise: null,
  activeView: "dashboard",
  calendarMode: "month",
  calendarDate: new Date(),
  taskFilter: "open",
  editing: null,
  remindersSeen: new Set(),
  pendingAccent: undefined,
  pendingLogoStyle: undefined,
  pendingChristmasTheme: undefined,
  homeIconRenderId: 0,
};

const accentPalette = {
  green: "#218c4b",
  red: "#c9343a",
  blue: "#4c84c4",
  purple: "#7542a5",
  pink: "#c33f80",
  orange: "#c45b1a",
  yellow: "#a87900",
};
const logoDesigns = ["classic", "3d", "grid", "agenda", "checklist"];
const categoryColors = {
  Personal: "#7195d8", Work: "#7195d8", Health: "#e3a17b",
  Family: "#72b89d", Reminder: "#73b89b", "Google Calendar": "#4f8dca",
};
const weekDays = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const MSAL_SCRIPT_URL = "https://alcdn.msauth.net/browser/2.38.0/js/msal-browser.min.js";
const MICROSOFT_CLIENT_ID = ""; // Public Application (client) ID; never put a client secret here.
const OUTLOOK_SCOPES = ["Calendars.ReadWrite"];
const OUTLOOK_ACCOUNT_KEY = "organization-outlook-account";
let msalScriptPromise = null;

function localDateKey(date) {
  const parts = new Intl.DateTimeFormat("en-CA", { timeZone: timezone(), year: "numeric", month: "2-digit", day: "2-digit" }).formatToParts(date);
  const values = Object.fromEntries(parts.map((part) => [part.type, part.value]));
  return `${values.year}-${values.month}-${values.day}`;
}
function timezone() { return app.state?.settings?.timezone || "Europe/Berlin"; }
function parseDate(value) {
  if (!value) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return new Date(`${value}T12:00:00`);
  return new Date(value);
}
function formatDate(value, options = {}) {
  const date = value instanceof Date ? value : parseDate(value);
  if (!date || Number.isNaN(date.getTime())) return "";
  return new Intl.DateTimeFormat(undefined, { timeZone: timezone(), ...options }).format(date);
}
function formatTime(value, options = {}) {
  const date = parseDate(value);
  if (!date) return "";
  return new Intl.DateTimeFormat(undefined, {
    timeZone: timezone(), hour: "numeric", minute: "2-digit",
    hour12: app.state?.settings?.timeFormat === "12", ...options,
  }).format(date);
}
function inputDateTime(value) {
  const date = value ? parseDate(value) : new Date();
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: timezone(), year: "numeric", month: "2-digit", day: "2-digit",
    hour: "2-digit", minute: "2-digit", hourCycle: "h23",
  }).formatToParts(date);
  const values = Object.fromEntries(parts.map((part) => [part.type, part.value]));
  return `${values.year}-${values.month}-${values.day}T${values.hour}:${values.minute}`;
}
function toApiDateTime(value) {
  if (!value) return null;
  if (/[zZ]|[+-]\d{2}:\d{2}$/.test(value)) return new Date(value).toISOString();
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (!match) throw new Error("Enter a valid date and time.");
  const [, year, month, day, hours = "00", minutes = "00", seconds = "00"] = match;
  const desired = Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hours), Number(minutes), Number(seconds));
  let timestamp = desired;
  const formatter = new Intl.DateTimeFormat("en-CA", {
    timeZone: timezone(), year: "numeric", month: "2-digit", day: "2-digit",
    hour: "2-digit", minute: "2-digit", second: "2-digit", hourCycle: "h23",
  });
  for (let attempt = 0; attempt < 4; attempt += 1) {
    const parts = Object.fromEntries(formatter.formatToParts(new Date(timestamp)).map((part) => [part.type, part.value]));
    const represented = Date.UTC(Number(parts.year), Number(parts.month) - 1, Number(parts.day), Number(parts.hour), Number(parts.minute), Number(parts.second));
    const difference = desired - represented;
    timestamp += difference;
    if (!difference) break;
  }
  return new Date(timestamp).toISOString();
}
function escaped(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[char]));
}
function validAccent(value) {
  return value === "" || Object.prototype.hasOwnProperty.call(accentPalette, value) || (typeof value === "string" && /^#[0-9a-f]{6}$/i.test(value));
}
function accentName(value, fallback) {
  if (Object.prototype.hasOwnProperty.call(accentPalette, value)) return value;
  if (typeof value !== "string" || !/^#[0-9a-f]{6}$/i.test(value)) return fallback;
  const rgb = value.slice(1).match(/.{2}/g).map((part) => parseInt(part, 16));
  return Object.entries(accentPalette).reduce((closest, [name, hex]) => {
    const candidate = hex.slice(1).match(/.{2}/g).map((part) => parseInt(part, 16));
    const distance = rgb.reduce((sum, channel, index) => sum + (channel - candidate[index]) ** 2, 0);
    return distance < closest.distance ? { name, distance } : closest;
  }, { name: fallback, distance: Infinity }).name;
}
function colorFor(item) { return item.color || categoryColors[item.category] || "#7195d8"; }
function sameDay(a, b) { return localDateKey(a) === localDateKey(b); }
function startOfWeek(date, monday = true) {
  const result = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const offset = monday ? (result.getDay() + 6) % 7 : result.getDay();
  result.setDate(result.getDate() - offset);
  return result;
}
function dateLabel(date, options = { month: "long", year: "numeric" }) {
  return new Intl.DateTimeFormat(undefined, { timeZone: timezone(), ...options }).format(date);
}
function eventRangeLabel(event) {
  if (event.allDay) return "All day";
  return `${formatTime(event.start)} – ${formatTime(event.end)}`;
}
function durationLabel(minutes) {
  if (minutes < 60) return `${minutes}m`;
  const hours = Math.floor(minutes / 60);
  const remaining = minutes % 60;
  return remaining ? `${hours}h ${remaining}m` : `${hours}h`;
}

function isClientId(value) {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(String(value || "").trim());
}

function normalizeAttendees(value) {
  const entries = Array.isArray(value) ? value : String(value || "").split(/[,;\n]/);
  const attendees = [...new Set(entries.map((entry) => String(entry).trim().toLowerCase()).filter(Boolean))];
  if (attendees.some((email) => !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email))) {
    throw new Error("Enter valid invitee email addresses, separated by commas or semicolons.");
  }
  return attendees;
}

function microsoftRedirectUri() {
  return new URL("./", location.href).href;
}

function loadMsalBrowser() {
  if (window.msal?.PublicClientApplication) return Promise.resolve(window.msal);
  if (!msalScriptPromise) {
    msalScriptPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = MSAL_SCRIPT_URL;
      script.async = true;
      script.onload = () => {
        if (window.msal?.PublicClientApplication) resolve(window.msal);
        else {
          msalScriptPromise = null;
          reject(new Error("Microsoft sign-in did not load correctly. Try again while online."));
        }
      };
      script.onerror = () => {
        msalScriptPromise = null;
        reject(new Error("Could not load Microsoft sign-in. Connect to the internet and try again."));
      };
      document.head.append(script);
    });
  }
  return msalScriptPromise;
}

async function getMicrosoftClient() {
  const clientId = MICROSOFT_CLIENT_ID;
  if (!isClientId(clientId)) throw new Error("Outlook invitations are not enabled yet. The app owner must configure its Microsoft app ID.");
  if (app.microsoftClient && app.microsoftClientId === clientId) return app.microsoftClient;
  if (!window.isSecureContext) throw new Error("Microsoft sign-in needs the secure HTTPS app address.");
  const msal = await loadMsalBrowser();
  const client = new msal.PublicClientApplication({
    auth: {
      clientId,
      authority: "https://login.microsoftonline.com/common",
      redirectUri: microsoftRedirectUri(),
    },
    cache: { cacheLocation: "sessionStorage" },
  });
  app.microsoftClient = client;
  app.microsoftClientId = clientId;
  app.microsoftRedirectPromise = client.handleRedirectPromise();
  const response = await app.microsoftRedirectPromise;
  const account = response?.account || client.getActiveAccount() || client.getAllAccounts()[0];
  if (account) {
    client.setActiveAccount(account);
    sessionStorage.setItem(OUTLOOK_ACCOUNT_KEY, account.username || "Microsoft account");
  }
  return client;
}

async function connectMicrosoft() {
  const client = await getMicrosoftClient();
  await client.loginRedirect({ scopes: OUTLOOK_SCOPES, prompt: "select_account" });
}

async function disconnectMicrosoft() {
  const client = await getMicrosoftClient();
  const account = client.getActiveAccount() || client.getAllAccounts()[0];
  sessionStorage.removeItem(OUTLOOK_ACCOUNT_KEY);
  if (!account) {
    renderMicrosoftStatus();
    return;
  }
  await client.logoutRedirect({ account, postLogoutRedirectUri: microsoftRedirectUri() });
}

async function microsoftAccessToken() {
  const client = await getMicrosoftClient();
  const account = client.getActiveAccount() || client.getAllAccounts()[0];
  if (!account) throw new Error("Connect Outlook in Settings before sending an invitation.");
  try {
    const result = await client.acquireTokenSilent({ scopes: OUTLOOK_SCOPES, account });
    return result.accessToken;
  } catch {
    throw new Error("Microsoft needs you to sign in again. Reconnect Outlook in Settings, then retry.");
  }
}

async function microsoftGraphRequest(path, method, body) {
  const accessToken = await microsoftAccessToken();
  let response;
  try {
    response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
      method,
      headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
      ...(body ? { body: JSON.stringify(body) } : {}),
    });
  } catch {
    throw new Error("Outlook is unavailable. Check your internet connection and try again.");
  }
  if (!response.ok) {
    let detail = "";
    try { detail = (await response.json()).error?.message || ""; } catch {}
    throw new Error(detail || `Outlook could not complete the request (HTTP ${response.status}).`);
  }
  if (response.status === 204) return null;
  return response.json();
}

function outlookDateTime(value, allDay = false) {
  return allDay ? `${value.slice(0, 10)}T00:00:00` : `${inputDateTime(value)}:00`;
}

function outlookEventPayload(event) {
  if (event.recurrence && event.recurrence !== "none" && event.attendees?.length) {
    throw new Error("Outlook invitations are currently supported for one-time events only.");
  }
  const attendees = normalizeAttendees(event.attendees || []);
  const endDate = event.allDay ? new Date(`${event.end}T12:00:00`) : null;
  if (endDate) endDate.setDate(endDate.getDate() + 1);
  return {
    subject: event.title,
    body: { contentType: "text", content: event.description || "" },
    start: { dateTime: outlookDateTime(event.start, event.allDay), timeZone: "W. Europe Standard Time" },
    end: {
      dateTime: outlookDateTime(endDate ? localDateKey(endDate) : event.end, event.allDay),
      timeZone: "W. Europe Standard Time",
    },
    isAllDay: Boolean(event.allDay),
    attendees: attendees.map((address) => ({ emailAddress: { address }, type: "required" })),
  };
}

async function saveOutlookEvent(event) {
  const method = event.outlookEventId ? "PATCH" : "POST";
  const path = event.outlookEventId
    ? `/me/events/${encodeURIComponent(event.outlookEventId)}`
    : "/me/events";
  const payload = outlookEventPayload(event);
  if (!event.outlookEventId) payload.transactionId = event.id;
  return microsoftGraphRequest(path, method, payload);
}

function renderMicrosoftStatus() {
  const status = $("#microsoft-status");
  if (!status) return;
  const account = sessionStorage.getItem(OUTLOOK_ACCOUNT_KEY);
  status.textContent = account ? `Connected as ${account}` : "Not connected";
  $("#microsoft-disconnect").hidden = !account;
}

async function handleMicrosoftRedirect() {
  const params = new URLSearchParams(location.search);
  if (!params.has("code") && !params.has("error")) return;
  try {
    await getMicrosoftClient();
    const account = app.microsoftClient.getActiveAccount() || app.microsoftClient.getAllAccounts()[0];
    if (account) showToast("Outlook is connected. You can now invite people to events.", "success");
    else if (params.has("error")) showToast(params.get("error_description") || "Microsoft sign-in was not completed.", "error");
  } catch (error) {
    showToast(error.message, "error");
  } finally {
    history.replaceState({}, document.title, location.pathname);
    renderMicrosoftStatus();
  }
}

async function api(url, options = {}) {
  const method = options.method || "GET";
  const data = options.body ? JSON.parse(options.body) : {};
  const pathname = new URL(url, location.href).pathname.split("/").filter(Boolean);
  const routeIndex = pathname.indexOf("api");
  if (routeIndex < 0) throw new Error("Unknown local action.");
  const route = pathname.slice(routeIndex + 1);
  const state = app.state;

  if (method === "GET" && route[0] === "state") return state;
  if (method === "POST" && route[0] === "assistant" && route[1] === "parse") {
    return { event: parseNaturalInput(String(data.text || "")) };
  }
  if (method === "POST" && route[0] === "assistant" && route[1] === "organize") {
    return organizeLocally();
  }
  if (method === "POST" && route[0] === "import") {
    const imported = validateImport(data);
    app.state = { ...defaultState(), ...imported, settings: mergeSettings(imported.settings), google: { connected: false } };
    await saveLocalState();
    return app.state;
  }
  if (method === "POST" && route[0] === "settings") {
    const allowed = ["theme","timeFormat","timezone","workStart","workEnd","weekStartsMonday","reminders","accentColor","logoStyle","christmasTheme"];
    const settings = { ...state.settings };
    for (const key of allowed) if (key in data) settings[key] = data[key];
    if (!["light","dark"].includes(settings.theme)) throw new Error("Theme must be light or dark.");
    if (!["12","24"].includes(settings.timeFormat)) throw new Error("Time format must be 12 or 24.");
    if (!validAccent(settings.accentColor)) throw new Error("Choose one of the available theme colors.");
    if (!logoDesigns.includes(settings.logoStyle)) throw new Error("Choose a logo design.");
    if (typeof settings.christmasTheme !== "boolean") throw new Error("Christmas mood must be enabled or disabled.");
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(settings.workStart) || !/^([01]\d|2[0-3]):[0-5]\d$/.test(settings.workEnd)) {
      throw new Error("Working hours must use valid 24-hour times.");
    }
    state.settings = settings;
    await saveLocalState();
    return settings;
  }
  if (method === "POST" && route[0] === "events") {
    const event = normalizeLocalEvent(data);
    const conflicts = localEventConflicts(event);
    event.id = createId();
    event.createdAt = new Date().toISOString();
    state.events.push(event);
    await saveLocalState();
    return { event, conflicts };
  }
  if (method === "POST" && route[0] === "tasks") {
    const task = normalizeLocalTask(data);
    task.id = createId();
    task.createdAt = new Date().toISOString();
    state.tasks.push(task);
    await saveLocalState();
    return task;
  }
  if (method === "PUT" && route.length === 2 && ["events","tasks"].includes(route[0])) {
    const collection = state[route[0]];
    const index = collection.findIndex((item) => item.id === decodeURIComponent(route[1]));
    if (index < 0) throw new Error("Item not found.");
    const original = collection[index];
    const updated = route[0] === "events" ? normalizeLocalEvent(data, original) : normalizeLocalTask(data, original);
    const conflicts = route[0] === "events" ? localEventConflicts(updated, original.id) : [];
    Object.assign(original, updated);
    await saveLocalState();
    return { item: original, conflicts };
  }
  if (method === "DELETE" && route.length === 2 && ["events","tasks"].includes(route[0])) {
    const collection = state[route[0]];
    const index = collection.findIndex((item) => item.id === decodeURIComponent(route[1]));
    if (index < 0) throw new Error("Item not found.");
    const item = collection[index];
    if (route[0] === "events" && item.outlookEventId) {
      await microsoftGraphRequest(`/me/events/${encodeURIComponent(item.outlookEventId)}`, "DELETE");
    }
    collection.splice(index, 1);
    await saveLocalState();
    return { ok: true };
  }
  throw new Error("This action isn’t available offline.");
}

function defaultState() {
  return {
    events: [],
    tasks: [],
    settings: {
      theme: "light", timeFormat: "24", timezone: "Europe/Berlin",
      workStart: "09:00", workEnd: "17:00", weekStartsMonday: true, reminders: true,
      accentColor: "", logoStyle: "classic", christmasTheme: true,
    },
    google: { connected: false },
  };
}

function mergeSettings(saved = {}) {
  const settings = { ...defaultState().settings, ...saved };
  delete settings.logo;
  delete settings.snowfall;
  return settings;
}

function openLocalDatabase() {
  if (!("indexedDB" in window)) return Promise.reject(new Error("This browser does not support local app storage."));
  return new Promise((resolve, reject) => {
    const request = indexedDB.open("organization-local", 1);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains("workspace")) request.result.createObjectStore("workspace", { keyPath: "id" });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("Could not open local app storage."));
    request.onblocked = () => reject(new Error("Local storage is busy in another Organization tab. Close other tabs and try again."));
  });
}

function readWorkspace(database) {
  return new Promise((resolve, reject) => {
    const request = database.transaction("workspace", "readonly").objectStore("workspace").get("current");
    request.onsuccess = () => resolve(request.result?.state || null);
    request.onerror = () => reject(request.error || new Error("Could not read local app data."));
  });
}

async function loadLocalState() {
  try {
    app.database = await openLocalDatabase();
    const saved = await readWorkspace(app.database);
    if (saved) return { ...defaultState(), ...saved, settings: mergeSettings(saved.settings), google: { connected: false } };
  } catch (error) {
    console.warn("IndexedDB unavailable; using local browser storage instead.", error);
    app.storageFallback = true;
    try {
      const saved = JSON.parse(localStorage.getItem("organization-workspace") || "null");
      if (saved) return { ...defaultState(), ...saved, settings: mergeSettings(saved.settings), google: { connected: false } };
    } catch (fallbackError) {
      throw new Error(`Could not access local app storage: ${fallbackError.message}`);
    }
  }

  let state = defaultState();
  try {
    const response = await fetch(new URL("./api/state", location.href), { cache: "no-store" });
    if (response.ok && (response.headers.get("content-type") || "").includes("application/json")) {
      const legacy = await response.json();
      state = { ...state, ...legacy, settings: mergeSettings(legacy.settings), google: { connected: false } };
    }
  } catch {
    // On static hosting the API is absent; the offline workspace starts with an empty local calendar.
  }
  await saveLocalState(state);
  return state;
}

async function saveLocalState(state = app.state) {
  if (app.storageFallback) {
    localStorage.setItem("organization-workspace", JSON.stringify(state));
    return;
  }
  if (!app.database) throw new Error("Local app storage is not ready.");
  await new Promise((resolve, reject) => {
    const transaction = app.database.transaction("workspace", "readwrite");
    transaction.objectStore("workspace").put({ id: "current", state });
    transaction.oncomplete = resolve;
    transaction.onerror = () => reject(transaction.error || new Error("Could not save your changes on this device."));
    transaction.onabort = () => reject(transaction.error || new Error("Saving your changes was cancelled."));
  });
}

function createId() {
  return crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2)}`;
}

function normalizeLocalEvent(payload, existing = {}) {
  const event = { ...existing, ...payload };
  if (typeof event.title !== "string" || !event.title.trim()) throw new Error("Event name is required.");
  if (!event.start || !event.end) throw new Error("Event start and end are required.");
  event.title = event.title.trim().slice(0, 160);
  event.allDay = Boolean(event.allDay);
  if (event.allDay) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(event.start) || !/^\d{4}-\d{2}-\d{2}$/.test(event.end)) throw new Error("Choose valid all-day dates.");
    if (event.end < event.start) throw new Error("The end date must not be before the start date.");
  } else {
    if (!Number.isFinite(Date.parse(event.start)) || !Number.isFinite(Date.parse(event.end))) throw new Error("Enter valid event dates.");
    if (Date.parse(event.end) <= Date.parse(event.start)) throw new Error("The end must be after the start.");
    event.start = new Date(event.start).toISOString();
    event.end = new Date(event.end).toISOString();
  }
  event.category = String(event.category || "Personal").slice(0, 40);
  event.color = String(event.color || categoryColors[event.category] || "#7195d8");
  event.description = String(event.description || "").slice(0, 2000);
  event.recurrence = ["none","daily","weekly","monthly"].includes(event.recurrence) ? event.recurrence : "none";
  event.attendees = normalizeAttendees(event.attendees || []);
  if (event.reminder && !Number.isFinite(Date.parse(event.reminder))) throw new Error("Enter a valid reminder time.");
  event.reminder = event.reminder ? new Date(event.reminder).toISOString() : null;
  return event;
}

function normalizeLocalTask(payload, existing = {}) {
  const task = { ...existing, ...payload };
  if (typeof task.title !== "string" || !task.title.trim()) throw new Error("Task title is required.");
  task.title = task.title.trim().slice(0, 160);
  task.category = String(task.category || "Personal").slice(0, 40);
  task.priority = ["low","medium","high"].includes(task.priority) ? task.priority : "medium";
  task.completed = Boolean(task.completed);
  task.duration = Math.max(5, Math.min(720, Number.parseInt(task.duration, 10) || 60));
  for (const field of ["due","reminder","scheduledStart","scheduledEnd"]) {
    if (task[field] && !Number.isFinite(Date.parse(task[field]))) throw new Error(`Enter a valid ${field} time.`);
    task[field] = task[field] ? new Date(task[field]).toISOString() : null;
  }
  return task;
}

function intervalForEvent(event, targetDay) {
  const sourceDay = event.allDay ? event.start : localDateKey(parseDate(event.start));
  const offset = Math.round((Date.parse(`${targetDay}T00:00:00Z`) - Date.parse(`${sourceDay}T00:00:00Z`)) / 86400000);
  const recurrence = event.recurrence || "none";
  if (offset < 0 || (recurrence === "none" && offset !== 0) ||
      (recurrence === "weekly" && offset % 7 !== 0) ||
      (recurrence === "monthly" && Number(targetDay.slice(8,10)) !== Number(sourceDay.slice(8,10)))) return null;
  if (event.allDay) {
    const daySpan = Math.round((Date.parse(`${event.end}T00:00:00Z`) - Date.parse(`${event.start}T00:00:00Z`)) / 86400000) + 1;
    const starts = dateAtTime(targetDay, "00:00");
    return [starts, new Date(starts.getTime() + daySpan * 86400000)];
  }
  if (recurrence === "none") return [parseDate(event.start), parseDate(event.end)];
  const startTime = timeInTimezone(event.start);
  const start = dateAtTime(targetDay, startTime);
  return [start, new Date(start.getTime() + Date.parse(event.end) - Date.parse(event.start))];
}

function timeInTimezone(value) {
  const parts = new Intl.DateTimeFormat("en-GB", { timeZone: timezone(), hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(parseDate(value));
  const values = Object.fromEntries(parts.map((part) => [part.type, part.value]));
  return `${values.hour}:${values.minute}`;
}

function dateAtTime(day, hourMinute) {
  return new Date(toApiDateTime(`${day}T${hourMinute}`));
}

function localEventConflicts(candidate, ignoreId = null) {
  const start = candidate.allDay ? dateAtTime(candidate.start, "00:00") : parseDate(candidate.start);
  const end = candidate.allDay ? dateAtTime(addDays(candidate.end, 1), "00:00") : parseDate(candidate.end);
  const conflicts = [];
  for (const event of app.state.events) {
    if (event.id === ignoreId || event.status === "cancelled") continue;
    const otherStart = event.allDay ? dateAtTime(event.start, "00:00") : parseDate(event.start);
    const otherEnd = event.allDay ? dateAtTime(addDays(event.end, 1), "00:00") : parseDate(event.end);
    if (start < otherEnd && end > otherStart) conflicts.push(event.title || "Untitled event");
  }
  return conflicts;
}

function addDays(day, offset) {
  const result = new Date(`${day}T12:00:00Z`);
  result.setUTCDate(result.getUTCDate() + offset);
  return result.toISOString().slice(0, 10);
}

function validateImport(data) {
  if (!data || !Array.isArray(data.events) || !Array.isArray(data.tasks)) throw new Error("Import file must contain events and tasks arrays.");
  const state = defaultState();
  state.events = data.events.map((event) => ({ ...normalizeLocalEvent(event), id: event.id || createId() }));
  state.tasks = data.tasks.map((task) => ({ ...normalizeLocalTask(task), id: task.id || createId() }));
  if (data.settings && typeof data.settings === "object") state.settings = mergeSettings(data.settings);
  if (!["light","dark"].includes(state.settings.theme) || !["12","24"].includes(state.settings.timeFormat)) throw new Error("Backup contains unsupported appearance settings.");
  if (!validAccent(state.settings.accentColor) || !logoDesigns.includes(state.settings.logoStyle)) throw new Error("Backup contains unsupported branding settings.");
  if (typeof state.settings.christmasTheme !== "boolean") throw new Error("Backup contains unsupported seasonal settings.");
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(state.settings.workStart) || !/^([01]\d|2[0-3]):[0-5]\d$/.test(state.settings.workEnd)) throw new Error("Backup contains invalid working hours.");
  return state;
}

function parseNaturalInput(text) {
  if (!text.trim()) throw new Error("Tell me what you would like to remember.");
  const lower = text.toLowerCase();
  const today = localDateKey(new Date());
  let day = today;
  if (lower.includes("day after tomorrow")) day = addDays(today, 2);
  else if (lower.includes("tomorrow")) day = addDays(today, 1);
  const weekdays = { sunday: 0, monday: 1, tuesday: 2, wednesday: 3, thursday: 4, friday: 5, saturday: 6 };
  const todayWeekday = new Date(`${today}T12:00:00Z`).getUTCDay();
  for (const [name, weekday] of Object.entries(weekdays)) {
    if (!lower.includes(name)) continue;
    day = addDays(today, (weekday - todayWeekday + 7) % 7 || 7);
    break;
  }
  let hour = 9, minute = 0;
  let match = lower.match(/\b(?:at\s*)?(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b/);
  if (match) {
    hour = Number(match[1]) % 12 + (match[3] === "pm" ? 12 : 0);
    minute = Number(match[2] || 0);
  } else {
    match = lower.match(/\b(?:at\s*)?(\d{1,2}):(\d{2})\b/);
    if (match) { hour = Number(match[1]); minute = Number(match[2]); }
  }
  if (hour > 23 || minute > 59) throw new Error("Try a time such as 5 PM or 17:00.");
  let title = text.replace(/\b(remind me|reminder|to|on|at|tomorrow|today|day after tomorrow|sunday|monday|tuesday|wednesday|thursday|friday|saturday)\b/ig, " ");
  title = title.replace(/\b\d{1,2}(?::\d{2})?\s*(?:am|pm)?\b/ig, " ").replace(/\s+/g, " ").trim().replace(/^[ .,]+|[ .,]+$/g, "");
  const start = dateAtTime(day, `${String(hour).padStart(2,"0")}:${String(minute).padStart(2,"0")}`);
  return {
    title: (title || "Reminder").slice(0, 160),
    start: start.toISOString(),
    end: new Date(start.getTime() + 30 * 60000).toISOString(),
    reminder: new Date(start.getTime() - 10 * 60000).toISOString(),
    category: "Reminder", color: "#73b89b",
  };
}

function organizeLocally() {
  const [startHour, startMinute] = app.state.settings.workStart.split(":").map(Number);
  const [endHour, endMinute] = app.state.settings.workEnd.split(":").map(Number);
  const today = localDateKey(new Date());
  const pending = app.state.tasks.filter((task) => !task.completed).sort((a,b) =>
    (a.due || "9999").localeCompare(b.due || "9999") ||
    ({ high: 0, medium: 1, low: 2 }[a.priority] - { high: 0, medium: 1, low: 2 }[b.priority]));
  const busy = [];
  for (let offset = 0; offset < 15; offset += 1) {
    const day = addDays(today, offset);
    for (const event of app.state.events) {
      const interval = intervalForEvent(event, day);
      if (interval) busy.push(interval);
    }
  }
  for (const task of pending) {
    if (task.scheduledStart && task.scheduledEnd) busy.push([parseDate(task.scheduledStart), parseDate(task.scheduledEnd)]);
  }
  const suggestions = [];
  for (const task of pending) {
    if (task.scheduledStart) continue;
    const deadline = task.due ? localDateKey(parseDate(task.due)) : addDays(today, 7);
    for (let offset = 0; offset < 15; offset += 1) {
      const day = addDays(today, offset);
      if (day > deadline) break;
      let cursor = dateAtTime(day, app.state.settings.workStart);
      const endDay = dateAtTime(day, app.state.settings.workEnd);
      if (offset === 0) cursor = new Date(Math.max(cursor.getTime(), Date.now() + 5 * 60000));
      const duration = task.duration * 60000;
      const dayBusy = busy.filter(([start, end]) => localDateKey(start) === day || localDateKey(end) === day).sort((a,b) => a[0] - b[0]);
      let found = null;
      for (const [blockStart, blockEnd] of dayBusy) {
        if (cursor.getTime() + duration <= blockStart.getTime()) { found = [cursor, new Date(cursor.getTime() + duration)]; break; }
        if (cursor < blockEnd) cursor = blockEnd;
      }
      if (!found && cursor.getTime() + duration <= endDay.getTime()) found = [cursor, new Date(cursor.getTime() + duration)];
      if (found) {
        suggestions.push({ taskId: task.id, title: task.title, start: found[0].toISOString(), end: found[1].toISOString(), priority: task.priority });
        busy.push(found);
        break;
      }
    }
  }
  return { suggestions, freeTime: freeMinutesToday(), notes: ["Tasks are prioritized by deadline, then priority, and fitted inside your working hours."] };
}
function showToast(message, kind = "") {
  const toast = document.createElement("div");
  toast.className = `toast ${kind}`;
  toast.textContent = message;
  $("#toast-region").append(toast);
  window.setTimeout(() => toast.remove(), 3900);
}
async function refreshState() {
  app.state = await api("/api/state");
  applyAppearance();
  renderAll();
}

function isChristmasThemeActive(settings = app.state.settings, enabled = app.pendingChristmasTheme ?? settings.christmasTheme) {
  const dateParts = Object.fromEntries(new Intl.DateTimeFormat("en", {
    timeZone: settings.timezone || "Europe/Berlin", month: "numeric", day: "numeric",
  }).formatToParts(new Date()).map((part) => [part.type, part.value]));
  return Number(dateParts.month) === 12 && Number(dateParts.day) <= 26 && enabled !== false;
}

function logoShape(design, accent = "var(--accent)") {
  if (design === "grid") {
    return '<rect x="4" y="6" width="24" height="22" rx="6"/><path d="M10 3v6M22 3v6M4 13h24"/><rect x="9" y="17" width="4" height="4" rx="1"/><rect x="16" y="17" width="4" height="4" rx="1"/><rect x="9" y="23" width="4" height="3" rx="1"/><rect x="16" y="23" width="4" height="3" rx="1"/>';
  }
  if (design === "agenda") {
    return `<rect x="4" y="6" width="24" height="22" rx="6"/><path d="M10 3v6M22 3v6M4 13h24M9 18h6M9 23h5"/><circle cx="22" cy="22" r="6" fill="${accent}"/><path d="M22 18v4l2 1"/>`;
  }
  if (design === "checklist") {
    return '<rect x="4" y="6" width="24" height="22" rx="6"/><path d="M10 3v6M22 3v6M4 13h24M9 18l1.5 1.5 2-3M16 18h8M9 23l1.5 1.5 2-3M16 23h8"/>';
  }
  return '<rect x="4" y="6" width="24" height="22" rx="7"/><path d="M10 3v6M22 3v6M4 13h24M11 19h3M18 19h3M11 23h3"/>';
}

function renderBrandLogo(design) {
  const shape = logoShape(design === "3d" ? "classic" : design);
  $$(".brand-mark").forEach((mark) => {
    mark.innerHTML = `<svg viewBox="0 0 32 32" aria-hidden="true">${shape}</svg>`;
  });
}

function initializeSnowfall() {
  const snowfall = $("#snowfall");
  if (snowfall.childElementCount) return;
  const flakes = Array.from({ length: 24 }, (_, index) => {
    const flake = document.createElement("span");
    flake.textContent = "❄︎";
    flake.style.setProperty("--flake-left", `${(index * 37) % 100}%`);
    flake.style.setProperty("--flake-delay", `${-((index * 11) % 20)}s`);
    flake.style.setProperty("--flake-duration", `${10 + ((index * 7) % 11)}s`);
    flake.style.setProperty("--flake-size", `${10 + ((index * 13) % 14)}px`);
    flake.style.setProperty("--flake-index", index);
    flake.style.opacity = String(0.45 + (index % 5) * 0.1);
    return flake;
  });
  snowfall.append(...flakes);
}

function applyAppearance() {
  const settings = app.state.settings;
  const christmasTheme = isChristmasThemeActive(settings);
  const preferredAccent = app.pendingAccent ?? settings.accentColor;
  const defaultAccent = christmasTheme ? "red" : "blue";
  const accent = accentPalette[accentName(preferredAccent, defaultAccent)];
  const logoStyle = app.pendingLogoStyle ?? settings.logoStyle;
  initializeSnowfall();
  document.body.classList.toggle("dark", settings.theme === "dark");
  document.body.classList.toggle("christmas-theme", christmasTheme);
  document.body.classList.toggle("logo-3d", logoStyle === "3d");
  renderBrandLogo(logoStyle);
  document.documentElement.style.setProperty("--accent", accent);
  document.querySelector('meta[name="theme-color"]').content = accent;
  updateHomeScreenIcon(accent, logoStyle);
}

function updateHomeScreenIcon(accent, logoStyle) {
  const link = $('link[rel="apple-touch-icon"]');
  if (!link) return;
  const renderId = ++app.homeIconRenderId;
  const gradient = logoStyle === "3d"
    ? `<stop offset="0" stop-color="#fff" stop-opacity=".85"/><stop offset=".22" stop-color="${accent}" stop-opacity="1"/><stop offset=".72" stop-color="${accent}"/><stop offset="1" stop-color="#20202a"/>`
    : `<stop offset="0" stop-color="${accent}" stop-opacity=".72"/><stop offset="1" stop-color="${accent}"/>`;
  const bevel = logoStyle === "3d" ? '<rect x="5" y="5" width="118" height="118" rx="30" fill="none" stroke="#fff" stroke-opacity=".42" stroke-width="3"/>' : "";
  const shape = logoShape(logoStyle === "3d" ? "classic" : logoStyle, accent);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="512" height="512" viewBox="0 0 128 128"><defs><linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">${gradient}</linearGradient></defs><rect width="128" height="128" rx="31" fill="url(#bg)"/>${bevel}<g transform="scale(4)" fill="none" stroke="#fff" stroke-linecap="round" stroke-linejoin="round" stroke-width="${logoStyle === "3d" ? 2 : 1.8}">${shape}</g></svg>`;
  const image = new Image();
  image.onload = () => {
    if (renderId !== app.homeIconRenderId) return;
    const canvas = document.createElement("canvas");
    canvas.width = 180;
    canvas.height = 180;
    const context = canvas.getContext("2d");
    if (!context) {
      console.error("Could not prepare the personalized iPhone Home Screen icon.");
      return;
    }
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    link.href = canvas.toDataURL("image/png");
  };
  image.onerror = () => {
    if (renderId === app.homeIconRenderId) console.error("Could not render the personalized iPhone Home Screen icon.");
  };
  image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

function navigate(view) {
  app.activeView = view;
  $$(".view-panel").forEach((panel) => panel.classList.toggle("active", panel.id === `view-${view}`));
  $$(".nav-link[data-view]").forEach((link) => link.classList.toggle("active", link.dataset.view === view));
  const titles = { dashboard: "Your overview", calendar: "Calendar", tasks: "Your tasks", assistant: "Your assistant", settings: "Settings" };
  $("#crumb-section").textContent = titles[view] || "Your overview";
  $("#crumb-date").textContent = dateLabel(new Date(), { weekday: "short", month: "short", day: "numeric" });
  $("#mobile-scrim").classList.remove("open");
  $(".sidebar").classList.remove("open");
  if (view === "calendar") renderCalendar();
  if (view === "settings") checkGoogleStatus();
}

function renderClock() {
  const now = new Date();
  $("#clock").textContent = new Intl.DateTimeFormat(undefined, {
    timeZone: timezone(), hour: "numeric", minute: "2-digit",
    hour12: app.state?.settings?.timeFormat === "12",
  }).format(now);
  $("#crumb-date").textContent = dateLabel(now, { weekday: "short", month: "short", day: "numeric" });
  const hour = Number(new Intl.DateTimeFormat("en", { timeZone: timezone(), hour: "numeric", hourCycle: "h23" }).format(now));
  $("#greeting").textContent = hour < 12 ? "Make today yours." : hour < 17 ? "You’re right on time." : "A good day, well spent.";
  $("#welcome-date").textContent = dateLabel(now, { weekday: "long", month: "long", day: "numeric" }).toUpperCase();
}

function occurrencesForRange(startDate, endDate) {
  const output = [];
  for (const event of app.state.events) {
    const start = parseDate(event.start);
    if (!start) continue;
    const recurrence = event.recurrence || "none";
    if (recurrence === "none") {
      if (localDateKey(start) >= localDateKey(startDate) && localDateKey(start) <= localDateKey(endDate)) output.push(event);
      continue;
    }
    let cursor = new Date(start);
    if (recurrence === "daily" || recurrence === "weekly") {
      const startOrdinal = Date.parse(`${localDateKey(start)}T00:00:00Z`);
      const rangeOrdinal = Date.parse(`${localDateKey(startDate)}T00:00:00Z`);
      const daysUntilRange = Math.max(0, Math.floor((rangeOrdinal - startOrdinal) / 86400000));
      const interval = recurrence === "daily" ? 1 : 7;
      cursor.setDate(cursor.getDate() + Math.ceil(daysUntilRange / interval) * interval);
    }
    for (let count = 0; count < 500 && localDateKey(cursor) <= localDateKey(endDate); count += 1) {
      if (localDateKey(cursor) >= localDateKey(startDate)) {
        const offset = cursor.getTime() - start.getTime();
        const occurrence = {
          ...event,
          occurrenceId: `${event.id}:${localDateKey(cursor)}`,
          start: event.allDay ? localDateKey(cursor) : new Date(start.getTime() + offset).toISOString(),
        };
        if (!event.allDay) {
          const duration = parseDate(event.end).getTime() - start.getTime();
          occurrence.end = new Date(start.getTime() + offset + duration).toISOString();
        } else {
          const span = Math.max(0, Math.round((parseDate(event.end) - parseDate(event.start)) / 86400000));
          const end = new Date(cursor);
          end.setDate(end.getDate() + span);
          occurrence.end = localDateKey(end);
        }
        output.push(occurrence);
      }
      if (recurrence === "daily") cursor.setDate(cursor.getDate() + 1);
      else if (recurrence === "weekly") cursor.setDate(cursor.getDate() + 7);
      else cursor.setMonth(cursor.getMonth() + 1);
    }
  }
  return output;
}

function renderDashboard() {
  const todayKey = localDateKey(new Date());
  $("#today-title").textContent = dateLabel(new Date(), { weekday: "long", month: "long", day: "numeric" });
  const todaysEvents = occurrencesForRange(new Date(), new Date()).sort((a, b) => {
    if (a.allDay) return -1;
    if (b.allDay) return 1;
    return parseDate(a.start) - parseDate(b.start);
  });
  const todaysTasks = app.state.tasks.filter((task) => !task.completed);
  $("#schedule-summary").textContent = todaysEvents.length
    ? `${todaysEvents.length} ${todaysEvents.length === 1 ? "plan" : "plans"} on your calendar`
    : "A clear day is a good place to begin.";
  $("#schedule-subtitle").textContent = todaysEvents.length
    ? "Take it one thing at a time."
    : "Your plans will find their place here.";
  $("#today-agenda").innerHTML = todaysEvents.length ? todaysEvents.map((event) => {
    const start = parseDate(event.start);
    const end = parseDate(event.end);
    const duration = event.allDay ? "All day" : durationLabel(Math.max(0, Math.round((end - start) / 60000)));
    return `<div class="agenda-row" style="--item-color:${escaped(colorFor(event))}" data-item-id="${escaped(event.id)}"><span class="agenda-time">${event.allDay ? "All day" : escaped(formatTime(event.start))}</span><i class="agenda-marker"></i><div class="agenda-info"><strong>${escaped(event.title)}</strong><span>${escaped(event.category || "Personal")}</span></div><span class="agenda-duration">${duration}</span></div>`;
  }).join("") : `<div class="empty-state">Nothing planned just yet. Enjoy the breathing room, or add something to your day.</div>`;
  $("#dashboard-tasks").innerHTML = todaysTasks.length ? todaysTasks.slice(0, 4).map(taskRow).join("") : `<div class="empty-state">You’re all caught up. A lovely feeling.</div>`;
  $("#task-count").textContent = todaysTasks.length;
  const completed = app.state.tasks.filter((task) => task.completed).length;
  const total = app.state.tasks.length;
  const percentage = total ? Math.round((completed / total) * 100) : 0;
  $("#progress-ring").style.setProperty("--progress", `${percentage}%`);
  $("#progress-percent").textContent = `${percentage}%`;
  $("#completed-count").textContent = `${completed} / ${total}`;
  $("#progress-label").textContent = percentage === 100 && total ? "Nicely done" : percentage ? "Good momentum" : "A fresh start";
  $("#progress-detail").textContent = total ? `${Math.max(0, total - completed)} ${total - completed === 1 ? "task" : "tasks"} to go` : "Your day is waiting";
  $("#available-time").textContent = durationLabel(freeMinutesToday());
  const future = occurrencesForRange(new Date(), new Date(Date.now() + 8 * 86400000))
    .filter((event) => localDateKey(parseDate(event.start)) !== todayKey)
    .sort((a, b) => parseDate(a.start) - parseDate(b.start)).slice(0, 3);
  $("#upcoming-events").innerHTML = future.length ? future.map((event) => `<div class="upcoming-item" style="--item-color:${escaped(colorFor(event))}"><span class="upcoming-date">${escaped(dateLabel(parseDate(event.start), { weekday: "short", month: "short", day: "numeric" }))}</span><strong>${escaped(event.title)}</strong><span><i class="upcoming-dot"></i>${event.allDay ? "All day" : escaped(formatTime(event.start))}</span></div>`).join("") : `<div class="empty-state">No events coming up. Your calendar is ready when you are.</div>`;
  if (!todaysEvents.length && todaysTasks.length) {
    $("#nudge-title").textContent = "A little space to focus.";
    $("#nudge-copy").textContent = `You have ${todaysTasks.length} open ${todaysTasks.length === 1 ? "task" : "tasks"} and no events today. Let me find a comfortable time.`;
  } else {
    $("#nudge-title").textContent = todaysEvents.length ? "Your day has a nice shape." : "Your day, gently organized.";
    $("#nudge-copy").textContent = todaysEvents.length ? `${todaysEvents.length} ${todaysEvents.length === 1 ? "plan" : "plans"} today, with ${durationLabel(freeMinutesToday())} free in your working hours.` : "Add a task and I’ll find a comfortable place for it in your week.";
  }
}

function freeMinutesToday() {
  const day = localDateKey(new Date());
  let start = dateAtTime(day, app.state.settings.workStart || "09:00");
  const end = dateAtTime(day, app.state.settings.workEnd || "17:00");
  const current = new Date();
  if (sameDay(current, start)) start = new Date(Math.max(start.getTime(), current.getTime()));
  const busy = [
    ...app.state.events.map((event) => ({ ...event, interval: intervalForEvent(event, day) })).filter((event) => event.interval),
    ...app.state.tasks.filter((task) => !task.completed && task.scheduledStart),
  ].map((item) => item.interval || [parseDate(item.scheduledStart || item.start), parseDate(item.scheduledEnd || item.end)])
    .filter(([a,b]) => a && b && b > start && a < end)
    .map(([a,b]) => [new Date(Math.max(a,start)),new Date(Math.min(b,end))])
    .sort((a,b) => a[0]-b[0]);
  let minutes = 0;
  let cursor = start;
  for (const [a,b] of busy) {
    if (a > cursor) minutes += Math.floor((a-cursor)/60000);
    if (b > cursor) cursor = b;
  }
  if (end > cursor) minutes += Math.floor((end-cursor)/60000);
  return Math.max(0, minutes);
}

function taskRow(task, full = false) {
  const due = task.due ? formatDate(task.due, { month: "short", day: "numeric" }) : task.scheduledStart ? formatDate(task.scheduledStart, { month: "short", day: "numeric" }) : "No due date";
  return `<div class="task-row ${task.completed ? "done" : ""}" data-task-id="${escaped(task.id)}">
    <input class="task-check" type="checkbox" aria-label="Mark ${escaped(task.title)} complete" ${task.completed ? "checked" : ""}>
    <div class="task-copy"><strong>${escaped(task.title)}</strong><span>${escaped(task.category || "Personal")} · ${escaped(durationLabel(task.duration || 60))}${task.scheduledStart ? ` · planned ${escaped(formatTime(task.scheduledStart))}` : ""}</span></div>
    ${full ? `<span class="task-due">${task.due ? `Due ${escaped(due)}` : escaped(due)}</span>` : ""}
    <span class="priority-pill priority-${escaped(task.priority || "medium")}">${task.priority === "high" ? "High" : task.priority === "low" ? "Low" : "Normal"}</span>
    <button class="task-more" aria-label="Edit task">···</button></div>`;
}

function renderTasks() {
  const open = app.state.tasks.filter((task) => !task.completed);
  $("#open-task-count").textContent = open.length;
  const list = app.state.tasks.filter((task) => app.taskFilter === "all" || (app.taskFilter === "completed" ? task.completed : !task.completed))
    .sort((a,b) => Number(a.completed)-Number(b.completed) || (a.due || "9999").localeCompare(b.due || "9999"));
  $("#all-tasks").innerHTML = list.length ? list.map((task) => taskRow(task, true)).join("") : `<div class="empty-state">${app.taskFilter === "completed" ? "No completed tasks yet." : "Nothing on your list. Enjoy the open space."}</div>`;
}

function getCalendarRange() {
  const date = app.calendarDate;
  if (app.calendarMode === "month") {
    const first = new Date(date.getFullYear(), date.getMonth(), 1);
    const start = startOfWeek(first, app.state.settings.weekStartsMonday);
    const end = new Date(start);
    end.setDate(start.getDate() + 41);
    return [start, end];
  }
  if (app.calendarMode === "week") {
    const start = startOfWeek(date, app.state.settings.weekStartsMonday);
    const end = new Date(start);
    end.setDate(start.getDate() + 6);
    return [start, end];
  }
  const start = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  return [start, start];
}

function renderCalendar() {
  if (!app.state) return;
  const [rangeStart, rangeEnd] = getCalendarRange();
  if (app.calendarMode === "month") $("#calendar-title").textContent = dateLabel(app.calendarDate);
  else if (app.calendarMode === "week") $("#calendar-title").textContent = `${dateLabel(rangeStart, { month: "short", day: "numeric" })} – ${dateLabel(rangeEnd, { month: "short", day: "numeric", year: "numeric" })}`;
  else $("#calendar-title").textContent = dateLabel(app.calendarDate, { weekday: "long", month: "long", day: "numeric" });
  $$(".view-switch button").forEach((button) => button.classList.toggle("selected", button.dataset.mode === app.calendarMode));
  const events = occurrencesForRange(rangeStart, rangeEnd);
  const grid = $("#calendar-grid");
  if (app.calendarMode === "month") {
    const monday = app.state.settings.weekStartsMonday;
    const labels = monday ? ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"] : weekDays;
    const first = new Date(app.calendarDate.getFullYear(), app.calendarDate.getMonth(), 1);
    const start = startOfWeek(first, monday);
    let html = labels.map((day) => `<div class="weekday-label">${day}</div>`).join("");
    for (let index = 0; index < 42; index += 1) {
      const current = new Date(start);
      current.setDate(start.getDate() + index);
      const key = localDateKey(current);
      const dayEvents = events.filter((event) => localDateKey(parseDate(event.start)) === key);
      html += `<div class="month-cell ${current.getMonth() !== app.calendarDate.getMonth() ? "outside" : ""} ${sameDay(current,new Date()) ? "today" : ""}" data-date="${key}"><span class="day-number">${current.getDate()}</span>${dayEvents.slice(0,3).map((event) => `<div class="month-event" style="--item-color:${escaped(colorFor(event))}" data-event-id="${escaped(event.id)}" title="${escaped(event.title)}">${escaped(event.allDay ? event.title : `${formatTime(event.start)} ${event.title}`)}</div>`).join("")}${dayEvents.length > 3 ? `<div class="month-event-more">+${dayEvents.length - 3} more</div>` : ""}</div>`;
    }
    grid.className = "calendar-grid";
    grid.innerHTML = html;
    return;
  }
  renderTimeGrid(events, rangeStart, app.calendarMode === "day" ? 1 : 7);
}

function renderTimeGrid(events, start, columns) {
  const monday = app.state.settings.weekStartsMonday;
  let days = Array.from({ length: columns }, (_, index) => {
    const day = new Date(start);
    day.setDate(start.getDate() + index);
    return day;
  });
  let html = `<div class="time-grid" style="--columns:${columns}"><div class="time-head"></div>${days.map((day) => `<div class="time-head">${dateLabel(day,{weekday:"short",month:"short",day:"numeric"})}${sameDay(day,new Date()) ? " · Today" : ""}</div>`).join("")}`;
  for (let hour = 7; hour <= 21; hour += 1) {
    html += `<div class="hour-label">${formatHour(hour)}</div>`;
    for (const day of days) {
      const key = localDateKey(day);
      const onDay = events.filter((event) => localDateKey(parseDate(event.start)) === key);
      const blocks = onDay.map((event) => {
        if (event.allDay) return hour === 7 ? `<button class="time-event" style="top:1px;height:20px;--item-color:${escaped(colorFor(event))}" data-event-id="${escaped(event.id)}">${escaped(event.title)}</button>` : "";
        const date = parseDate(event.start);
        const eventHour = Number(new Intl.DateTimeFormat("en", { timeZone: timezone(), hour: "numeric", hourCycle: "h23" }).format(date));
        if (eventHour !== hour) return "";
        const minute = Number(new Intl.DateTimeFormat("en", { timeZone: timezone(), minute: "2-digit" }).format(date));
        const duration = Math.max(20, Math.round((parseDate(event.end) - date) / 60000));
        return `<button class="time-event" style="top:${Math.round(minute / 60 * 50)}px;height:${Math.max(27, Math.round(duration / 60 * 50))}px;--item-color:${escaped(colorFor(event))}" data-event-id="${escaped(event.id)}">${escaped(formatTime(event.start))} ${escaped(event.title)}</button>`;
      }).join("");
      html += `<div class="time-cell" data-date="${key}" data-hour="${hour}">${blocks}</div>`;
    }
  }
  html += "</div>";
  $("#calendar-grid").className = "calendar-grid";
  $("#calendar-grid").innerHTML = html;
}
function formatHour(hour) {
  if (app.state.settings.timeFormat === "12") return `${hour % 12 || 12}${hour < 12 ? " AM" : " PM"}`;
  return `${String(hour).padStart(2,"0")}:00`;
}

function renderAll() {
  renderClock();
  renderDashboard();
  renderTasks();
  renderCalendar();
  renderSettings();
  renderAssistantSummary();
}

function renderSettings() {
  const settings = app.state.settings;
  $("#setting-theme").value = settings.theme || "light";
  const defaultAccent = isChristmasThemeActive(settings) ? "red" : "blue";
  $("#setting-accent-color").value = accentName(app.pendingAccent ?? settings.accentColor, defaultAccent);
  $("#setting-logo-style").value = app.pendingLogoStyle ?? settings.logoStyle ?? "classic";
  $("#setting-christmas-theme").checked = settings.christmasTheme !== false;
  $("#setting-format").value = settings.timeFormat || "24";
  $("#setting-timezone").value = settings.timezone || "Europe/Berlin";
  $("#setting-work-start").value = settings.workStart || "09:00";
  $("#setting-work-end").value = settings.workEnd || "17:00";
  $("#setting-week-start").checked = Boolean(settings.weekStartsMonday);
  $("#setting-reminders").checked = settings.reminders !== false;
  renderMicrosoftStatus();
}
function renderAssistantSummary() {
  $("#assistant-free-time").textContent = durationLabel(freeMinutesToday());
  $("#assistant-event-count").textContent = occurrencesForRange(new Date(),new Date()).length;
  $("#assistant-task-count").textContent = app.state.tasks.filter((task) => !task.completed).length;
}

function showModal(type, item = null) {
  app.editing = item ? { type, id: item.id } : null;
  const form = $("#item-form");
  form.reset();
  const isTask = type === "task";
  $("#event-fields").hidden = isTask;
  $("#task-fields").hidden = !isTask;
  $$("#event-fields input,#event-fields select,#event-fields textarea").forEach((control) => { control.disabled = isTask; });
  $$("#task-fields input,#task-fields select,#task-fields textarea").forEach((control) => { control.disabled = !isTask; });
  $("#modal-title").textContent = item ? `Edit ${isTask ? "task" : "event"}` : `New ${isTask ? "task" : "event"}`;
  $("#modal-kicker").textContent = item ? "MAKE A CHANGE" : isTask ? "ONE THING AT A TIME" : "MAKE IT YOURS";
  $("#modal-submit").textContent = item ? "Save changes" : `Save ${isTask ? "task" : "event"}`;
  $("#modal-delete").hidden = !item;
  if (isTask) {
    const start = $("#task-fields [name=title]");
    if (item) {
      start.value = item.title || "";
      $("#task-fields [name=due]").value = item.due ? inputDateTime(item.due) : "";
      $("#task-fields [name=duration]").value = String(item.duration || 60);
      $("#task-fields [name=priority]").value = item.priority || "medium";
      $("#task-fields [name=category]").value = item.category || "Personal";
      $("#task-fields [name=reminderOffset]").value = item.reminder && item.due ? String(Math.max(0,Math.round((parseDate(item.due)-parseDate(item.reminder))/60000))) : "10";
    }
  } else {
    const allDay = Boolean(item?.allDay);
    $("#event-all-day").checked = allDay;
    $("#event-fields [name=start]").type = allDay ? "date" : "datetime-local";
    $("#event-fields [name=end]").type = allDay ? "date" : "datetime-local";
    $("#event-end-field").firstChild.textContent = allDay ? "Last day" : "Ends";
    const defaultDate = app.calendarDate || new Date();
    const dateKey = localDateKey(defaultDate);
    const defaultStart = `${dateKey}T09:00`;
    const defaultEnd = `${dateKey}T10:00`;
    $("#event-fields [name=start]").value = item?.allDay ? item.start.slice(0, 10) : item ? inputDateTime(item.start) : defaultStart;
    $("#event-fields [name=end]").value = item?.allDay ? item.end.slice(0, 10) : item ? inputDateTime(item.end) : defaultEnd;
    if (item) {
      $("#event-fields [name=title]").value = item.title || "";
      $("#event-fields [name=category]").value = item.category || "Personal";
      $("#event-fields [name=recurrence]").value = item.recurrence || "none";
      $("#event-fields [name=description]").value = item.description || "";
      $("#event-fields [name=attendees]").value = (item.attendees || []).join(", ");
      $("#event-fields [name=reminderOffset]").value = item.reminder ? String(Math.max(0,Math.round((parseDate(item.start)-parseDate(item.reminder))/60000))) : "0";
    }
    $("#event-invite-status").textContent = item?.outlookEventId
      ? "This event is linked to Outlook. Saving changes updates it there."
      : item?.attendees?.length
        ? "These invitees are saved locally; Outlook has not confirmed an invitation."
        : "Invitations are sent only after connecting Outlook in Settings.";
  }
  $("#modal-backdrop").hidden = false;
  window.setTimeout(() => $(`#${isTask ? "task-fields" : "event-fields"} [name=title]`).focus(), 40);
}
function closeModal() { $("#modal-backdrop").hidden = true; app.editing = null; }
function updateAllDayInputs() {
  const allDay = $("#event-all-day").checked;
  const start = $("#event-fields [name=start]");
  const end = $("#event-fields [name=end]");
  const startDate = start.value.slice(0, 10);
  const endDate = end.value.slice(0, 10);
  start.type = allDay ? "date" : "datetime-local";
  end.type = allDay ? "date" : "datetime-local";
  $("#event-end-field").firstChild.textContent = allDay ? "Last day" : "Ends";
  if (allDay) {
    start.value = startDate;
    end.value = endDate;
  } else {
    start.value = `${startDate}T09:00`;
    end.value = `${endDate}T10:00`;
  }
}
function reminderAt(value, offset) {
  return offset && value ? new Date(new Date(value).getTime() - Number(offset) * 60000).toISOString() : null;
}

async function submitItem(event) {
  event.preventDefault();
  const isTask = !$("#task-fields").hidden;
  const wasEditing = Boolean(app.editing);
  const form = new FormData(event.currentTarget);
  const values = Object.fromEntries(form.entries());
  try {
    let result;
    let eventToSync = null;
    if (isTask) {
      const due = values.due ? toApiDateTime(values.due) : null;
      const reminder = reminderAt(due, values.reminderOffset);
      const payload = {
        title: values.title, due, reminder, duration: Number(values.duration),
        priority: values.priority, category: values.category,
        completed: app.editing && app.editing.type === "task" ? Boolean(app.state.tasks.find((task) => task.id === app.editing.id)?.completed) : false,
        scheduledStart: app.editing && app.editing.type === "task" ? app.state.tasks.find((task) => task.id === app.editing.id)?.scheduledStart : null,
        scheduledEnd: app.editing && app.editing.type === "task" ? app.state.tasks.find((task) => task.id === app.editing.id)?.scheduledEnd : null,
      };
      const url = app.editing ? `/api/tasks/${encodeURIComponent(app.editing.id)}` : "/api/tasks";
      result = await api(url, { method: app.editing ? "PUT" : "POST", body: JSON.stringify(payload) });
    } else {
      const allDay = $("#event-all-day").checked;
      const start = allDay ? values.start : toApiDateTime(values.start);
      const end = allDay ? values.end : toApiDateTime(values.end);
      const reminder = reminderAt(start, values.reminderOffset);
      const attendees = normalizeAttendees(values.attendees || "");
      const payload = {
        title: values.title, start, end, allDay, category: values.category, recurrence: values.recurrence,
        description: values.description, reminder, attendees,
      };
      const url = app.editing ? `/api/events/${encodeURIComponent(app.editing.id)}` : "/api/events";
      result = await api(url, { method: app.editing ? "PUT" : "POST", body: JSON.stringify(payload) });
      eventToSync = result.event || result.item;
      if (result.conflicts?.length) showToast(`Saved. This overlaps ${result.conflicts.join(", ")}.`, "error");
    }
    closeModal();
    await refreshState();
    if (!isTask && (eventToSync.attendees.length || eventToSync.outlookEventId)) {
      let outlookEvent;
      try {
        outlookEvent = await saveOutlookEvent(eventToSync);
      } catch (error) {
        showToast(`Event saved on this device, but Outlook could not confirm sending the invitation: ${error.message} Edit the event to retry.`, "error");
        return;
      }
      if (!eventToSync.outlookEventId && !outlookEvent?.id) {
        showToast("Outlook may have sent the invitation, but Organization could not confirm it. Check your Outlook calendar before retrying.", "error");
        return;
      }
      try {
        const updated = { ...eventToSync, outlookEventId: outlookEvent.id || eventToSync.outlookEventId, outlookStatus: "sent" };
        await api(`/api/events/${encodeURIComponent(eventToSync.id)}`, { method: "PUT", body: JSON.stringify(updated) });
        await refreshState();
        showToast("Event saved and Outlook invitation sent.", "success");
      } catch (error) {
        showToast(`Outlook sent the invitation, but Organization could not save its Outlook link locally: ${error.message} Do not retry; the invite was sent.`, "error");
      }
      return;
    }
    showToast(`${isTask ? "Task" : "Event"} ${wasEditing ? "updated" : "saved"}.`, "success");
  } catch (error) { showToast(error.message, "error"); }
}

async function deleteEditing() {
  if (!app.editing || !window.confirm("Delete this item? This can’t be undone.")) return;
  const { type, id } = app.editing;
  try {
    await api(`/api/${type === "task" ? "tasks" : "events"}/${encodeURIComponent(id)}`, { method: "DELETE" });
    closeModal();
    await refreshState();
    showToast(`${type === "task" ? "Task" : "Event"} deleted.`, "success");
  } catch (error) { showToast(error.message, "error"); }
}

async function toggleTask(task) {
  try {
    await api(`/api/tasks/${encodeURIComponent(task.id)}`, { method: "PUT", body: JSON.stringify({ ...task, completed: !task.completed }) });
    await refreshState();
  } catch (error) { showToast(error.message, "error"); }
}

async function organizeTasks() {
  $("#plan-results").innerHTML = `<div class="empty-plan"><span>✳</span><p>Finding a little room…</p></div>`;
  try {
    const plan = await api("/api/assistant/organize", { method: "POST", body: "{}" });
    if (!plan.suggestions.length) {
      $("#plan-results").innerHTML = `<div class="empty-plan"><span>✓</span><p>No open tasks need a time, or there isn’t a free slot before the deadlines.</p></div>`;
    } else {
      $("#plan-results").innerHTML = `<p class="plan-intro">${plan.suggestions.length} thoughtful ${plan.suggestions.length === 1 ? "suggestion" : "suggestions"} · ${durationLabel(plan.freeTime)} free today</p>` + plan.suggestions.map((suggestion) => {
        const task = app.state.tasks.find((item) => item.id === suggestion.taskId);
        return `<div class="plan-result"><strong>${escaped(suggestion.title)}</strong><span>${escaped(dateLabel(parseDate(suggestion.start),{weekday:"short",month:"short",day:"numeric"}))} · ${escaped(formatTime(suggestion.start))}–${escaped(formatTime(suggestion.end))}</span><button class="text-button apply-plan" data-task-id="${escaped(suggestion.taskId)}" data-start="${escaped(suggestion.start)}" data-end="${escaped(suggestion.end)}">Add to my plan →</button></div>`;
      }).join("");
    }
  } catch (error) { $("#plan-results").innerHTML = `<div class="empty-plan"><p>${escaped(error.message)}</p></div>`; }
}

async function applyPlan(button) {
  const task = app.state.tasks.find((item) => item.id === button.dataset.taskId);
  if (!task) return;
  try {
    await api(`/api/tasks/${encodeURIComponent(task.id)}`, { method: "PUT", body: JSON.stringify({ ...task, scheduledStart: button.dataset.start, scheduledEnd: button.dataset.end }) });
    await refreshState();
    button.textContent = "Added to your plan ✓";
    button.disabled = true;
    showToast("Task added to your plan.", "success");
  } catch (error) { showToast(error.message, "error"); }
}

async function naturalSubmit(event) {
  event.preventDefault();
  const input = $("#natural-input");
  const text = input.value.trim();
  if (!text) return;
  try {
    const parsed = await api("/api/assistant/parse", { method: "POST", body: JSON.stringify({ text }) });
    const created = await api("/api/events", { method: "POST", body: JSON.stringify(parsed.event) });
    input.value = "";
    await refreshState();
    showToast(`Reminder added for ${formatDate(created.event.start,{weekday:"long",month:"short",day:"numeric"})} at ${formatTime(created.event.start)}.`, "success");
  } catch (error) { showToast(error.message, "error"); }
}

function openEvent(event) {
  const button = event.target.closest("[data-event-id]");
  if (button) {
    const item = app.state.events.find((entry) => entry.id === button.dataset.eventId);
    if (item) { showModal("event", item); return true; }
  }
  return false;
}

async function saveSettings() {
  const settings = {
    theme: $("#setting-theme").value,
    timeFormat: $("#setting-format").value,
    timezone: $("#setting-timezone").value,
    workStart: $("#setting-work-start").value,
    workEnd: $("#setting-work-end").value,
    weekStartsMonday: $("#setting-week-start").checked,
    reminders: $("#setting-reminders").checked,
    accentColor: app.pendingAccent ?? app.state.settings.accentColor ?? "",
    logoStyle: app.pendingLogoStyle ?? app.state.settings.logoStyle ?? "classic",
    christmasTheme: $("#setting-christmas-theme").checked,
  };
  if (settings.workStart >= settings.workEnd) return showToast("Working hours must end after they start.", "error");
  try {
    app.state.settings = await api("/api/settings", { method: "POST", body: JSON.stringify(settings) });
    app.pendingAccent = undefined;
    app.pendingLogoStyle = undefined;
    app.pendingChristmasTheme = undefined;
    applyAppearance();
    renderAll();
    $("#settings-saved").textContent = "Saved";
    window.setTimeout(() => { $("#settings-saved").textContent = ""; }, 2200);
    if (settings.reminders && "Notification" in window && Notification.permission === "default") {
      const permission = await Notification.requestPermission();
      if (permission === "granted") showToast("Browser reminders are ready.", "success");
    }
  } catch (error) { showToast(error.message, "error"); }
}

async function startMicrosoftConnect() {
  try {
    await connectMicrosoft();
  } catch (error) { showToast(error.message, "error"); }
}

async function checkGoogleStatus() {
  $("#google-status").textContent = "Not available in offline mode";
  $("#google-setup").textContent = "This edition keeps your calendar and tasks on this device. It does not connect to Google or send your data online.";
}

function exportData() {
  const blob = new Blob([JSON.stringify({ ...app.state, google: { connected: false } }, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `organization-backup-${localDateKey(new Date())}.json`;
  link.click();
  URL.revokeObjectURL(url);
  showToast("Your backup is ready.", "success");
}
async function importData(file) {
  if (!file) return;
  try {
    const content = JSON.parse(await file.text());
    if (!window.confirm("Import this backup? It will replace your current events and tasks.")) return;
    await api("/api/import", { method: "POST", body: JSON.stringify(content) });
    await refreshState();
    showToast("Your backup has been restored.", "success");
  } catch (error) { showToast(`Import failed: ${error.message}`, "error"); }
  finally { $("#import-file").value = ""; }
}

function checkReminders() {
  if (!app.state || app.state.settings.reminders === false) return;
  const nowTime = Date.now();
  const items = [
    ...app.state.events.map((event) => ({ ...event, kind: "event" })),
    ...app.state.tasks.filter((task) => !task.completed).map((task) => ({ ...task, start: task.due, kind: "task" })),
  ];
  for (const item of items) {
    if (!item.reminder) continue;
    const reminderTime = parseDate(item.reminder)?.getTime();
    if (!reminderTime || reminderTime > nowTime || reminderTime < nowTime - 60000) continue;
    const key = `${item.kind}:${item.id}:${item.reminder}`;
    if (app.remindersSeen.has(key)) continue;
    app.remindersSeen.add(key);
    showToast(`Reminder: ${item.title}`, "success");
    if ("Notification" in window && Notification.permission === "granted") {
      new Notification(item.title, { body: item.kind === "task" ? `Task due ${item.start ? formatDate(item.start,{weekday:"short",hour:"numeric",minute:"2-digit"}) : "soon"}` : `Starting ${item.start ? formatTime(item.start) : "soon"}`, icon: new URL("./icon.svg", document.baseURI).href, tag: key });
    }
  }
}

function bindEvents() {
  $$(".nav-link[data-view]").forEach((button) => button.addEventListener("click", () => navigate(button.dataset.view)));
  $$("[data-go]").forEach((button) => button.addEventListener("click", () => navigate(button.dataset.go)));
  $("#theme-toggle").addEventListener("click", async () => {
    const theme = app.state.settings.theme === "dark" ? "light" : "dark";
    try { app.state.settings = await api("/api/settings", { method: "POST", body: JSON.stringify({ theme }) }); applyAppearance(); renderAll(); }
    catch (error) { showToast(error.message, "error"); }
  });
  $("#top-create").addEventListener("click", () => showModal("event"));
  $("#hero-create").addEventListener("click", () => showModal("event"));
  $("#calendar-create").addEventListener("click", () => showModal("event"));
  $("#add-event-inline").addEventListener("click", () => showModal("event"));
  $("#task-create").addEventListener("click", () => showModal("task"));
  $("#add-task-inline").addEventListener("click", () => showModal("task"));
  $("#modal-close").addEventListener("click", closeModal);
  $("#modal-cancel").addEventListener("click", closeModal);
  $("#modal-delete").addEventListener("click", deleteEditing);
  $("#modal-backdrop").addEventListener("click", (event) => { if (event.target === $("#modal-backdrop")) closeModal(); });
  $("#item-form").addEventListener("submit", submitItem);
  $("#event-all-day").addEventListener("change", updateAllDayInputs);
  document.addEventListener("keydown", (event) => { if (event.key === "Escape") closeModal(); });
  $("#calendar-prev").addEventListener("click", () => { if (app.calendarMode === "month") app.calendarDate = new Date(app.calendarDate.getFullYear(), app.calendarDate.getMonth() - 1, 1); else app.calendarDate.setDate(app.calendarDate.getDate() + (app.calendarMode === "week" ? -7 : -1)); renderCalendar(); });
  $("#calendar-next").addEventListener("click", () => { if (app.calendarMode === "month") app.calendarDate = new Date(app.calendarDate.getFullYear(), app.calendarDate.getMonth() + 1, 1); else app.calendarDate.setDate(app.calendarDate.getDate() + (app.calendarMode === "week" ? 7 : 1)); renderCalendar(); });
  $("#calendar-today").addEventListener("click", () => { app.calendarDate = new Date(); renderCalendar(); });
  $$(".view-switch button").forEach((button) => button.addEventListener("click", () => { app.calendarMode = button.dataset.mode; renderCalendar(); }));
  $("#calendar-grid").addEventListener("click", (event) => {
    if (openEvent(event)) return;
    const cell = event.target.closest(".month-cell");
    if (cell && !event.target.closest(".month-event")) { app.calendarDate = parseDate(cell.dataset.date); app.calendarMode = "day"; renderCalendar(); }
  });
  $$(".filter-tabs button").forEach((button) => button.addEventListener("click", () => { app.taskFilter = button.dataset.filter; $$(".filter-tabs button").forEach((tab) => tab.classList.toggle("selected", tab === button)); renderTasks(); }));
  document.addEventListener("change", (event) => {
    if (!event.target.classList.contains("task-check")) return;
    const row = event.target.closest("[data-task-id]");
    const task = app.state.tasks.find((item) => item.id === row?.dataset.taskId);
    if (task) toggleTask(task);
  });
  document.addEventListener("click", (event) => {
    const edit = event.target.closest(".task-more");
    if (edit) { const task = app.state.tasks.find((item) => item.id === edit.closest("[data-task-id]")?.dataset.taskId); if (task) showModal("task", task); }
    const apply = event.target.closest(".apply-plan");
    if (apply) applyPlan(apply);
  });
  $("#organize-tasks").addEventListener("click", () => { navigate("assistant"); organizeTasks(); });
  $("#plan-button").addEventListener("click", organizeTasks);
  $("#natural-form").addEventListener("submit", naturalSubmit);
  $$(".prompt-chip").forEach((button) => button.addEventListener("click", () => {
    if (button.textContent.includes("free time")) {
      showToast(`You have ${durationLabel(freeMinutesToday())} free in your working hours today.`);
    } else { organizeTasks(); }
  }));
  $("#save-settings").addEventListener("click", saveSettings);
  $("#save-branding-settings").addEventListener("click", saveSettings);
  $("#setting-accent-color").addEventListener("change", (event) => {
    app.pendingAccent = event.target.value;
    applyAppearance();
  });
  $("#setting-logo-style").addEventListener("change", (event) => {
    app.pendingLogoStyle = event.target.value;
    applyAppearance();
  });
  $("#setting-christmas-theme").addEventListener("change", (event) => {
    app.pendingChristmasTheme = event.target.checked;
    applyAppearance();
    if (!app.pendingAccent && !app.state.settings.accentColor) $("#setting-accent-color").value = isChristmasThemeActive() ? "red" : "blue";
  });
  $("#microsoft-connect").addEventListener("click", startMicrosoftConnect);
  $("#microsoft-disconnect").addEventListener("click", async () => {
    try { await disconnectMicrosoft(); }
    catch (error) { showToast(error.message, "error"); }
  });
  $("#export-data").addEventListener("click", exportData);
  $("#import-data").addEventListener("click", () => $("#import-file").click());
  $("#import-file").addEventListener("change", (event) => importData(event.target.files[0]));
  $("#mobile-menu").addEventListener("click", () => { $(".sidebar").classList.add("open"); $("#mobile-scrim").classList.add("open"); });
  $("#mobile-scrim").addEventListener("click", () => { $(".sidebar").classList.remove("open"); $("#mobile-scrim").classList.remove("open"); });
}

async function init() {
  bindEvents();
  try {
    app.state = await loadLocalState();
    await refreshState();
    await checkGoogleStatus();
    await handleMicrosoftRedirect();
    window.setInterval(renderClock, 30000);
    window.setInterval(checkReminders, 30000);
    checkReminders();
    const secureContext = location.protocol === "https:" || ["localhost", "127.0.0.1"].includes(location.hostname);
    if ("serviceWorker" in navigator && secureContext) {
      navigator.serviceWorker.register(new URL("./sw.js", location.href)).catch((error) => console.error("Service worker registration failed:", error));
    }
  } catch (error) {
    showToast(`Could not load your workspace: ${error.message}`, "error");
    console.error(error);
  }
}

init();
