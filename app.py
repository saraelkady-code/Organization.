import json
import os
import re
import secrets
import threading
import urllib.error
import urllib.parse
import urllib.request
from difflib import get_close_matches
from datetime import date, datetime, time, timedelta, timezone, tzinfo
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
DATA_FILE = DATA_DIR / "organization.json"
try:
    BERLIN = ZoneInfo("Europe/Berlin")
except ZoneInfoNotFoundError:
    class BerlinTimeZone(tzinfo):
        @staticmethod
        def _last_sunday(year, month):
            last_day = date(year + (month == 12), month % 12 + 1, 1) - timedelta(days=1)
            return last_day - timedelta(days=(last_day.weekday() + 1) % 7)

        def utcoffset(self, value):
            return timedelta(hours=1) + self.dst(value)

        def dst(self, value):
            if value is None:
                return timedelta(0)
            start_day = self._last_sunday(value.year, 3).day
            end_day = self._last_sunday(value.year, 10).day
            local = value.replace(tzinfo=None)
            starts = datetime(value.year, 3, start_day, 3)
            ends = datetime(value.year, 10, end_day, 2)
            if starts <= local < ends or (local.date() == ends.date() and local.hour == 2 and value.fold == 0):
                return timedelta(hours=1)
            return timedelta(0)

        def tzname(self, value):
            return "CEST" if self.dst(value) else "CET"

        def fromutc(self, value):
            utc_value = value.replace(tzinfo=None)
            start = datetime(value.year, 3, self._last_sunday(value.year, 3).day, 1)
            end = datetime(value.year, 10, self._last_sunday(value.year, 10).day, 1)
            daylight = start <= utc_value < end
            offset = timedelta(hours=2 if daylight else 1)
            local = utc_value + offset
            fold = int(end <= utc_value < end + timedelta(hours=1))
            return local.replace(tzinfo=self, fold=fold)

    BERLIN = BerlinTimeZone()
LOCK = threading.Lock()
OAUTH_STATES = set()


def now():
    return datetime.now(BERLIN)


def default_state():
    today = now().date()
    return {
        "events": [],
        "tasks": [],
        "settings": {
            "theme": "light",
            "timeFormat": "24",
            "timezone": "Europe/Berlin",
            "workStart": "09:00",
            "workEnd": "17:00",
            "weekStartsMonday": True,
            "reminders": True,
            "accentColor": "",
            "logoStyle": "classic",
            "christmasTheme": True,
            "snowfall": True,
        },
        "google": {"connected": False},
    }


def load_state():
    DATA_DIR.mkdir(exist_ok=True)
    if not DATA_FILE.exists():
        return default_state()
    try:
        with DATA_FILE.open("r", encoding="utf-8") as file:
            data = json.load(file)
        base = default_state()
        if not isinstance(data, dict):
            return base
        base.update({key: data[key] for key in ("events", "tasks", "settings", "google") if key in data})
        base["settings"] = {**default_state()["settings"], **base.get("settings", {})}
        base["settings"].pop("logo", None)
        base["google"] = {"connected": False, **base.get("google", {})}
        return base
    except (OSError, json.JSONDecodeError):
        raise RuntimeError("Could not read data/organization.json. Restore a valid JSON backup before continuing.")


def public_state(state):
    return {
        **state,
        "google": {"connected": bool(state["google"].get("refreshToken") or state["google"].get("accessToken"))},
    }


def save_state(state):
    DATA_DIR.mkdir(exist_ok=True)
    temporary = DATA_FILE.with_suffix(".tmp")
    with temporary.open("w", encoding="utf-8") as file:
        json.dump(state, file, ensure_ascii=False, indent=2)
    temporary.replace(DATA_FILE)


def parse_iso(value, field):
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=BERLIN)
        return parsed.astimezone(BERLIN)
    except (ValueError, AttributeError):
        raise ValueError("{} must be a valid ISO date or time".format(field))


def is_configured_google():
    return bool(os.environ.get("GOOGLE_CLIENT_ID") and os.environ.get("GOOGLE_CLIENT_SECRET"))


def google_redirect_uri():
    return os.environ.get("GOOGLE_REDIRECT_URI", "http://localhost:8000/auth/callback")


def event_conflicts(state, candidate, ignore_id=None):
    if candidate.get("allDay"):
        start = datetime.combine(date.fromisoformat(candidate["start"][:10]), time.min, BERLIN)
        end = datetime.combine(date.fromisoformat(candidate.get("end", candidate["start"])[:10]) + timedelta(days=1), time.min, BERLIN)
    else:
        start = parse_iso(candidate["start"], "start")
        end = parse_iso(candidate["end"], "end")
    if end <= start:
        raise ValueError("The end must be after the start.")
    conflicts = []
    for existing in state["events"]:
        if existing.get("id") == ignore_id or existing.get("status") == "cancelled":
            continue
        if existing.get("allDay"):
            other_start = datetime.combine(date.fromisoformat(existing["start"][:10]), time.min, BERLIN)
            other_end = datetime.combine(date.fromisoformat(existing.get("end", existing["start"])[:10]) + timedelta(days=1), time.min, BERLIN)
        else:
            other_start = parse_iso(existing["start"], "event start")
            other_end = parse_iso(existing["end"], "event end")
        if start < other_end and end > other_start:
            conflicts.append(existing.get("title", "Untitled event"))
    return conflicts


def normalize_event(payload, existing=None):
    event = {**(existing or {}), **payload}
    for field in ("title", "start", "end"):
        if not isinstance(event.get(field), str) or not event[field].strip():
            raise ValueError("{} is required.".format(field.capitalize()))
    event["title"] = event["title"].strip()[:160]
    event["allDay"] = bool(event.get("allDay", False))
    if event["allDay"]:
        date.fromisoformat(event["start"][:10])
        date.fromisoformat(event["end"][:10])
        if event["end"] < event["start"]:
            raise ValueError("The end date must not be before the start date.")
    else:
        start, end = parse_iso(event["start"], "start"), parse_iso(event["end"], "end")
        if end <= start:
            raise ValueError("The end must be after the start.")
        event["start"], event["end"] = start.isoformat(), end.isoformat()
    event["category"] = str(event.get("category", "Personal"))[:40]
    event["color"] = str(event.get("color", "#6c7cf0"))[:20]
    event["description"] = str(event.get("description", ""))[:2000]
    if event.get("reminder"):
        event["reminder"] = parse_iso(event["reminder"], "reminder").isoformat()
    else:
        event["reminder"] = None
    event["recurrence"] = event.get("recurrence", "none") if event.get("recurrence") in ("none", "daily", "weekly", "monthly") else "none"
    return event


def normalize_task(payload, existing=None):
    task = {**(existing or {}), **payload}
    title = task.get("title")
    if not isinstance(title, str) or not title.strip():
        raise ValueError("Task title is required.")
    task["title"] = title.strip()[:160]
    task["category"] = str(task.get("category", "Personal"))[:40]
    task["priority"] = task.get("priority", "medium") if task.get("priority") in ("low", "medium", "high") else "medium"
    task["completed"] = bool(task.get("completed", False))
    try:
        task["duration"] = max(5, min(720, int(task.get("duration", 60))))
    except (ValueError, TypeError):
        task["duration"] = 60
    for field in ("due", "reminder", "scheduledStart", "scheduledEnd"):
        if task.get(field):
            parsed = parse_iso(task[field], field)
            task[field] = parsed.isoformat()
        else:
            task[field] = None
    return task


def event_occurrence(event, target_day):
    start_date = date.fromisoformat(event["start"][:10])
    recurrence = event.get("recurrence", "none")
    days_from_start = (target_day - start_date).days
    if days_from_start < 0:
        return None
    if recurrence == "weekly" and days_from_start % 7:
        return None
    if recurrence == "monthly" and target_day.day != start_date.day:
        return None
    if recurrence == "none" and days_from_start:
        return None
    if event.get("allDay"):
        start = datetime.combine(target_day, time.min, BERLIN)
        span = (date.fromisoformat(event.get("end", event["start"])[:10]) - start_date).days + 1
        return start, start + timedelta(days=span)
    original_start = parse_iso(event["start"], "start")
    original_end = parse_iso(event["end"], "end")
    start = datetime.combine(target_day, original_start.timetz())
    return start, start + (original_end - original_start)


def schedule_tasks(state):
    settings = state["settings"]
    start_hour, start_minute = map(int, settings.get("workStart", "09:00").split(":"))
    end_hour, end_minute = map(int, settings.get("workEnd", "17:00").split(":"))
    pending = [task for task in state["tasks"] if not task.get("completed")]
    pending.sort(key=lambda task: (
        task.get("due") or "9999",
        {"high": 0, "medium": 1, "low": 2}.get(task.get("priority"), 1),
    ))
    busy = []
    today = now().date()
    for event in state["events"]:
        if event.get("status") == "cancelled":
            continue
        for day_offset in range(15):
            occurrence = event_occurrence(event, today + timedelta(days=day_offset))
            if occurrence:
                busy.append(occurrence)
    for task in pending:
        if task.get("scheduledStart") and task.get("scheduledEnd"):
            busy.append((parse_iso(task["scheduledStart"], "scheduledStart"), parse_iso(task["scheduledEnd"], "scheduledEnd")))
    suggestions = []
    for task in pending:
        if task.get("scheduledStart"):
            continue
        duration = timedelta(minutes=task["duration"])
        deadline = parse_iso(task["due"], "due").date() if task.get("due") else today + timedelta(days=7)
        found = None
        for day_offset in range(0, 15):
            current_day = today + timedelta(days=day_offset)
            if current_day > deadline:
                break
            cursor = datetime.combine(current_day, time(start_hour, start_minute), BERLIN)
            finish_day = datetime.combine(current_day, time(end_hour, end_minute), BERLIN)
            if day_offset == 0:
                cursor = max(cursor, now().replace(second=0, microsecond=0) + timedelta(minutes=5))
            day_busy = sorted((a, b) for a, b in busy if a.date() == current_day or b.date() == current_day)
            for block_start, block_end in day_busy:
                if cursor + duration <= block_start:
                    found = (cursor, cursor + duration)
                    break
                if cursor < block_end:
                    cursor = block_end
            if found:
                break
            if cursor + duration <= finish_day:
                found = (cursor, cursor + duration)
                break
        if found:
            suggestions.append({
                "taskId": task["id"],
                "title": task["title"],
                "start": found[0].isoformat(),
                "end": found[1].isoformat(),
                "priority": task["priority"],
            })
            busy.append(found)
    return {
        "suggestions": suggestions,
        "freeTime": find_free_time(state),
        "notes": ["Tasks are prioritized by deadline, then priority, and fitted inside your working hours."],
    }


def find_free_time(state):
    today = now().date()
    start_hour, start_minute = map(int, state["settings"].get("workStart", "09:00").split(":"))
    end_hour, end_minute = map(int, state["settings"].get("workEnd", "17:00").split(":"))
    work_start = datetime.combine(today, time(start_hour, start_minute), BERLIN)
    work_end = datetime.combine(today, time(end_hour, end_minute), BERLIN)
    work_start = max(work_start, now())
    busy = []
    for event in state["events"]:
        if event.get("status") == "cancelled":
            continue
        occurrence = event_occurrence(event, today)
        if occurrence and occurrence[0] < work_end and occurrence[1] > work_start:
            busy.append((max(occurrence[0], work_start), min(occurrence[1], work_end)))
    for item in [task for task in state["tasks"] if not task.get("completed") and task.get("scheduledStart")]:
        begin_value, end_value = item.get("scheduledStart"), item.get("scheduledEnd")
        if not begin_value or not end_value:
            continue
        begin, end = parse_iso(begin_value, "start"), parse_iso(end_value, "end")
        if begin < work_end and end > work_start:
            busy.append((max(begin, work_start), min(end, work_end)))
    busy.sort()
    minutes = 0
    cursor = work_start
    for begin, end in busy:
        if begin > cursor:
            minutes += int((begin - cursor).total_seconds() // 60)
        cursor = max(cursor, end)
    if cursor < work_end:
        minutes += int((work_end - cursor).total_seconds() // 60)
    return minutes


def first_free_work_slot(state, duration_minutes=30):
    settings = state["settings"]
    start_hour, start_minute = map(int, settings.get("workStart", "09:00").split(":"))
    end_hour, end_minute = map(int, settings.get("workEnd", "17:00").split(":"))
    current = now().replace(second=0, microsecond=0)
    work_start = datetime.combine(current.date(), time(start_hour, start_minute), BERLIN)
    work_end = datetime.combine(current.date(), time(end_hour, end_minute), BERLIN)
    cursor = max(work_start, current)

    busy = []
    for event in state["events"]:
        if event.get("status") == "cancelled":
            continue
        occurrence = event_occurrence(event, current.date())
        if occurrence:
            busy.append(occurrence)
    for task in state["tasks"]:
        if task.get("completed") or not task.get("scheduledStart") or not task.get("scheduledEnd"):
            continue
        busy.append((parse_iso(task["scheduledStart"], "scheduledStart"), parse_iso(task["scheduledEnd"], "scheduledEnd")))

    for block_start, block_end in sorted(busy):
        if cursor + timedelta(minutes=duration_minutes) <= block_start:
            return cursor, cursor + timedelta(minutes=duration_minutes)
        if cursor < block_end:
            cursor = max(cursor, block_end)
    if cursor + timedelta(minutes=duration_minutes) <= work_end:
        return cursor, cursor + timedelta(minutes=duration_minutes)
    if current.date() < (current + timedelta(days=1)).date():
        for offset in range(1, 15):
            day = current.date() + timedelta(days=offset)
            cursor = datetime.combine(day, time(start_hour, start_minute), BERLIN)
            finish = datetime.combine(day, time(end_hour, end_minute), BERLIN)
            day_busy = []
            for event in state["events"]:
                if event.get("status") == "cancelled":
                    continue
                occurrence = event_occurrence(event, day)
                if occurrence:
                    day_busy.append(occurrence)
            for block_start, block_end in sorted(day_busy):
                if cursor + timedelta(minutes=duration_minutes) <= block_start:
                    return cursor, cursor + timedelta(minutes=duration_minutes)
                if cursor < block_end:
                    cursor = max(cursor, block_end)
            if cursor + timedelta(minutes=duration_minutes) <= finish:
                return cursor, cursor + timedelta(minutes=duration_minutes)
    return None


def parse_natural_input(text, state=None):
    text = text.strip()
    if not text:
        raise ValueError("Tell me what you would like to remember.")
    lower = text.lower()
    typo_words = {
        "remimd": "remind", "reminde": "remind", "remeber": "remember",
        "tomorow": "tomorrow", "tomoroww": "tomorrow", "tommorrow": "tomorrow",
        "tommorow": "tomorrow", "tomo": "tomorrow",
        "minuts": "minutes", "mins": "minutes", "minuite": "minute",
        "minuites": "minutes", "houre": "hour", "houres": "hours", "tmrw": "tomorrow",
        "todday": "today", "teomorrow": "tomorrow",
        "wendsday": "wednesday", "wednsday": "wednesday", "thurday": "thursday",
        "fridy": "friday", "satrday": "saturday", "sundy": "sunday",
    }
    known_words = set(typo_words.values()) | {
        "remind", "remember", "tomorrow", "today", "monday", "tuesday",
        "wednesday", "thursday", "friday", "saturday", "sunday", "minutes",
        "minute", "hours", "hour", "free", "work", "schedule", "study",
    }
    for word, corrected in typo_words.items():
        lower = re.sub(r"\b{}\b".format(re.escape(word)), corrected, lower)
    lower_words = re.findall(r"\b[a-z]+\b", lower)
    for word in lower_words:
        if word not in typo_words and len(word) >= 4:
            matches = get_close_matches(word, known_words, n=1, cutoff=0.78)
            if matches:
                lower = re.sub(r"\b{}\b".format(re.escape(word)), matches[0], lower)
    current = now()
    day = current.date()
    relative_time = False
    relative_match = re.search(
        r"\bin\s*(\d{1,3})\s*(m|min|mins?|minutes?|h|hr|hrs?|hours?)?\b",
        lower,
    )
    if relative_match:
        amount = int(relative_match.group(1))
        unit = (relative_match.group(2) or "minutes").lower()
        if unit.startswith("h"):
            begin = current + timedelta(hours=amount)
        else:
            begin = current + timedelta(minutes=amount)
        day = begin.date()
        hour, minute = begin.hour, begin.minute
        relative_time = True
    elif "day after tomorrow" in lower:
        day += timedelta(days=2)
    elif "tomorrow" in lower:
        day += timedelta(days=1)
    elif "today" in lower:
        pass
    else:
        weekdays = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3, "friday": 4, "saturday": 5, "sunday": 6}
        for name, weekday in weekdays.items():
            if name in lower:
                delta = (weekday - day.weekday()) % 7 or 7
                day += timedelta(days=delta)
                break
        relative_time = False
    hour, minute = 9, 0
    if relative_time:
        hour, minute = begin.hour, begin.minute
    else:
        match = re.search(r"\b(?:at\s*)?(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b", lower)
        if match:
            hour = int(match.group(1)) % 12 + (12 if match.group(3) == "pm" else 0)
            minute = int(match.group(2) or 0)
        else:
            match = re.search(r"\b(?:at\s*)?(\d{1,2}):(\d{2})\b", lower)
            if match:
                hour, minute = int(match.group(1)), int(match.group(2))
    if hour > 23 or minute > 59:
        raise ValueError("I couldn't understand that time. Try a time such as 5 PM or 17:00.")
    title = re.sub(r"\bin\s*\d{1,3}\s*(?:m|min|mins?|minutes?|h|hr|hrs?|hours?)?\b", " ", text, flags=re.I)
    title = re.sub(r"\b(remind me|remimd me|reminde me|reminder|remember|remeber|schedule|please|to|on|at|in|a|any|tomorrow|today|day after tomorrow|monday|tuesday|wednesday|thursday|friday|saturday|sunday|(?:minutes?|minuts?|mins?|hours?|houres?|hrs?)|free\s+(?:work\s+)?(?:slot|time|hours?)|work\s+hours?)\b", " ", title, flags=re.I)
    title = re.sub(r"\b\d{1,2}(?::\d{2})?\s*(?:am|pm)?\b", " ", title, flags=re.I)
    title = re.sub(r"\s+", " ", title).strip(" .,-")
    if not title:
        title = "Reminder"

    free_slot_request = bool(re.search(r"\b(any\s*(?:time|place)|free\s+(?:work\s+)?(?:slot|time|hours?)|any\s+(?:free\s+)?(?:work\s+)?(?:slot|time|hours?|place)|next\s+free)\b", lower))
    if free_slot_request and state is not None:
        slot = first_free_work_slot(state)
        if slot:
            begin, end = slot
            hour, minute = begin.hour, begin.minute
            day = begin.date()
            return {
                "title": title[:160],
                "start": begin.isoformat(),
                "end": end.isoformat(),
                "reminder": (begin - timedelta(minutes=10)).isoformat(),
                "category": "Reminder",
                "color": "#73b89b",
            }
        raise ValueError("I couldn't find a free work-hour slot in the next two weeks.")

    begin = datetime.combine(day, time(hour, minute), BERLIN)
    return {
        "title": title[:160],
        "start": begin.isoformat(),
        "end": (begin + timedelta(minutes=30)).isoformat(),
        "reminder": (begin - timedelta(minutes=10)).isoformat(),
        "category": "Reminder",
        "color": "#a58bea",
    }


def google_request(url, token, method="GET", body=None):
    headers = {"Authorization": "Bearer " + token, "Accept": "application/json"}
    data = None
    if body is not None:
        headers["Content-Type"] = "application/json"
        data = json.dumps(body).encode("utf-8")
    request = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(request, timeout=15) as response:
        return json.loads(response.read().decode("utf-8")) if response.status != 204 else {}


class Handler(BaseHTTPRequestHandler):
    server_version = "Organization/1.0"

    def log_message(self, fmt, *args):
        print("{} - {}".format(self.address_string(), fmt % args))

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_json(self):
        try:
            length = min(int(self.headers.get("Content-Length", "0")), 2_000_000)
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except (ValueError, UnicodeDecodeError, json.JSONDecodeError):
            raise ValueError("Request body must be valid JSON.")

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        try:
            if path == "/api/state":
                with LOCK:
                    self.send_json(public_state(load_state()))
                return
            if path == "/api/google/status":
                with LOCK:
                    state = load_state()
                self.send_json({"configured": is_configured_google(), "connected": bool(state["google"].get("refreshToken") or state["google"].get("accessToken"))})
                return
            if path == "/auth/google":
                if not is_configured_google():
                    self.send_error(503, "Configure GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET first.")
                    return
                state = secrets.token_urlsafe(24)
                OAUTH_STATES.add(state)
                query = urllib.parse.urlencode({
                    "client_id": os.environ["GOOGLE_CLIENT_ID"],
                    "redirect_uri": google_redirect_uri(),
                    "response_type": "code",
                    "scope": "https://www.googleapis.com/auth/calendar.events",
                    "access_type": "offline",
                    "prompt": "consent",
                    "state": state,
                })
                self.send_response(302)
                self.send_header("Location", "https://accounts.google.com/o/oauth2/v2/auth?" + query)
                self.end_headers()
                return
            if path == "/auth/callback":
                self.google_callback()
                return
            if path == "/":
                file_path = ROOT / "index.html"
                content_type = "text/html; charset=utf-8"
            elif path in ("/styles.css", "/app.js", "/manifest.webmanifest", "/sw.js", "/icon.svg", "/icon-192.png", "/icon-512.png"):
                file_path = ROOT / path.lstrip("/")
                content_type = {
                    ".css": "text/css; charset=utf-8",
                    ".js": "application/javascript; charset=utf-8",
                    ".webmanifest": "application/manifest+json; charset=utf-8",
                    ".svg": "image/svg+xml",
                    ".png": "image/png",
                }.get(file_path.suffix, "application/octet-stream")
            else:
                self.send_error(404)
                return
            if not file_path.is_file():
                self.send_error(404)
                return
            body = file_path.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(body)))
            if file_path.name == "sw.js":
                self.send_header("Service-Worker-Allowed", "/")
            self.end_headers()
            self.wfile.write(body)
        except (OSError, RuntimeError) as error:
            self.send_json({"error": str(error)}, 500)

    def google_callback(self):
        params = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        supplied_state = params.get("state", [""])[0]
        if supplied_state not in OAUTH_STATES:
            self.send_error(400, "Invalid OAuth state.")
            return
        OAUTH_STATES.remove(supplied_state)
        code = params.get("code", [""])[0]
        if not code:
            self.send_error(400, "Google did not return an authorization code.")
            return
        token_data = urllib.parse.urlencode({
            "code": code,
            "client_id": os.environ["GOOGLE_CLIENT_ID"],
            "client_secret": os.environ["GOOGLE_CLIENT_SECRET"],
            "redirect_uri": google_redirect_uri(),
            "grant_type": "authorization_code",
        }).encode("utf-8")
        request = urllib.request.Request("https://oauth2.googleapis.com/token", data=token_data, headers={"Content-Type": "application/x-www-form-urlencoded"})
        try:
            with urllib.request.urlopen(request, timeout=15) as response:
                tokens = json.loads(response.read().decode("utf-8"))
            with LOCK:
                state = load_state()
                state["google"].update({"accessToken": tokens["access_token"], "refreshToken": tokens.get("refresh_token", state["google"].get("refreshToken")), "expiresAt": (now() + timedelta(seconds=tokens.get("expires_in", 3600))).isoformat()})
                save_state(state)
            self.send_response(302)
            self.send_header("Location", "/?google=connected")
            self.end_headers()
        except (urllib.error.URLError, KeyError, RuntimeError, OSError) as error:
            self.send_error(502, "Google authorization failed: {}".format(error))

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        try:
            data = self.read_json()
            if path == "/api/import":
                state = data
                if not isinstance(state, dict) or not isinstance(state.get("events"), list) or not isinstance(state.get("tasks"), list):
                    raise ValueError("Import file must contain events and tasks arrays.")
                for event in state["events"]:
                    normalize_event(event)
                for task in state["tasks"]:
                    normalize_task(task)
                with LOCK:
                    current = load_state()
                    current["events"], current["tasks"] = state["events"], state["tasks"]
                    if isinstance(state.get("settings"), dict):
                        current["settings"].update(state["settings"])
                    save_state(current)
                    self.send_json(current)
                return
            if path == "/api/events":
                with LOCK:
                    state = load_state()
                    event = normalize_event(data)
                    conflicts = event_conflicts(state, event)
                    event["id"] = secrets.token_urlsafe(12)
                    event["createdAt"] = now().isoformat()
                    state["events"].append(event)
                    save_state(state)
                    self.send_json({"event": event, "conflicts": conflicts}, 201)
                return
            if path == "/api/tasks":
                with LOCK:
                    state = load_state()
                    task = normalize_task(data)
                    task["id"] = secrets.token_urlsafe(12)
                    task["createdAt"] = now().isoformat()
                    state["tasks"].append(task)
                    save_state(state)
                    self.send_json(task, 201)
                return
            if path == "/api/settings":
                with LOCK:
                    state = load_state()
                    allowed = {"theme", "timeFormat", "timezone", "workStart", "workEnd", "weekStartsMonday", "reminders", "accentColor", "logoStyle", "christmasTheme", "snowfall"}
                    state["settings"].update({key: value for key, value in data.items() if key in allowed})
                    if state["settings"]["theme"] not in ("light", "dark"):
                        raise ValueError("Theme must be light or dark.")
                    if state["settings"]["timeFormat"] not in ("12", "24"):
                        raise ValueError("Time format must be 12 or 24.")
                    accent_color = state["settings"]["accentColor"]
                    if not isinstance(accent_color, str) or (accent_color and accent_color not in {"green", "red", "blue", "purple", "pink", "orange", "yellow"} and not re.fullmatch(r"#[0-9a-fA-F]{6}", accent_color)):
                        raise ValueError("Choose one of the available theme colors.")
                    if state["settings"]["logoStyle"] not in ("classic", "3d"):
                        raise ValueError("Choose a logo design.")
                    if type(state["settings"]["christmasTheme"]) is not bool or type(state["settings"]["snowfall"]) is not bool:
                        raise ValueError("Seasonal settings must be enabled or disabled.")
                    for field in ("workStart", "workEnd"):
                        datetime.strptime(state["settings"][field], "%H:%M")
                    save_state(state)
                    self.send_json(state["settings"])
                return
            if path == "/api/assistant/parse":
                with LOCK:
                    state = load_state()
                    self.send_json({"event": parse_natural_input(str(data.get("text", "")), state)})
                return
            if path == "/api/assistant/organize":
                with LOCK:
                    self.send_json(schedule_tasks(load_state()))
                return
            if path == "/api/google/sync":
                self.google_sync(data)
                return
            self.send_json({"error": "Not found"}, 404)
        except ValueError as error:
            self.send_json({"error": str(error)}, 400)
        except (OSError, RuntimeError) as error:
            self.send_json({"error": str(error)}, 500)

    def google_sync(self, data):
        with LOCK:
            state = load_state()
        google = state["google"]
        if not is_configured_google():
            self.send_json({"error": "Google Calendar is not configured. Set GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET, then restart the app."}, 400)
            return
        if not google.get("refreshToken") and not google.get("accessToken"):
            self.send_json({"error": "Connect your Google account before synchronizing."}, 400)
            return
        token = google.get("accessToken")
        expires = parse_iso(google["expiresAt"], "token expiry") if google.get("expiresAt") else now()
        if not token or expires <= now() + timedelta(seconds=30):
            token_body = urllib.parse.urlencode({
                "client_id": os.environ["GOOGLE_CLIENT_ID"],
                "client_secret": os.environ["GOOGLE_CLIENT_SECRET"],
                "refresh_token": google["refreshToken"],
                "grant_type": "refresh_token",
            }).encode("utf-8")
            request = urllib.request.Request("https://oauth2.googleapis.com/token", data=token_body, headers={"Content-Type": "application/x-www-form-urlencoded"})
            with urllib.request.urlopen(request, timeout=15) as response:
                tokens = json.loads(response.read().decode("utf-8"))
            token = tokens["access_token"]
            with LOCK:
                state = load_state()
                state["google"].update({"accessToken": token, "expiresAt": (now() + timedelta(seconds=tokens.get("expires_in", 3600))).isoformat()})
                save_state(state)
        base = "https://www.googleapis.com/calendar/v3/calendars/primary/events"
        mode = data.get("mode", "import")
        imported_google_ids = set()
        if mode in ("import", "sync"):
            query = urllib.parse.urlencode({"timeMin": now().isoformat(), "maxResults": 250, "singleEvents": "true", "orderBy": "startTime"})
            result = google_request(base + "?" + query, token)
            imported = 0
            with LOCK:
                state = load_state()
                google_ids = {event.get("googleId"): event for event in state["events"] if event.get("googleId")}
                for item in result.get("items", []):
                    start_data = item.get("start", {})
                    end_data = item.get("end", {})
                    all_day = "date" in start_data
                    start_value = start_data.get("dateTime", start_data.get("date"))
                    end_value = end_data.get("dateTime", end_data.get("date"))
                    if not start_value or not end_value:
                        continue
                    if all_day:
                        end_value = (date.fromisoformat(end_value) - timedelta(days=1)).isoformat()
                    found = google_ids.get(item["id"])
                    event = normalize_event({
                        "id": found["id"] if found else secrets.token_urlsafe(12),
                        "googleId": item["id"],
                        "title": item.get("summary", "Untitled event"),
                        "start": start_value,
                        "end": end_value,
                        "allDay": all_day,
                        "description": item.get("description", ""),
                        "category": "Google Calendar",
                        "color": "#4f8dca",
                        "recurrence": "none",
                    }, found)
                    if found:
                        state["events"][state["events"].index(found)] = event
                    else:
                        state["events"].append(event)
                    imported += 1
                    imported_google_ids.add(item["id"])
                save_state(state)
        exported = 0
        if mode in ("export", "sync"):
            with LOCK:
                state = load_state()
            for event in state["events"]:
                if event.get("googleId") in imported_google_ids:
                    continue
                start = {"date": event["start"][:10]} if event.get("allDay") else {"dateTime": event["start"], "timeZone": "Europe/Berlin"}
                end_date = date.fromisoformat(event["end"][:10]) + timedelta(days=1) if event.get("allDay") else None
                end = {"date": end_date.isoformat()} if event.get("allDay") else {"dateTime": event["end"], "timeZone": "Europe/Berlin"}
                payload = {"summary": event["title"], "description": event.get("description", ""), "start": start, "end": end}
                if event.get("googleId"):
                    event_url = base + "/" + urllib.parse.quote(event["googleId"], safe="")
                    google_request(event_url, token, "PATCH", payload)
                    created_id = event["googleId"]
                else:
                    created = google_request(base, token, "POST", payload)
                    created_id = created.get("id")
                with LOCK:
                    state = load_state()
                    match = next((entry for entry in state["events"] if entry["id"] == event["id"]), None)
                    if match:
                        match["googleId"] = created_id
                        save_state(state)
                exported += 1
        self.send_json({"imported": locals().get("imported", 0), "exported": exported})

    def do_PUT(self):
        path = urllib.parse.urlparse(self.path).path.split("/")
        try:
            data = self.read_json()
            if len(path) != 4 or path[1] != "api" or path[2] not in ("events", "tasks"):
                self.send_json({"error": "Not found"}, 404)
                return
            collection_name = path[2]
            with LOCK:
                state = load_state()
                collection = state[collection_name]
                item = next((entry for entry in collection if entry["id"] == path[3]), None)
                if item is None:
                    self.send_json({"error": "Item not found"}, 404)
                    return
                updated = normalize_event(data, item) if collection_name == "events" else normalize_task(data, item)
                if collection_name == "events":
                    conflicts = event_conflicts(state, updated, item["id"])
                else:
                    conflicts = []
                item.update(updated)
                save_state(state)
                self.send_json({"item": item, "conflicts": conflicts})
        except ValueError as error:
            self.send_json({"error": str(error)}, 400)
        except (OSError, RuntimeError) as error:
            self.send_json({"error": str(error)}, 500)

    def do_DELETE(self):
        path = urllib.parse.urlparse(self.path).path.split("/")
        if len(path) != 4 or path[1] != "api" or path[2] not in ("events", "tasks"):
            self.send_json({"error": "Not found"}, 404)
            return
        with LOCK:
            state = load_state()
            original = state[path[2]]
            filtered = [entry for entry in original if entry.get("id") != path[3]]
            if len(filtered) == len(original):
                self.send_json({"error": "Item not found"}, 404)
                return
            state[path[2]] = filtered
            save_state(state)
            self.send_json({"ok": True})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    print("Organization is ready at http://localhost:{}".format(port))
    ThreadingHTTPServer((os.environ.get("HOST", "127.0.0.1"), port), Handler).serve_forever()
