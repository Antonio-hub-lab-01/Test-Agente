"""Microsoft Graph API (M365 / Outlook) integration tools for the meeting scheduler agent."""

import json
import os
from datetime import datetime, timedelta
from pathlib import Path

import pytz
import requests
import msal
from dotenv import load_dotenv

load_dotenv()

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TOKEN_CACHE_PATH = Path("token_cache.json")

# Required Microsoft Entra (Azure AD) app config — set these in .env
CLIENT_ID = os.getenv("M365_CLIENT_ID", "")
CLIENT_SECRET = os.getenv("M365_CLIENT_SECRET", "")
TENANT_ID = os.getenv("M365_TENANT_ID", "")
REDIRECT_URI = os.getenv("M365_REDIRECT_URI", "http://localhost:8080")

SCOPES = [
    "Calendars.ReadWrite",
    "Calendars.Read.Shared",
]


# ---------------------------------------------------------------------------
# Auth helpers
# ---------------------------------------------------------------------------

def _build_msal_app() -> msal.PublicClientApplication:
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE_PATH.exists():
        cache.deserialize(TOKEN_CACHE_PATH.read_text())

    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        token_cache=cache,
    )
    return app, cache


def _save_cache(cache: msal.SerializableTokenCache):
    if cache.has_state_changed:
        TOKEN_CACHE_PATH.write_text(cache.serialize())


def get_access_token() -> str:
    """
    Returns a valid access token, refreshing or triggering device-code flow as needed.
    On first run the user will be shown a URL + code to authenticate in the browser.
    """
    app, cache = _build_msal_app()

    accounts = app.get_accounts()
    result = None

    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"Error iniciando device flow: {flow.get('error_description')}")

        print("\n" + "=" * 60)
        print("AUTENTICACION REQUERIDA")
        print(flow["message"])
        print("=" * 60 + "\n")

        result = app.acquire_token_by_device_flow(flow)

    _save_cache(cache)

    if "access_token" not in result:
        raise RuntimeError(f"No se pudo obtener token: {result.get('error_description')}")

    return result["access_token"]


def _headers() -> dict:
    return {"Authorization": f"Bearer {get_access_token()}", "Content-Type": "application/json"}


def _graph_get(path: str, params: dict = None) -> dict:
    resp = requests.get(f"{GRAPH_BASE}{path}", headers=_headers(), params=params)
    resp.raise_for_status()
    return resp.json()


def _graph_post(path: str, body: dict) -> dict:
    resp = requests.post(f"{GRAPH_BASE}{path}", headers=_headers(), json=body)
    resp.raise_for_status()
    return resp.json()


# ---------------------------------------------------------------------------
# Tool functions
# ---------------------------------------------------------------------------

def get_my_events(start_datetime: str, end_datetime: str, timezone: str = "UTC") -> dict:
    """
    Returns the authenticated user's calendar events in the given time range.

    Args:
        start_datetime: ISO 8601 string without offset, e.g. "2026-04-29T09:00:00"
        end_datetime:   ISO 8601 string without offset, e.g. "2026-04-29T18:00:00"
        timezone:       IANA timezone name, e.g. "Europe/Madrid"

    Returns:
        dict with "events" list and "timezone"
    """
    try:
        tz = pytz.timezone(timezone)
        start_dt = tz.localize(datetime.fromisoformat(start_datetime))
        end_dt = tz.localize(datetime.fromisoformat(end_datetime))

        data = _graph_get(
            "/me/calendarView",
            params={
                "startDateTime": start_dt.isoformat(),
                "endDateTime": end_dt.isoformat(),
                "$select": "id,subject,start,end,showAs,isCancelled",
                "$orderby": "start/dateTime",
                "$top": 100,
            },
        )

        events = []
        for e in data.get("value", []):
            if e.get("isCancelled"):
                continue
            events.append(
                {
                    "id": e["id"],
                    "summary": e.get("subject", "(Sin título)"),
                    "start": e["start"]["dateTime"],
                    "end": e["end"]["dateTime"],
                    "show_as": e.get("showAs", "busy"),
                }
            )

        return {"events": events, "timezone": timezone}

    except Exception as err:
        return {"error": str(err)}


def get_freebusy(
    emails: list[str],
    start_datetime: str,
    end_datetime: str,
    timezone: str = "UTC",
) -> dict:
    """
    Queries free/busy info for a list of M365 users via Graph getSchedule.

    Args:
        emails:         List of attendee UPNs / emails in the same M365 tenant
        start_datetime: ISO 8601 start string
        end_datetime:   ISO 8601 end string
        timezone:       IANA timezone name

    Returns:
        dict mapping each email to its list of busy intervals
    """
    try:
        tz = pytz.timezone(timezone)
        start_dt = tz.localize(datetime.fromisoformat(start_datetime))
        end_dt = tz.localize(datetime.fromisoformat(end_datetime))

        body = {
            "schedules": emails,
            "startTime": {
                "dateTime": start_dt.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": timezone,
            },
            "endTime": {
                "dateTime": end_dt.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": timezone,
            },
            "availabilityViewInterval": 15,
        }

        data = _graph_post("/me/calendar/getSchedule", body)

        freebusy = {}
        for schedule in data.get("value", []):
            email = schedule["scheduleId"]
            busy_slots = []

            for item in schedule.get("scheduleItems", []):
                # Only include slots where the person is marked as busy/tentative/OOF
                if item.get("status") in ("busy", "tentative", "oof", "workingElsewhere"):
                    busy_slots.append(
                        {
                            "start": item["start"]["dateTime"],
                            "end": item["end"]["dateTime"],
                            "status": item.get("status"),
                        }
                    )

            freebusy[email] = {
                "busy": busy_slots,
                "working_hours": schedule.get("workingHours", {}),
            }

        return {"freebusy": freebusy, "timezone": timezone}

    except Exception as err:
        return {"error": str(err)}


def find_free_slots(
    freebusy_data: dict,
    my_events: list[dict],
    duration_minutes: int,
    search_start: str,
    search_end: str,
    timezone: str = "UTC",
    working_hours_start: int = 9,
    working_hours_end: int = 18,
) -> dict:
    """
    Finds common free slots for all participants (including the user).

    Args:
        freebusy_data:       Output of get_freebusy
        my_events:           User's own events from get_my_events
        duration_minutes:    Desired meeting length in minutes
        search_start:        ISO 8601 start of search window
        search_end:          ISO 8601 end of search window
        timezone:            IANA timezone name
        working_hours_start: Start hour of working day (0-23)
        working_hours_end:   End hour of working day (0-23)

    Returns:
        dict with "free_slots" list of {"start", "end"} dicts (up to 10)
    """
    tz = pytz.timezone(timezone)
    duration = timedelta(minutes=duration_minutes)

    busy_intervals: list[tuple[datetime, datetime]] = []

    # User's own busy slots (only events that block time)
    for event in my_events:
        if event.get("show_as") == "free":
            continue
        try:
            raw_start = event["start"]
            raw_end = event["end"]
            # Graph returns UTC naive strings; localise properly
            start = _parse_graph_dt(raw_start, tz)
            end = _parse_graph_dt(raw_end, tz)
            busy_intervals.append((start, end))
        except (ValueError, KeyError):
            continue

    # Attendees' busy slots
    for email, data in freebusy_data.get("freebusy", {}).items():
        for slot in data.get("busy", []):
            try:
                start = _parse_graph_dt(slot["start"], tz)
                end = _parse_graph_dt(slot["end"], tz)
                busy_intervals.append((start, end))
            except (ValueError, KeyError):
                continue

    busy_intervals.sort(key=lambda x: x[0])

    search_start_dt = tz.localize(datetime.fromisoformat(search_start))
    search_end_dt = tz.localize(datetime.fromisoformat(search_end))

    free_slots = []
    current = search_start_dt
    step = timedelta(minutes=15)

    while current + duration <= search_end_dt:
        slot_end = current + duration

        # Skip outside working hours
        if current.hour < working_hours_start:
            current = current.replace(hour=working_hours_start, minute=0, second=0)
            continue
        if slot_end.hour > working_hours_end or (
            slot_end.hour == working_hours_end and slot_end.minute > 0
        ):
            next_day = (current + timedelta(days=1)).replace(
                hour=working_hours_start, minute=0, second=0, microsecond=0
            )
            current = next_day
            continue

        # Skip weekends
        if current.weekday() >= 5:
            days_ahead = 7 - current.weekday()
            current = (current + timedelta(days=days_ahead)).replace(
                hour=working_hours_start, minute=0, second=0, microsecond=0
            )
            continue

        conflict = any(
            not (slot_end <= busy_start or current >= busy_end)
            for busy_start, busy_end in busy_intervals
        )

        if not conflict:
            free_slots.append(
                {
                    "start": current.strftime("%Y-%m-%dT%H:%M:%S"),
                    "end": slot_end.strftime("%Y-%m-%dT%H:%M:%S"),
                }
            )
            current += duration
        else:
            current += step

    return {"free_slots": free_slots[:10], "timezone": timezone}


def _parse_graph_dt(dt_str: str, tz: pytz.BaseTzInfo) -> datetime:
    """Parses a Graph API datetime string (may lack offset) and returns a tz-aware datetime."""
    dt_str = dt_str.rstrip("Z")
    dt = datetime.fromisoformat(dt_str)
    if dt.tzinfo is None:
        # Graph returns UTC when no offset is present
        dt = pytz.utc.localize(dt)
    return dt.astimezone(tz)


def create_meeting(
    title: str,
    start_datetime: str,
    end_datetime: str,
    attendee_emails: list[str],
    description: str = "",
    timezone: str = "UTC",
    location: str = "",
    online_meeting: bool = True,
) -> dict:
    """
    Creates a calendar event in Outlook and sends invitations to attendees.

    Args:
        title:            Event subject
        start_datetime:   ISO 8601 start string
        end_datetime:     ISO 8601 end string
        attendee_emails:  List of attendee email addresses
        description:      Optional HTML body for the invite
        timezone:         IANA timezone name
        location:         Optional physical/room location
        online_meeting:   Whether to create a Teams meeting link

    Returns:
        dict with "event_id", "web_link", and "join_url" (if Teams)
    """
    try:
        tz = pytz.timezone(timezone)
        start_dt = tz.localize(datetime.fromisoformat(start_datetime))
        end_dt = tz.localize(datetime.fromisoformat(end_datetime))

        body: dict = {
            "subject": title,
            "body": {"contentType": "HTML", "content": description},
            "start": {
                "dateTime": start_dt.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": timezone,
            },
            "end": {
                "dateTime": end_dt.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": timezone,
            },
            "attendees": [
                {
                    "emailAddress": {"address": email},
                    "type": "required",
                }
                for email in attendee_emails
            ],
            "isOnlineMeeting": online_meeting,
            "onlineMeetingProvider": "teamsForBusiness" if online_meeting else "unknown",
        }

        if location:
            body["location"] = {"displayName": location}

        created = _graph_post("/me/events", body)

        result = {
            "event_id": created["id"],
            "web_link": created.get("webLink", ""),
            "title": title,
            "start": start_datetime,
            "end": end_datetime,
            "timezone": timezone,
            "attendees": attendee_emails,
        }

        if online_meeting:
            join_url = (
                created.get("onlineMeeting", {}).get("joinUrl", "")
                or created.get("onlineMeetingUrl", "")
            )
            if join_url:
                result["join_url"] = join_url

        return result

    except Exception as err:
        return {"error": str(err)}
