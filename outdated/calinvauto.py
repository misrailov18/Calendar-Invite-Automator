from __future__ import annotations

import os
import re
from collections import defaultdict
from typing import Dict, List
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from datetime import datetime
from zoneinfo import ZoneInfo

# ---------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------

SPREADSHEET_ID = "11SFlgTdS9jh6ZxqdPKhDva3ulWuNNRNr5X0QGQgpngI" # between /d and /edit
SHEET_NAME = "small-test" # CHANGE THIS
EMAIL_COLUMN = "L" 
HONORS_COLUMN = "O"
EXEMPTION_COLUMN = "P"
MATH_PLACEMENT_COLUMN = "Q"
PLACEMENT_START_COLUMN = "R"
PLACEMENT_END_COLUMN = "X"

EVENT_YEAR = 2026
START_ROW = 2

CALENDAR_ID = "primary"
TIME_ZONE = "America/New_York"
EVENT_TITLE_TEMPLATE = "SoE {meeting_number} Summer Squad {squad_number} w/{leader_name}, {math_placement}"

EVENT_DESCRIPTION_TEMPLATE = """
You have chosen <b>Summer Squad #{squad_number}</b> with me, {leader_name}! 

Please <u>confirm your attendance</u> to our {meeting_number} Virtual Summer Squad meeting <u>by accepting the calendar invitation</u>.

The Summer Squads are <b><u>mandatory</u></b>. They are meant to assist you in connecting with others who may be in the same courses as you and will help you get ready for New Student Orientation and Fall registration.

Don't forget to complete your SOE 2030 Advising Canvas course and join Slack to stay connected with all the info you need to prepare for your first semester at Rutgers!

Here is the Zoom link: <b>{zoom_link}</b>

If you have any trouble connecting, please message me in our private <b>#squad-{squad_number}</b> channel.
""".strip()

# KEEP THIS TRUE UNTIL YOU HAVE VERIFIED EVERYTHING.
# True  = print what would happen, but do not create invites.
# False = actually create calendar invites.
DRY_RUN = True

# "all" sends invitation emails.
# "none" creates the event silently.
SEND_UPDATES = "none"


SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/calendar.events",
]

ALWAYS_ATTENDEE_EMAILS = [ # DC and CC
    "first_person@example.com",
    "second_person@example.com",
]

# ---------------------------------------------------------
# GOOGLE AUTHENTICATION
# ---------------------------------------------------------

def get_google_services():
    """
    Authenticates with Google and returns Sheets and Calendar services.

    Required file:
    - credentials.json

    Automatically creates:
    - token.json
    """

    creds = None

    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists("credentials.json"):
                raise FileNotFoundError(
                    "Missing credentials.json. Put credentials.json in this folder."
                )

            flow = InstalledAppFlow.from_client_secrets_file(
                "credentials.json",
                SCOPES
            )

            creds = flow.run_local_server(
                host="localhost",
                port=8000,
                open_browser=False,
                timeout_seconds=150
            )

        with open("token.json", "w") as token_file:
            token_file.write(creds.to_json())

    sheets_service = build("sheets", "v4", credentials=creds)
    calendar_service = build("calendar", "v3", credentials=creds)

    return sheets_service, calendar_service

def column_letter_to_index(column_letter: str) -> int:
    """
    Converts spreadsheet column letters to zero-based indexes.

    Examples:
    A -> 0
    B -> 1
    C -> 2
    AA -> 26
    """

    column_letter = column_letter.upper().strip()
    result = 0

    for char in column_letter:
        if not char.isalpha():
            raise ValueError(f"Invalid column letter: {column_letter}")

        result = result * 26 + (ord(char) - ord("A") + 1)

    return result - 1


def normalize_email(value) -> str | None:
    """
    Cleans and validates an email value.
    """

    if value is None:
        return None

    email = str(value).strip()

    if not email:
        return None

    if "@" not in email or "." not in email:
        return None

    return email

def find_schedule_text(row: List[str]) -> str | None:
    """
    Finds the non-empty schedule value from columns R through X.

    Example:
    "Squad 9 Aaron Tuesdays, 6/30 & 8/11 4:00pm-5:15pm EST"
    """

    start_index = column_letter_to_index(PLACEMENT_START_COLUMN)
    end_index = column_letter_to_index(PLACEMENT_END_COLUMN)

    for index in range(start_index, end_index + 1):
        if index < len(row):
            value = str(row[index]).strip()

            if value:
                return value

    return None
def parse_schedule_text(schedule_text: str) -> dict | None:
    """
    Parses schedule text like:

    "Squad 9 Aaron Tuesdays, 6/30 & 8/11 4:00pm-5:15pm EST"

    Returns:
    {
        "squad_number": "9",
        "dates": ["6/30", "8/11"],
        "start_time": "4:00pm",
        "end_time": "5:15pm"
    }
    """

    if not schedule_text:
        return None

    squad_match = re.search(r"\bSquad\s+(\d+)\b", schedule_text, re.IGNORECASE)

    if not squad_match:
        return None

    squad_number = squad_match.group(1)

    name_match = re.search(
        r"\bSquad\s+\d+\s+([A-Za-z]+)\b",
        schedule_text,
        re.IGNORECASE
    )

    if not name_match:
        return None

    leader_name = name_match.group(1)

    dates = re.findall(r"\b\d{1,2}/\d{1,2}\b", schedule_text)

    time_match = re.search(
        r"(\d{1,2}:\d{2}\s*[ap]m)\s*-\s*(\d{1,2}:\d{2}\s*[ap]m)",
        schedule_text,
        re.IGNORECASE
    )

    if not dates or not time_match:
        return None

    start_time = time_match.group(1).replace(" ", "").lower()
    end_time = time_match.group(2).replace(" ", "").lower()

    return {
        "squad_number": squad_number,
        "leader_name": leader_name,
        "dates": dates,
        "start_time": start_time,
        "end_time": end_time,
    }
def build_event_datetimes(date_text: str, start_time_text: str, end_time_text: str):
    """
    Converts:
    date_text = "6/30"
    start_time_text = "4:00pm"
    end_time_text = "5:15pm"

    Into:
    "2026-06-30T16:00:00"
    "2026-06-30T17:15:00"
    """

    start_dt = datetime.strptime(
        f"{EVENT_YEAR}/{date_text} {start_time_text}",
        "%Y/%m/%d %I:%M%p"
    )

    end_dt = datetime.strptime(
        f"{EVENT_YEAR}/{date_text} {end_time_text}",
        "%Y/%m/%d %I:%M%p"
    )

    return (
        start_dt.strftime("%Y-%m-%dT%H:%M:%S"),
        end_dt.strftime("%Y-%m-%dT%H:%M:%S")
    )    
    
def ordinal(n: int) -> str:
    """
    Converts:
    1 -> 1st
    2 -> 2nd
    3 -> 3rd
    4 -> 4th
    """
    if 10 <= n % 100 <= 20:
        suffix = "th"
    else:
        suffix = {
            1: "st",
            2: "nd",
            3: "rd"
        }.get(n % 10, "th")

    return f"{n}{suffix}"

def parse_math_placement(value) -> str:
    text = str(value or "").strip()
    match = re.search(r"\(([^)]+)\)", text)
    return match.group(1).strip() if match else "No Math Placement"

def get_math_placement_from_row(row: List[str]) -> str:
    """
    Determines math placement using columns O, P, and Q.

    Rules:
    1. If column O = Yes AND
       (
         column Q = "ALEKS Score of 85-100 (CLS) 640:151"
         OR
         column P = "No because I'm exempt based on my junior college credits earned."
       )
       then math placement = "Honors"

    2. Else if column P =
       "No because I'm exempt based on my junior college credits earned."
       then math placement = "Calc 152+"

    3. Else extract placement from column Q:
       "ALEKS Score of 85-100 (CLS) 640:151" -> "CLS"

    4. Else return "No Math Placement"
    """

    honors_index = column_letter_to_index(HONORS_COLUMN)
    exemption_index = column_letter_to_index(EXEMPTION_COLUMN)
    math_index = column_letter_to_index(MATH_PLACEMENT_COLUMN)

    honors_value = str(row[honors_index]).strip() if honors_index < len(row) else ""
    exemption_value = str(row[exemption_index]).strip() if exemption_index < len(row) else ""
    math_value = str(row[math_index]).strip() if math_index < len(row) else ""

    honors_yes = honors_value.lower() == "yes"

    junior_college_exempt = (
        exemption_value
        == "No because I'm exempt based on my junior college credits earned."
    )

    cls_aleks = (
        math_value
        == "ALEKS Score of 85-100 (CLS) 640:151"
    )

    if honors_yes and (cls_aleks or junior_college_exempt):
        return "Honors"

    if junior_college_exempt:
        return "Calc 152+"

    return parse_math_placement(math_value)

def add_timezone_offset(datetime_text: str, time_zone: str) -> str:
    """
    Converts:
    "2026-06-30T16:00:00"

    Into something like:
    "2026-06-30T16:00:00-04:00"

    using America/New_York rules.
    """

    naive_dt = datetime.strptime(datetime_text, "%Y-%m-%dT%H:%M:%S")
    aware_dt = naive_dt.replace(tzinfo=ZoneInfo(time_zone))

    return aware_dt.isoformat()

def combine_attendees(roster_emails: List[str]) -> List[str]:
    """
    Combines squad roster emails with fixed attendees.
    Removes duplicates while preserving order.
    """

    combined = roster_emails + ALWAYS_ATTENDEE_EMAILS

    unique_emails = []
    seen = set()

    for email in combined:
        clean_email = email.strip()
        email_key = clean_email.lower()

        if email_key not in seen:
            unique_emails.append(clean_email)
            seen.add(email_key)

    return unique_emails
# ---------------------------------------------------------
# GOOGLE SHEETS FUNCTIONS
# ---------------------------------------------------------

def read_sheet_rows(sheets_service) -> List[List[str]]:
    """
    Reads rows from the Google Sheet starting at START_ROW.
    """

    range_name = f"{SHEET_NAME}!A{START_ROW}:Z"

    result = (
        sheets_service.spreadsheets()
        .values()
        .get(
            spreadsheetId=SPREADSHEET_ID,
            range=range_name
        )
        .execute()
    )

    return result.get("values", [])


def group_students_by_squad(rows: List[List[str]]) -> Dict[str, dict]:
    """
    Groups students by squad and also attaches the squad schedule.

    Returns:
    {
        "9": {
            "emails": ["aaron@example.com", "student2@example.com"],
            "schedule": {
                "squad_number": "9",
                "dates": ["6/30", "8/11"],
                "start_time": "4:00pm",
                "end_time": "5:15pm"
            },
            "schedule_text": "Squad 9 Aaron Tuesdays, 6/30 & 8/11 4:00pm-5:15pm EST"
        }
    }
    """

    email_index = column_letter_to_index(EMAIL_COLUMN)
    honors_index = column_letter_to_index(HONORS_COLUMN)
    exemption_index = column_letter_to_index(EXEMPTION_COLUMN)
    math_placement_index = column_letter_to_index(MATH_PLACEMENT_COLUMN)

    max_needed_index = max(
        email_index,
        honors_index,
        exemption_index,
        math_placement_index
    )
    squads = defaultdict(lambda: {
        "emails": [],
        "schedule": None,
        "schedule_text": None,
    })

    for row_number, row in enumerate(rows, start=START_ROW):
        if len(row) <= max_needed_index:
            print(f"Skipping row {row_number}: missing email or math placement")
            continue

        raw_email = row[email_index]
        email = normalize_email(raw_email)
        math_placement = get_math_placement_from_row(row)

        if not email:
            print(f"Skipping row {row_number}: invalid email value: {raw_email}")
            continue
        schedule_text = find_schedule_text(row)

        if not schedule_text:
            print(f"Skipping row {row_number}: no schedule found in columns R through X")
            continue

        parsed_schedule = parse_schedule_text(schedule_text)

        if not parsed_schedule:
            print(f"Skipping row {row_number}: could not parse schedule: {schedule_text}")
            continue

        squad_number = parsed_schedule["squad_number"]

        if email not in squads[squad_number]["emails"]:
            squads[squad_number]["emails"].append(email)

        if squads[squad_number]["schedule"] is None:
            parsed_schedule["math_placement"] = math_placement
            squads[squad_number]["schedule"] = parsed_schedule
            squads[squad_number]["schedule_text"] = schedule_text

    return dict(squads)

ZOOM_LINKS = {
    "calc": "go.rutgers.edu/ss_calc",
    "calc 152+": "go.rutgers.edu/ss_calc",
    "cls": "go.rutgers.edu/ss_calc",
    "alg": "go.rutgers.edu/ss_alg",
    "cma": "go.rutgers.edu/ss_cma",
    "pca": "go.rutgers.edu/ss_pca",
    "clg": "go.rutgers.edu/ss_clg",
    "honors": "go.rutgers.edu/ss_honors",
    "apde": "go.rutgers.edu/ss_apde",
}

def get_zoom_link(math_placement: str) -> str:
    placement = str(math_placement).strip().lower()
    return ZOOM_LINKS.get(placement, "go.rutgers.edu/ss_calc")
# ---------------------------------------------------------
# GOOGLE CALENDAR FUNCTIONS
# ---------------------------------------------------------
def find_existing_calendar_event(
    calendar_service,
    calendar_id: str,
    event_title: str,
    event_start: str,
    event_end: str,
    time_zone: str,
) -> dict | None:
    """
    Finds an existing event with the same title, start time, and end time.

    Returns the existing event dict if found.
    Returns None if no matching event exists.
    """

    event_start_with_tz = add_timezone_offset(event_start, time_zone)
    event_end_with_tz = add_timezone_offset(event_end, time_zone)

    existing_events_result = (
        calendar_service.events()
        .list(
            calendarId=calendar_id,
            timeMin=event_start_with_tz,
            timeMax=event_end_with_tz,
            q=event_title,
            singleEvents=True,
            orderBy="startTime",
        )
        .execute()
    )

    existing_events = existing_events_result.get("items", [])

    for existing_event in existing_events:
        existing_title = existing_event.get("summary", "")
        existing_start = existing_event.get("start", {}).get("dateTime", "")
        existing_end = existing_event.get("end", {}).get("dateTime", "")

        if (
            existing_title == event_title
            and existing_start == event_start_with_tz
            and existing_end == event_end_with_tz
        ):
            return existing_event

    return None

def update_existing_event_attendees(
    calendar_service,
    calendar_id: str,
    existing_event: dict,
    new_emails: List[str],
):
    """
    Adds missing attendees to an existing event without creating a duplicate.
    """

    existing_attendees = existing_event.get("attendees", [])

    existing_emails = {
        attendee.get("email", "").lower()
        for attendee in existing_attendees
        if attendee.get("email")
    }

    attendees_to_add = []

    for email in new_emails:
        clean_email = email.strip()
        if clean_email.lower() not in existing_emails:
            attendees_to_add.append({"email": clean_email})

    if not attendees_to_add:
        print("Existing event already has all attendees.")
        return existing_event

    updated_attendees = existing_attendees + attendees_to_add

    updated_event_body = {
        "attendees": updated_attendees
    }

    updated_event = (
        calendar_service.events()
        .patch(
            calendarId=calendar_id,
            eventId=existing_event["id"],
            body=updated_event_body,
            sendUpdates=SEND_UPDATES
        )
        .execute()
    )

    print(f"Added {len(attendees_to_add)} new attendee(s) to existing event.")

    return updated_event

def create_calendar_events_for_squad(
    calendar_service,
    squad_number: str,
    squad_data: dict,
):
    """
    Creates calendar events for one squad.

    If the schedule has two dates, this creates two events.
    """

    roster_emails = squad_data["emails"]
    emails = combine_attendees(roster_emails)
    schedule = squad_data["schedule"]
    zoom_link = get_zoom_link(schedule["math_placement"])

    created_events = []

    for meeting_index, date_text in enumerate(schedule["dates"], start=1):
        event_start, event_end = build_event_datetimes(
            date_text=date_text,
            start_time_text=schedule["start_time"],
            end_time_text=schedule["end_time"],
        )

        event = {
            "summary": EVENT_TITLE_TEMPLATE.format(
                meeting_number=ordinal(meeting_index),
                squad_number=squad_number,
                leader_name=schedule["leader_name"],
                math_placement=schedule["math_placement"]
            ),
            "location": zoom_link,
            "description": EVENT_DESCRIPTION_TEMPLATE.format(
                squad_number=squad_number,
                leader_name=schedule["leader_name"],
                meeting_number=ordinal(meeting_index),
                zoom_link=zoom_link,
),
            "start": {
                "dateTime": event_start,
                "timeZone": TIME_ZONE,
            },
            "end": {
                "dateTime": event_end,
                "timeZone": TIME_ZONE,
            },
            "attendees": [
                {"email": email}
                for email in emails
            ],
            "reminders": {
                "useDefault": False,
                "overrides": [
                    {"method": "popup", "minutes": 10},
                    {"method": "popup", "minutes": 24*60},
                    {"method": "email", "minutes": 7*24*60},
                ],
            },
        }

        if DRY_RUN:
            print(f"[DRY RUN] Would create calendar invite for Squad {squad_number}")
            print(f"[DRY RUN] Title: {event['summary']}")
            print(f"[DRY RUN] Zoom Link: {zoom_link}")
            print(f"[DRY RUN] Date: {date_text}")
            print(f"[DRY RUN] Start: {event_start} {TIME_ZONE}")
            print(f"[DRY RUN] End: {event_end} {TIME_ZONE}")
            print(f"[DRY RUN] Math Placement: {schedule['math_placement']}")
            print(f"[DRY RUN] Attendees:")
            print(f"[DRY RUN] Description: {event['description']}")


            existing_event = find_existing_calendar_event(
                calendar_service=calendar_service,
                calendar_id=CALENDAR_ID,
                event_title=event["summary"],
                event_start=event_start,
                event_end=event_end,
                time_zone=TIME_ZONE,
            )

            if existing_event:
                existing_attendees = existing_event.get("attendees", [])
                existing_emails = {
                    attendee.get("email", "").lower()
                    for attendee in existing_attendees
                    if attendee.get("email")
                }

                missing_emails = [
                    email
                    for email in emails
                    if email.lower() not in existing_emails
                ]

                print("[DRY RUN] Duplicate check: event already exists")
                print(f"[DRY RUN] Existing attendees: {len(existing_emails)}")
                print(f"[DRY RUN] New attendees to add: {len(missing_emails)}")

                for email in missing_emails:
                    print(f"  + {email}")
            else:
                print("[DRY RUN] Duplicate check: no existing event found")

            for email in emails:
                print(f"  - {email}")

            print()
            continue

        existing_event = find_existing_calendar_event(
            calendar_service=calendar_service,
            calendar_id=CALENDAR_ID,
            event_title=event["summary"],
            event_start=event_start,
            event_end=event_end,
            time_zone=TIME_ZONE,
        )

        if existing_event:
            print(
                f"Found existing Squad {squad_number} {ordinal(meeting_index)} meeting. "
                f"Updating attendees instead of creating duplicate."
            )

            updated_event = update_existing_event_attendees(
                calendar_service=calendar_service,
                calendar_id=CALENDAR_ID,
                existing_event=existing_event,
                new_emails=emails,
            )

            created_events.append(updated_event)
            continue

        created_event = (
            calendar_service.events()
            .insert(
                calendarId=CALENDAR_ID,
                body=event,
                sendUpdates=SEND_UPDATES
            )
            .execute()
        )

        created_events.append(created_event)

    return created_events


# ---------------------------------------------------------
# MAIN PROGRAM
# ---------------------------------------------------------

def main():
    sheets_service, calendar_service = get_google_services()

    rows = read_sheet_rows(sheets_service)

    if not rows:
        print("No rows found in the sheet.")
        return

    squads = group_students_by_squad(rows)

    if not squads:
        print("No valid squad/email/schedule rows found.")
        return

    print("\nSquads found:")
    print("-" * 50)

    for squad_number in sorted(squads, key=lambda x: int(x)):
        schedule = squads[squad_number]["schedule"]

        print(
            f"Squad {squad_number}: "
            f"{len(squads[squad_number]['emails'])} attendee(s), "
            f"{', '.join(schedule['dates'])}, "
            f"{schedule['start_time']}-{schedule['end_time']}, "
            f"{schedule['math_placement']}"
        )

    print("\nCreating calendar events:")
    print("-" * 50)

    for squad_number in sorted(squads, key=lambda x: int(x)):
        created_events = create_calendar_events_for_squad(
            calendar_service=calendar_service,
            squad_number=squad_number,
            squad_data=squads[squad_number],
        )

        if created_events:
            for created_event in created_events:
                print(f"Created calendar invite for Squad {squad_number}")
                print(f"Link: {created_event.get('htmlLink')}")
        else:
            print(f"Dry run complete for Squad {squad_number}")

        print("-" * 50)
if __name__ == "__main__":
    main()