import builtins
import os
import threading
import time
from collections import defaultdict, deque
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import requests
import xlsxwriter
from openpyxl import load_workbook

# ============================================================
# UI HOOKS (log lines, stages, stop button)
# ============================================================

STAGES = [
    "Lead labels",
    "Campaigns",
    "Sent rows",
    "Exclusions",
    "Replies",
    "Bounces",
    "Validation",
    "Excel",
]

# The UI replaces these callbacks before a run.  When the script runs from a
# terminal they fall back to plain printing.
LOG_CALLBACK = None
STAGE_CALLBACK = None
CANCEL_EVENT = threading.Event()


class ReportCancelled(Exception):
    pass


def print(*args, sep=" ", end="\n", **kwargs):  # noqa: A001 - shadows builtin on purpose
    if LOG_CALLBACK is None:
        builtins.print(*args, sep=sep, end=end, **kwargs)
        return
    LOG_CALLBACK(sep.join(str(arg) for arg in args))


def report_stage(index, detail=""):
    if STAGE_CALLBACK is not None:
        STAGE_CALLBACK(index, detail)


def check_cancelled():
    if CANCEL_EVENT.is_set():
        raise ReportCancelled("Report stopped by user.")


def _sleep(seconds):
    # Wakes immediately when Stop is pressed instead of finishing the wait.
    if CANCEL_EVENT.wait(seconds):
        raise ReportCancelled("Report stopped by user.")


# ============================================================
# CONFIGURATION
# ============================================================

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

# Never hardcode the key.  The UI sets it from Streamlit secrets or the
# Settings page; a terminal run reads the INSTANTLY_API_KEY environment variable.
INSTANTLY_API_KEY = os.environ.get("INSTANTLY_API_KEY", "")

BASE_URL = "https://api.instantly.ai/api/v2"

# ------------------------------------------------------------
# REPORT DATE RANGE
# ------------------------------------------------------------

START_DATE = date(2026, 8, 25)

# India timezone without zoneinfo / tzdata
IST = timezone(
    timedelta(
        hours=5,
        minutes=30
    )
)

# Include today in IST; a later run refreshes its partial-day totals.
END_DATE = datetime.now(IST).date()

# ------------------------------------------------------------
# OUTPUT FILE
# ------------------------------------------------------------

OUTPUT_FILE = str(DATA_DIR / "instantly_corrected_report.xlsx")
FIRST_REPORT_DATE = date(2026, 8, 25)
REFRESH_DAYS = 30

# ------------------------------------------------------------
# ALWAYS EXCLUDED CAMPAIGNS
# ------------------------------------------------------------

EXCLUDED_CAMPAIGN_IDS = {
    # Substack_India_BNT_Nurture_Data-WB
    "fe69b9fe-17db-483c-9c79-8382dab71086",

    # India_BNT_Nurture_Part-2-WB
    "34de09f7-3b61-4e07-b487-98548eb6fae1",

    # India_BNT_Nurture_Part-1-WB
    "40e29f3c-f314-4725-90c0-c35069481a9f",

    # USA_BNT_Nurture_ WB
    "6b9e2869-b47e-42b3-b02f-277e026b82b7",

    # Nurture_New_Campaign
    "7932b902-8b4e-4b48-9e7b-224b0bf43dfe",
}

# ------------------------------------------------------------
# ALWAYS EXCLUDED MAILBOXES
# ------------------------------------------------------------

EXCLUDED_MAILBOXES = {
    "rupesh@frugaltestingin.com",
}

# ============================================================
# INSTANTLY INTEREST STATUSES
# ============================================================

# Standard statuses
STANDARD_POSITIVE_STATUSES = {
    1,  # Interested
    2,  # Meeting Booked
    3,  # Meeting Completed
    4,  # Won
}

STANDARD_NEGATIVE_STATUSES = {
    -1,  # Not Interested
    -2,  # Wrong Person
    -3,  # Lost
    -4,  # No Show
}

OOO_STATUS = 0

# ============================================================
# RATE LIMIT
# ============================================================

# /emails allows 20 requests per rolling minute.  Pace actual requests,
# rather than sleeping after every page (including one-page lead lookups).
EMAIL_REQUEST_TIMES = deque()
EMAIL_RATE_LIMIT = 20
EMAIL_RATE_WINDOW_SECONDS = 60.5


def pace_email_request():
    while True:
        now = time.monotonic()
        while (
                EMAIL_REQUEST_TIMES
                and now - EMAIL_REQUEST_TIMES[0] >= EMAIL_RATE_WINDOW_SECONDS
        ):
            EMAIL_REQUEST_TIMES.popleft()
        if len(EMAIL_REQUEST_TIMES) < EMAIL_RATE_LIMIT:
            EMAIL_REQUEST_TIMES.append(now)
            return
        _sleep(
            max(
                0.05,
                EMAIL_RATE_WINDOW_SECONDS - (now - EMAIL_REQUEST_TIMES[0]),
            )
        )


# ============================================================
# REQUEST SESSION
# ============================================================

session = requests.Session()

session.headers.update(
    {
        "Accept":
            "application/json",

        "Content-Type":
            "application/json",
    }
)


# ============================================================
# HTTP HELPER
# ============================================================

def api_request(
        method,
        path,
        params=None,
        json_body=None,
        retries=7
):
    url = BASE_URL + path

    for attempt in range(retries):
        check_cancelled()

        try:
            if path == "/emails":
                pace_email_request()

            response = session.request(
                method=method,
                url=url,
                params=params,
                json=json_body,
                timeout=90,
            )

        except requests.RequestException as exc:

            if attempt == retries - 1:
                raise

            wait = min(
                2 ** attempt,
                30
            )

            print(
                f"Network error: {exc}. "
                f"Retrying in {wait}s..."
            )

            _sleep(wait)

            continue

        # ====================================================
        # RATE LIMIT
        # ====================================================

        if response.status_code == 429:

            retry_after = (
                response.headers.get(
                    "Retry-After"
                )
            )

            try:

                wait = (
                    float(retry_after)
                    if retry_after
                    else min(
                        2 ** attempt,
                        30
                    )
                )

            except ValueError:

                wait = min(
                    2 ** attempt,
                    30
                )

            print(
                f"Rate limited. "
                f"Waiting {wait}s..."
            )

            _sleep(wait)

            continue

        # ====================================================
        # SERVER ERROR
        # ====================================================

        if response.status_code >= 500:

            if attempt == retries - 1:
                response.raise_for_status()

            wait = min(
                2 ** attempt,
                30
            )

            print(
                f"Instantly server error "
                f"{response.status_code}. "
                f"Retrying in {wait}s..."
            )

            _sleep(wait)

            continue

        # ====================================================
        # API ERROR
        # ====================================================

        if not response.ok:
            raise RuntimeError(
                "\n"
                + "=" * 80
                + "\nINSTANTLY API ERROR\n"
                + "=" * 80
                + f"\nMethod: {method}"
                + f"\nURL: {response.url}"
                + f"\nStatus: {response.status_code}"
                + f"\nResponse:\n{response.text}"
                + "\n"
                + "=" * 80
            )

        # ====================================================
        # SUCCESS
        # ====================================================

        if not response.text.strip():
            return None

        return response.json()

    raise RuntimeError(
        f"Request failed after retries: "
        f"{method} {path}"
    )


def api_get(
        path,
        params=None
):
    return api_request(
        "GET",
        path,
        params=params
    )


def api_post(
        path,
        json_body=None
):
    return api_request(
        "POST",
        path,
        json_body=json_body
    )


# ============================================================
# NORMALIZE API RESPONSE
# ============================================================

def normalize_list(data):
    if data is None:
        return []

    if isinstance(
            data,
            list
    ):
        return data

    if isinstance(
            data,
            dict
    ):

        for key in (
                "items",
                "result",
                "data"
        ):

            value = data.get(
                key
            )

            if isinstance(
                    value,
                    list
            ):
                return value

    return []


# ============================================================
# HELPERS
# ============================================================

def safe_int(value):
    try:

        return int(
            value or 0
        )

    except (
            TypeError,
            ValueError
    ):

        return 0


def parse_iso_datetime(value):
    if not value:
        return None

    try:

        return datetime.fromisoformat(
            str(value).replace(
                "Z",
                "+00:00"
            )
        )

    except (
            TypeError,
            ValueError
    ):

        return None


def utc_date_from_timestamp(value):
    dt = parse_iso_datetime(
        value
    )

    if not dt:
        return None

    if dt.tzinfo is None:
        dt = dt.replace(
            tzinfo=timezone.utc
        )

    return (
        dt.astimezone(
            timezone.utc
        ).date()
    )


def full_range_start():
    return (
        f"{START_DATE.isoformat()}"
        f"T00:00:00.000Z"
    )


def full_range_end():
    return (
        f"{END_DATE.isoformat()}"
        f"T23:59:59.999Z"
    )


def exact_day_range(day):
    """
    IMPORTANT:

    Previous code used:

        start = 2026-08-25
        end   = 2026-08-26

    which caused adjacent-day analytics duplication.

    Instantly accepts complete ISO timestamps.

    So one day is now:

        2026-08-25T00:00:00.000Z
        ->
        2026-08-25T23:59:59.999Z
    """

    return (
        f"{day.isoformat()}"
        f"T00:00:00.000Z",

        f"{day.isoformat()}"
        f"T23:59:59.999Z",
    )


def iterate_dates(
        start_date,
        end_date
):
    current = start_date

    while current <= end_date:
        yield current

        current += timedelta(
            days=1
        )


def mailbox_is_excluded(email):
    email = (
            email or ""
    ).strip().lower()

    return email in {
        value.lower()
        for value
        in EXCLUDED_MAILBOXES
    }


# ============================================================
# SEQUENCE PARSER
# ============================================================

def parse_sequence_number(
        step_value
):
    """
    Instantly is zero based.

    Live workspace examples:

        step = "0"
        -> Sequence 1

        step = "3"
        -> Sequence 4

        stepID = "0_3_0"
        -> Sequence 4

    stepID structure:

        sequenceGroup_stepIndex_variant

    The middle number is the email step.
    """

    if step_value is None:
        return None

    text = str(
        step_value
    ).strip()

    if not text:
        return None

    # Already human-readable
    if text.lower().startswith(
            "sequence"
    ):

        digits = "".join(
            ch
            for ch in text
            if ch.isdigit()
        )

        if digits:
            return int(digits)

        return None

    # Instantly format:
    # 0_3_0
    parts = text.split(
        "_"
    )

    if (
            len(parts) >= 2
            and
            parts[1]
                    .lstrip("-")
                    .isdigit()
    ):
        return (
                int(parts[1])
                + 1
        )

    # Analytics step:
    # "0", "1", "2"...
    if (
            text
                    .lstrip("-")
                    .isdigit()
    ):
        return (
                int(text)
                + 1
        )

    # Fallback e.g. step-3
    digits = ""

    for ch in reversed(text):

        if ch.isdigit():

            digits = (
                    ch
                    + digits
            )

        elif digits:

            break

    if digits:
        return (
                int(digits)
                + 1
        )

    return None


# ============================================================
# LEAD LABELS
# ============================================================

def fetch_all_lead_labels():
    labels = []

    cursor = None

    while True:

        params = {
            "limit": 100
        }

        if cursor:
            params[
                "starting_after"
            ] = cursor

        data = api_get(
            "/lead-labels",
            params=params
        )

        items = normalize_list(
            data
        )

        labels.extend(
            items
        )

        cursor = (
            data.get(
                "next_starting_after"
            )
            if isinstance(
                data,
                dict
            )
            else None
        )

        if (
                not cursor
                or not items
        ):
            break

    return labels


def build_status_maps(labels):
    """
    Automatically detects workspace labels.

    In your current workspace this will detect:

        Interested = 52
        Future     = 51

    But they are not hardcoded.
    """

    future_statuses = set()

    custom_positive = set()

    custom_negative = set()

    for label in labels:

        try:

            status = int(
                label.get(
                    "interest_status"
                )
            )

        except (
                TypeError,
                ValueError
        ):

            continue

        name = (
                label.get(
                    "label"
                )
                or ""
        ).strip().lower()

        category = (
                label.get(
                    "interest_status_label"
                )
                or ""
        ).strip().lower()

        # Future gets its own column.
        if "future" in name:
            future_statuses.add(
                status
            )

            continue

        if category == "positive":

            custom_positive.add(
                status
            )


        elif category == "negative":

            custom_negative.add(
                status
            )

    return (
        future_statuses,
        custom_positive,
        custom_negative
    )


# ============================================================
# PERIOD CAMPAIGN ANALYTICS
# ============================================================

def fetch_campaigns_with_activity():
    data = api_get(
        "/campaigns/analytics",
        params={
            "start_date":
                full_range_start(),

            "end_date":
                full_range_end(),

            "exclude_total_leads_count":
                "true",
        }
    )

    campaigns = {}

    for item in normalize_list(
            data
    ):

        campaign_id = (
            item.get(
                "campaign_id"
            )
        )

        if not campaign_id:
            continue

        # Permanent campaign exclusion.
        if (
                campaign_id
                in EXCLUDED_CAMPAIGN_IDS
        ):
            continue

        activity = (

                safe_int(
                    item.get(
                        "emails_sent_count"
                    )
                )

                +

                safe_int(
                    item.get(
                        "reply_count"
                    )
                )

                +

                safe_int(
                    item.get(
                        "reply_count_automatic"
                    )
                )

                +

                safe_int(
                    item.get(
                        "bounced_count"
                    )
                )
        )

        if activity <= 0:
            continue

        campaigns[
            campaign_id
        ] = {

            "campaign_id":
                campaign_id,

            "campaign_name":
                (
                        item.get(
                            "campaign_name"
                        )
                        or campaign_id
                ),

            "analytics_sent":
                safe_int(
                    item.get(
                        "emails_sent_count"
                    )
                ),

            "analytics_replies":
                (
                        safe_int(item.get("reply_count_unique"))
                        + safe_int(item.get("reply_count_automatic_unique"))
                ),

            "analytics_ooo":
                safe_int(
                    item.get(
                        "reply_count_automatic_unique"
                    )
                ),

            "analytics_bounces":
                safe_int(
                    item.get(
                        "bounced_count"
                    )
                ),
        }

    return campaigns


# ============================================================
# DAILY CAMPAIGN BOUNCE TOTALS
# ============================================================

def fetch_daily_campaign_bounces():
    """Return Instantly's authoritative bounce total per campaign and day.

    The bounced-lead listing is a current-state view, so it can omit older
    bounce records.  A period-level reconciliation cannot safely choose a
    date: assigning its difference to the newest campaign row makes old
    bounces appear on a recent date.  Querying campaign analytics one exact
    UTC day at a time preserves the date on which Instantly counted each
    bounce.
    """

    daily_bounces = {}

    for day in iterate_dates(START_DATE, END_DATE):
        start_ts, end_ts = exact_day_range(day)

        data = api_get(
            "/campaigns/analytics",
            params={
                "start_date": start_ts,
                "end_date": end_ts,
                "exclude_total_leads_count": "true",
            },
        )

        for item in normalize_list(data):
            campaign_id = item.get("campaign_id")

            if (
                    not campaign_id
                    or campaign_id in EXCLUDED_CAMPAIGN_IDS
            ):
                continue

            bounced = safe_int(item.get("bounced_count"))

            if bounced > 0:
                daily_bounces[(campaign_id, day)] = bounced

    return daily_bounces


# ============================================================
# DAILY CAMPAIGN ANALYTICS
# ============================================================

def fetch_daily_campaign_analytics(
        campaign_id
):
    data = api_get(
        "/campaigns/analytics/daily",
        params={

            "campaign_id":
                campaign_id,

            "start_date":
                full_range_start(),

            "end_date":
                full_range_end(),
        }
    )

    return normalize_list(
        data
    )


# ============================================================
# DAILY SEQUENCE
# ============================================================

def fetch_sequence_for_exact_day(
        campaign_id,
        day
):
    start_ts, end_ts = (
        exact_day_range(
            day
        )
    )

    data = api_get(
        "/campaigns/analytics/steps",
        params={

            "campaign_id":
                campaign_id,

            "start_date":
                start_ts,

            "end_date":
                end_ts,
        }
    )

    sequences = defaultdict(int)

    for item in normalize_list(
            data
    ):

        sent = safe_int(
            item.get(
                "sent"
            )
        )

        if sent <= 0:
            continue

        sequence_number = (
            parse_sequence_number(
                item.get(
                    "step"
                )
            )
        )

        if (
                sequence_number
                is not None
        ):
            sequences[sequence_number] += sent

    return dict(sequences)


# ============================================================
# BUILD SENT ROWS
# ============================================================

def build_sent_rows(
        campaigns
):
    rows = {}

    campaign_items = list(
        campaigns.items()
    )

    for index, (
            campaign_id,
            meta
    ) in enumerate(
        campaign_items,
        start=1
    ):

        print(
            f"[{index}/"
            f"{len(campaign_items)}] "
            f"Daily analytics: "
            f"{meta['campaign_name']}"
        )

        daily = (
            fetch_daily_campaign_analytics(
                campaign_id
            )
        )

        for entry in daily:

            date_text = (
                entry.get(
                    "date"
                )
            )

            try:

                day = (
                    date.fromisoformat(
                        date_text
                    )
                )

            except (
                    TypeError,
                    ValueError
            ):

                continue

            if not (
                    START_DATE
                    <= day
                    <= END_DATE
            ):
                continue

            sent = safe_int(
                entry.get(
                    "sent"
                )
            )

            unique_replies = safe_int(
                entry.get(
                    "unique_replies"
                )
            )

            unique_ooo = safe_int(
                entry.get(
                    "unique_replies_automatic"
                )
            )

            if sent <= 0 and unique_replies <= 0 and unique_ooo <= 0:
                continue

            step_counts = (
                fetch_sequence_for_exact_day(campaign_id, day)
                if sent > 0 else {}
            )
            step_sent_total = sum(step_counts.values())

            if step_sent_total > sent:
                # Instantly's daily and step endpoints are separate live
                # snapshots.  On the current day, a send can occur after the
                # daily request but before the step request.  Refresh both
                # once before deciding that the data is inconsistent.
                refreshed_entry = next(
                    (
                        item
                        for item in fetch_daily_campaign_analytics(campaign_id)
                        if item.get("date") == day.isoformat()
                    ),
                    None,
                )

                if refreshed_entry is not None:
                    sent = safe_int(refreshed_entry.get("sent"))
                    unique_replies = safe_int(
                        refreshed_entry.get("unique_replies")
                    )
                    unique_ooo = safe_int(
                        refreshed_entry.get("unique_replies_automatic")
                    )

                step_counts = fetch_sequence_for_exact_day(campaign_id, day)
                step_sent_total = sum(step_counts.values())

                if step_sent_total > sent:
                    if day == END_DATE:
                        # The step response is the newer snapshot because it
                        # already contains every send counted by the daily
                        # response plus the newly completed send(s).
                        print(
                            "  Live-day analytics changed during fetch: "
                            f"{day} daily={sent}, steps={step_sent_total}. "
                            "Using the newer step total."
                        )
                        sent = step_sent_total
                    else:
                        raise RuntimeError(
                            f"Step sent counts exceed daily sent count "
                            f"after refresh: {meta['campaign_name']} {day} "
                            f"({step_sent_total} > {sent})"
                        )
            allocated_sent = 0

            for step_number, step_sent in sorted(step_counts.items()):
                if step_sent <= 0:
                    continue
                allocated_sent += step_sent
                sequence = f"Sequence {step_number}"
                rows[(campaign_id, day, sequence)] = {
                    "date": day,
                    "campaign_id": campaign_id,
                    "campaign": meta["campaign_name"],
                    "sequence": sequence,
                    "sent": step_sent,
                    "bounced": 0,
                    "replies": 0,
                    "positive": 0,
                    "negative": 0,
                    "future": 0,
                    "ooo": 0,
                    "excluded_sent": 0,
                }

            if allocated_sent != sent:
                # Preserve the authoritative daily sent count, but do not
                # pretend that an unexplained step has a known sequence.
                sequence = "Unattributed sequence"
                rows[(campaign_id, day, sequence)] = {
                    "date": day,
                    "campaign_id": campaign_id,
                    "campaign": meta["campaign_name"],
                    "sequence": sequence,
                    "sent": sent - allocated_sent,
                    "bounced": 0,
                    "replies": 0,
                    "positive": 0,
                    "negative": 0,
                    "future": 0,
                    "ooo": 0,
                    "excluded_sent": 0,
                }

            if unique_replies or unique_ooo:
                # These are received-day source counts.  Later, each matched
                # lead reply moves from this holding row to its sent step.
                sequence = "Unattributed reply activity"
                rows[(campaign_id, day, sequence)] = {
                    "date": day,
                    "campaign_id": campaign_id,
                    "campaign": meta["campaign_name"],
                    "sequence": sequence,
                    "sent": 0,
                    "bounced": 0,
                    "replies": unique_replies + unique_ooo,
                    "positive": 0,
                    "negative": 0,
                    "future": 0,
                    "ooo": unique_ooo,
                    "excluded_sent": 0,
                }

    # A received reply alone does not put an old campaign in the send-date
    # report. Campaigns launched earlier still qualify if they sent here.
    campaigns_with_sends = {
        row["campaign_id"] for row in rows.values() if row["sent"] > 0
    }
    for campaign_id in list(campaigns):
        if campaign_id not in campaigns_with_sends:
            del campaigns[campaign_id]
    return {
        key: row for key, row in rows.items()
        if row["campaign_id"] in campaigns_with_sends
    }


# ============================================================
# FETCH EMAIL EVENTS
# ============================================================

def fetch_email_events(
        email_type,
        eaccount=None
):
    """
    email_type:
        sent
        received

    We use this for exact mailbox filtering and replies.
    """

    all_items = []

    cursor = None

    page = 0

    next_day = (
            END_DATE
            + timedelta(
        days=1
    )
    )

    max_timestamp = (
        f"{next_day.isoformat()}"
        f"T00:00:00.000Z"
    )

    while True:

        page += 1

        params = {

            "limit":
                100,

            "email_type":
                email_type,

            "min_timestamp_created":
                full_range_start(),

            "max_timestamp_created":
                max_timestamp,

            "sort_order":
                "asc",
        }

        if eaccount:
            params[
                "eaccount"
            ] = eaccount

        if cursor:
            params[
                "starting_after"
            ] = cursor

        data = api_get(
            "/emails",
            params=params
        )

        items = normalize_list(
            data
        )

        all_items.extend(
            items
        )

        print(
            f"  {email_type} page "
            f"{page}: "
            f"{len(items)} rows "
            f"(total "
            f"{len(all_items)})"
        )

        cursor = (
            data.get(
                "next_starting_after"
            )
            if isinstance(
                data,
                dict
            )
            else None
        )

        if (
                not cursor
                or len(items) < params["limit"]
        ):
            break

    return all_items


# ============================================================
# EXCLUDE RUPESH MAILBOX FROM SENT
# ============================================================

def apply_excluded_mailbox_sends(
        sent_rows,
        exclusion_audit
):
    for mailbox in sorted(
            EXCLUDED_MAILBOXES
    ):

        print(
            "Checking excluded "
            f"outbound mailbox: "
            f"{mailbox}"
        )

        events = (
            fetch_email_events(
                "sent",
                eaccount=mailbox
            )
        )

        seen = set()

        for email in events:

            event_id = (
                    email.get(
                        "id"
                    )
                    or
                    email.get(
                        "message_id"
                    )
            )

            if (
                    event_id
                    and event_id in seen
            ):
                continue

            if event_id:
                seen.add(
                    event_id
                )

            campaign_id = (
                email.get(
                    "campaign_id"
                )
            )

            if not campaign_id:
                continue

            if (
                    campaign_id
                    in EXCLUDED_CAMPAIGN_IDS
            ):
                continue

            day = (
                utc_date_from_timestamp(

                    email.get(
                        "timestamp_email"
                    )

                    or

                    email.get(
                        "timestamp_created"
                    )
                )
            )

            if not day:
                continue

            if not (
                    START_DATE
                    <= day
                    <= END_DATE
            ):
                continue

            sequence_number = parse_sequence_number(email.get("step"))
            sequence = (
                f"Sequence {sequence_number}"
                if sequence_number is not None
                else "Unattributed sequence"
            )
            row = sent_rows.get((campaign_id, day, sequence))

            if row is None or row["sent"] <= 0:
                candidates = [
                    item for item in sent_rows.values()
                    if item["campaign_id"] == campaign_id
                       and item["date"] == day
                       and item["sent"] > 0
                ]
                row = candidates[0] if len(candidates) == 1 else None

            if row and row["sent"] > 0:
                row[
                    "sent"
                ] -= 1

                row["excluded_sent"] += 1

                exclusion_audit.append(
                    {

                        "type":
                            "Excluded outbound send",

                        "date":
                            day,

                        "campaign":
                            row[
                                "campaign"
                            ],

                        "mailbox":
                            mailbox,

                        "detail":
                            (
                                    email.get(
                                        "lead"
                                    )
                                    or
                                    email.get(
                                        "to_address_email_list"
                                    )
                                    or ""
                            ),
                    }
                )

    # Remove rows that now have zero sends
    empty_keys = [

        key

        for key, row
        in sent_rows.items()

        if (
                row["sent"] <= 0
                and row["replies"] <= 0
                and row["ooo"] <= 0
        )
    ]

    for key in empty_keys:
        del sent_rows[
            key
        ]


# ============================================================
# REPLY CLASSIFICATION
# ============================================================

def classify_reply(
        email,
        future_statuses,
        custom_positive,
        custom_negative
):
    try:

        status = (
            int(
                email.get(
                    "i_status"
                )
            )
            if (
                    email.get(
                        "i_status"
                    )
                    is not None
            )
            else None
        )

    except (
            TypeError,
            ValueError
    ):

        status = None

    is_auto_reply = (
            safe_int(
                email.get(
                    "is_auto_reply"
                )
            )
            == 1
    )

    # OOO
    if (
            is_auto_reply
            or status == OOO_STATUS
    ):
        return "ooo"

    # Future gets separate column.
    if (
            status
            in future_statuses
    ):
        return "future"

    # Positive
    if (
            status
            in STANDARD_POSITIVE_STATUSES
            or
            status
            in custom_positive
    ):
        return "positive"

    # Negative
    if (
            status
            in STANDARD_NEGATIVE_STATUSES
            or
            status
            in custom_negative
    ):
        return "negative"

    # Regular reply with no classification.
    return None


# ============================================================
# FIND PREVIOUS SENT ROW
# ============================================================

def latest_previous_row(
        sent_rows,
        campaign_id,
        event_date
):
    candidates = [

        key

        for key
        in sent_rows

        if (
                key[0]
                == campaign_id

                and

                key[1]
                < event_date

                and

                sent_rows[
                    key
                ]["sent"]
                > 0
        )
    ]

    if not candidates:
        return None

    latest_key = max(
        candidates,
        key=lambda value:
        value[1]
    )

    return sent_rows[
        latest_key
    ]


def target_row_for_event(
        sent_rows,
        campaign_id,
        event_date
):
    same_day = [
        row for row in sent_rows.values()
        if row["campaign_id"] == campaign_id
           and row["date"] == event_date
           and row["sent"] > 0
    ]

    if same_day:
        return (
            max(same_day, key=lambda row: row["sequence"]),
            False,
        )

    # Otherwise move it to latest previous
    # sequence row with sent > 0.
    previous = (
        latest_previous_row(
            sent_rows,
            campaign_id,
            event_date
        )
    )

    return (
        previous,
        True
    )


def latest_sent_row_for_fallback(sent_rows, campaign_id, event_date):
    """Best available campaign-level fallback, not a verified lead match."""
    candidates = [
        row for row in sent_rows.values()
        if row["campaign_id"] == campaign_id
           and row["date"] <= event_date
           and row["sent"] > 0
    ]
    if not candidates:
        return None
    return max(
        candidates,
        key=lambda row: (
            row["date"],
            parse_sequence_number(row["sequence"]) or -1,
        ),
    )


# ============================================================
# APPLY RECEIVED REPLIES
# ============================================================

def fetch_sent_history_for_reply(campaign_id, lead_email):
    """Fetch only this lead's outbound campaign messages, not all sends."""
    result = []
    cursor = None
    seen_cursors = set()

    while True:
        params = {
            "campaign_id": campaign_id,
            "search": lead_email,
            "email_type": "sent",
            "limit": 100,
        }
        if cursor:
            params["starting_after"] = cursor

        data = api_get("/emails", params=params)
        items = normalize_list(data)
        for item in items:
            if str(item.get("lead") or "").strip().lower() == lead_email:
                result.append({
                    "timestamp_email": item.get("timestamp_email"),
                    "timestamp_created": item.get("timestamp_created"),
                    "step": item.get("step"),
                    "thread_id": item.get("thread_id"),
                    "eaccount": item.get("eaccount"),
                })

        cursor = data.get("next_starting_after") if isinstance(data, dict) else None
        if not cursor or len(items) < params["limit"]:
            break
        if cursor in seen_cursors:
            raise RuntimeError(
                "Instantly repeated an /emails pagination cursor while "
                "loading outbound history for a reply lead."
            )
        seen_cursors.add(cursor)
    return result


def sent_row_for_reply(sent_rows, email, sent_history):
    campaign_id = email.get("campaign_id")
    reply_time = parse_iso_datetime(
        email.get("timestamp_email") or email.get("timestamp_created")
    )
    if reply_time is None:
        return None
    if reply_time.tzinfo is None:
        reply_time = reply_time.replace(tzinfo=timezone.utc)

    reply_step = parse_sequence_number(email.get("step"))
    thread_id = email.get("thread_id")
    candidates = []

    for outbound in sent_history:
        if mailbox_is_excluded(outbound.get("eaccount")):
            continue
        sent_time = parse_iso_datetime(
            outbound.get("timestamp_email")
            or outbound.get("timestamp_created")
        )
        if sent_time is None:
            continue
        if sent_time.tzinfo is None:
            sent_time = sent_time.replace(tzinfo=timezone.utc)
        if sent_time > reply_time:
            continue

        sent_day = sent_time.astimezone(timezone.utc).date()
        if not (START_DATE <= sent_day <= END_DATE):
            continue

        sent_step = parse_sequence_number(outbound.get("step"))
        sequence = (
            f"Sequence {sent_step}"
            if sent_step is not None
            else "Unattributed sequence"
        )
        row = sent_rows.get((campaign_id, sent_day, sequence))
        if row is None or row["sent"] <= 0:
            continue

        same_thread = bool(thread_id and outbound.get("thread_id") == thread_id)
        same_step = bool(reply_step is not None and sent_step == reply_step)
        candidates.append((same_thread, same_step, sent_time, row))

    if not candidates:
        return None

    # A matching thread is stronger evidence than campaign/lead alone.
    # Within the thread, prefer the step named on the received message.
    return max(candidates, key=lambda item: item[:3])[3]


def apply_received_replies(
        sent_rows,
        campaigns,
        future_statuses,
        custom_positive,
        custom_negative,
        late_audit,
        exclusion_audit,
):
    """Move each unique reply to the actual outbound step that prompted it.

    Instantly daily unique analytics own the counts.  Unibox messages supply
    lead/thread/step evidence for exact attribution.  When that evidence is
    unavailable, use the latest earlier campaign send and audit the inference.
    """
    emails = fetch_email_events("received")
    emails.sort(
        key=lambda item: (
            item.get("timestamp_email") or item.get("timestamp_created") or "",
            item.get("id") or "",
        )
    )
    # One counted response per campaign lead, regardless of whether later
    # messages change from OOO to human (or the reverse).
    seen = {}
    sent_history_cache = {}
    started_at = time.monotonic()

    for index, email in enumerate(emails, start=1):
        if index == 1 or index % 10 == 0 or index == len(emails):
            elapsed = time.monotonic() - started_at
            print(
                f"  Attributing received record {index}/{len(emails)}; "
                f"outbound lookups {len(sent_history_cache)}; "
                f"elapsed {elapsed / 60:.1f} min",
                flush=True,
            )
        campaign_id = email.get("campaign_id")
        if campaign_id not in campaigns:
            continue

        source_day = utc_date_from_timestamp(
            email.get("timestamp_email") or email.get("timestamp_created")
        )
        if source_day is None or not (START_DATE <= source_day <= END_DATE):
            continue

        eaccount = str(email.get("eaccount") or "").strip().lower()
        if mailbox_is_excluded(eaccount):
            exclusion_audit.append({
                "type": "Excluded received copy",
                "date": source_day,
                "campaign": campaigns[campaign_id]["campaign_name"],
                "mailbox": eaccount,
                "detail": email.get("from_address_email") or email.get("lead") or "",
            })
            continue

        lead_key = str(
            email.get("lead") or email.get("from_address_email") or ""
        ).strip().lower()
        if not lead_key:
            continue

        classification = classify_reply(
            email,
            future_statuses,
            custom_positive,
            custom_negative,
        )
        kind = "ooo" if classification == "ooo" else "human"
        logical_key = (campaign_id, lead_key)

        source = sent_rows.get(
            (campaign_id, source_day, "Unattributed reply activity")
        )
        if source is None:
            continue
        remaining = (
            source["ooo"]
            if kind == "ooo"
            else source["replies"] - source["ooo"]
        )
        if remaining <= 0:
            continue

        if logical_key in seen:
            # The daily analytics separately counts first human and first
            # automatic replies.  If both belong to one lead, remove the
            # second category so the report still counts that lead once.
            if seen[logical_key] != kind:
                source["replies"] -= 1
                if kind == "ooo":
                    source["ooo"] -= 1
                late_audit.append({
                    "event_type": "Duplicate lead reply",
                    "event_date": source_day,
                    "campaign": campaigns[campaign_id]["campaign_name"],
                    "count": -1,
                    "target_date": None,
                    "target_sequence": "",
                    "status": "SECOND REPLY TYPE FOR SAME CAMPAIGN LEAD; NOT COUNTED",
                })
            continue

        seen[logical_key] = kind

        cache_key = (campaign_id, lead_key)
        if cache_key not in sent_history_cache:
            sent_history_cache[cache_key] = fetch_sent_history_for_reply(
                campaign_id, lead_key
            )
        target = sent_row_for_reply(
            sent_rows,
            email,
            sent_history_cache[cache_key],
        )

        inferred = target is None
        if inferred:
            target = latest_sent_row_for_fallback(
                sent_rows, campaign_id, source_day
            )

        if target is None:
            late_audit.append({
                "event_type": "Unattributed OOO" if kind == "ooo" else "Unattributed reply",
                "event_date": source_day,
                "campaign": campaigns[campaign_id]["campaign_name"],
                "count": 1,
                "target_date": None,
                "target_sequence": "",
                "status": "NO EARLIER CAMPAIGN SEND IN REPORT RANGE",
            })
            continue

        source["replies"] -= 1
        target["replies"] += 1
        if kind == "ooo":
            source["ooo"] -= 1
            target["ooo"] += 1
        elif classification in ("positive", "negative", "future"):
            target[classification] += 1

        if inferred or target["date"] != source_day:
            late_audit.append({
                "event_type": "OOO" if kind == "ooo" else "Reply",
                "event_date": source_day,
                "campaign": target["campaign"],
                "count": 1,
                "target_date": target["date"],
                "target_sequence": target["sequence"],
                "status": (
                    "INFERRED LATEST CAMPAIGN SEND; LEAD STEP NOT VERIFIED"
                    if inferred else
                    "MATCHED TO LEAD'S OUTBOUND THREAD AND STEP"
                ),
            })

    # Analytics may contain a counted unique reply without a corresponding
    # Unibox record.  Move the remaining aggregate count to the latest sent
    # sequence, but keep the inferred placement visible in the audit.
    for key in list(sent_rows):
        source = sent_rows[key]
        if source["sequence"] != "Unattributed reply activity":
            continue
        if source["replies"] <= 0:
            continue
        target = latest_sent_row_for_fallback(
            sent_rows, source["campaign_id"], source["date"]
        )
        if target is None:
            continue
        count = source["replies"]
        ooo_count = source["ooo"]
        target["replies"] += count
        target["ooo"] += ooo_count
        source["replies"] = 0
        source["ooo"] = 0
        late_audit.append({
            "event_type": "Reply fallback",
            "event_date": source["date"],
            "campaign": source["campaign"],
            "count": count,
            "target_date": target["date"],
            "target_sequence": target["sequence"],
            "status": "INFERRED LATEST CAMPAIGN SEND; INDIVIDUAL LEAD NOT VERIFIED",
        })

    # Remove empty received-day holding rows only after all movements.
    for key in list(sent_rows):
        row = sent_rows[key]
        if (
                row["sequence"] == "Unattributed reply activity"
                and row["sent"] == 0
                and row["replies"] == 0
                and row["ooo"] == 0
        ):
            del sent_rows[key]


# ============================================================
# BOUNCED LEADS
# ============================================================

def fetch_bounced_leads(
        campaign_id
):
    all_items = []

    cursor = None

    while True:

        payload = {

            "campaign":
                campaign_id,

            "filter":
                "FILTER_VAL_BOUNCED",

            "limit":
                100,
        }

        if cursor:
            payload[
                "starting_after"
            ] = cursor

        data = api_post(
            "/leads/list",
            json_body=payload
        )

        items = normalize_list(
            data
        )

        all_items.extend(
            items
        )

        cursor = (
            data.get(
                "next_starting_after"
            )
            if isinstance(
                data,
                dict
            )
            else None
        )

        if (
                not cursor
                or not items
        ):
            break

    return all_items


# ============================================================
# GET BOUNCE LAST STEP
# ============================================================

def get_lead_last_step(
        lead
):
    summary = (
            lead.get(
                "status_summary"
            )
            or {}
    )

    last_step = (
            summary.get(
                "lastStep"
            )
            or {}
    )

    from_mailbox = (

            last_step.get(
                "from"
            )

            or

            lead.get(
                "last_step_from"
            )

            or ""
    )

    step_id = (

            last_step.get(
                "stepID"
            )

            or

            lead.get(
                "last_step_id"
            )

            or ""
    )

    timestamp = (

            last_step.get(
                "timestamp_executed"
            )

            or

            lead.get(
                "last_step_timestamp_executed"
            )

            or

            lead.get(
                "timestamp_last_contact"
            )

            or

            lead.get(
                "timestamp_updated"
            )
    )

    return (
        from_mailbox,
        step_id,
        timestamp
    )


# ============================================================
# APPLY BOUNCES
# ============================================================

def apply_bounces(
        sent_rows,
        campaigns,
        late_audit,
        exclusion_audit
):
    daily_bounce_totals = fetch_daily_campaign_bounces()

    campaign_items = list(
        campaigns.items()
    )

    for index, (
            campaign_id,
            meta
    ) in enumerate(
        campaign_items,
        start=1
    ):

        print(
            f"[{index}/"
            f"{len(campaign_items)}] "
            f"Bounced leads: "
            f"{meta['campaign_name']}"
        )

        bounced_leads = (
            fetch_bounced_leads(
                campaign_id
            )
        )

        seen_leads = set()
        applied_targets_by_event_day = defaultdict(list)
        excluded_bounces_by_event_day = defaultdict(int)

        for lead in bounced_leads:

            lead_id = (
                    lead.get(
                        "id"
                    )
                    or
                    lead.get(
                        "email"
                    )
            )

            if (
                    lead_id
                    and
                    lead_id in seen_leads
            ):
                continue

            if lead_id:
                seen_leads.add(
                    lead_id
                )

            (
                from_mailbox,
                step_id,
                timestamp
            ) = get_lead_last_step(
                lead
            )

            # ------------------------------------------------
            # EXCLUDE BOUNCES FROM RUPESH MAILBOX
            # ------------------------------------------------

            if mailbox_is_excluded(
                    from_mailbox
            ):

                excluded_day = utc_date_from_timestamp(timestamp)

                if excluded_day:
                    excluded_bounces_by_event_day[excluded_day] += 1

                exclusion_audit.append(
                    {

                        "type":
                            "Excluded bounce",

                        "date":
                            utc_date_from_timestamp(
                                timestamp
                            ),

                        "campaign":
                            meta[
                                "campaign_name"
                            ],

                        "mailbox":
                            from_mailbox,

                        "detail":
                            (
                                    lead.get(
                                        "email"
                                    )
                                    or ""
                            ),
                    }
                )

                continue

            event_day = (
                utc_date_from_timestamp(
                    timestamp
                )
            )

            if not event_day:
                continue

            if not (
                    START_DATE
                    <= event_day
                    <= END_DATE
            ):
                continue

            target, was_late = (
                target_row_for_event(
                    sent_rows,
                    campaign_id,
                    event_day
                )
            )

            if target is None:
                late_audit.append(
                    {

                        "event_type":
                            "Bounce",

                        "event_date":
                            event_day,

                        "campaign":
                            meta[
                                "campaign_name"
                            ],

                        "count":
                            1,

                        "target_date":
                            None,

                        "target_sequence":
                            "",

                        "status":
                            (
                                "NO PREVIOUS SENT "
                                "ROW IN REPORT RANGE"
                            ),
                    }
                )

                continue

            target[
                "bounced"
            ] += 1

            applied_targets_by_event_day[event_day].append(target)

            if was_late:
                late_audit.append(
                    {

                        "event_type":
                            "Bounce",

                        "event_date":
                            event_day,

                        "campaign":
                            target[
                                "campaign"
                            ],

                        "count":
                            1,

                        "target_date":
                            target[
                                "date"
                            ],

                        "target_sequence":
                            target[
                                "sequence"
                            ],

                        "status":
                            (
                                "MOVED TO LAST "
                                "SENT ROW"
                            ),
                    }
                )

        # Reconcile separately for every event day.  Never put an undated
        # period difference on the campaign's newest row.
        event_days = {
            day
            for (daily_campaign_id, day), count in daily_bounce_totals.items()
            if daily_campaign_id == campaign_id and count > 0
        }
        event_days.update(applied_targets_by_event_day)

        for event_day in sorted(event_days):
            authoritative_bounces = max(
                0,
                daily_bounce_totals.get((campaign_id, event_day), 0)
                - excluded_bounces_by_event_day.get(event_day, 0),
            )
            applied_targets = applied_targets_by_event_day.get(event_day, [])
            bounce_adjustment = authoritative_bounces - len(applied_targets)

            if bounce_adjustment > 0:
                target, was_late = target_row_for_event(
                    sent_rows,
                    campaign_id,
                    event_day,
                )

                if target is not None:
                    target["bounced"] += bounce_adjustment

                    late_audit.append(
                        {
                            "event_type": "Bounce reconciliation",
                            "event_date": event_day,
                            "campaign": meta["campaign_name"],
                            "count": bounce_adjustment,
                            "target_date": target["date"],
                            "target_sequence": target["sequence"],
                            "status": (
                                    "DAILY ANALYTICS RECONCILIATION; "
                                    + (
                                        "MOVED TO LAST SENT ROW"
                                        if was_late
                                        else "MATCHED TO EVENT-DATE SENT ROW"
                                    )
                            ),
                        }
                    )
                else:
                    late_audit.append(
                        {
                            "event_type": "Unattributed bounce",
                            "event_date": event_day,
                            "campaign": meta["campaign_name"],
                            "count": bounce_adjustment,
                            "target_date": None,
                            "target_sequence": "",
                            "status": (
                                "NO PREVIOUS SENT ROW IN REPORT RANGE; "
                                "NOT ADDED TO REPORT"
                            ),
                        }
                    )

            elif bounce_adjustment < 0:
                remaining = -bounce_adjustment

                # Remove only records that were attributed from this same
                # event day.  This prevents a later day's reconciliation from
                # changing a valid historical date.
                for target in reversed(applied_targets):
                    if remaining == 0:
                        break
                    if target["bounced"] > 0:
                        target["bounced"] -= 1
                        remaining -= 1

                late_audit.append(
                    {
                        "event_type": "Bounce reconciliation",
                        "event_date": event_day,
                        "campaign": meta["campaign_name"],
                        "count": bounce_adjustment,
                        "target_date": None,
                        "target_sequence": "",
                        "status": (
                            "REMOVED DUPLICATE BOUNCES FROM THE SAME "
                            "EVENT DAY TO MATCH DAILY ANALYTICS"
                        ),
                    }
                )


# ============================================================
# DAILY AVG BOUNCE RATE
# ============================================================

def build_daily_bounce_rates(
        sent_rows
):
    grouped = defaultdict(
        lambda: {
            "sent": 0,
            "bounced": 0,
        }
    )

    for row in (
            sent_rows.values()
    ):
        grouped[
            row["date"]
        ][
            "sent"
        ] += row[
            "sent"
        ]

        grouped[
            row["date"]
        ][
            "bounced"
        ] += row[
            "bounced"
        ]

    result = {}

    first_day = min((row["date"] for row in sent_rows.values()), default=START_DATE)
    for day in iterate_dates(
            min(first_day, START_DATE),
            END_DATE
    ):
        sent = (
            grouped[
                day
            ][
                "sent"
            ]
        )

        bounced = (
            grouped[
                day
            ][
                "bounced"
            ]
        )

        result[
            day
        ] = (
            bounced / sent
            if sent > 0
            else 0
        )

    return result


# ============================================================
# VALIDATE REPORT
# ============================================================

def validate_rows(
        sent_rows
):
    problems = []

    for row in (
            sent_rows.values()
    ):

        if (
                row[
                    "sent"
                ]
                < 0
        ):
            problems.append(
                f"Negative sent: "
                f"{row['campaign']} "
                f"{row['date']}"
            )

        if (
                row[
                    "bounced"
                ]
                < 0
        ):
            problems.append(
                f"Negative bounce: "
                f"{row['campaign']} "
                f"{row['date']}"
            )

        if (
                row[
                    "replies"
                ]
                < 0
        ):
            problems.append(
                f"Negative reply: "
                f"{row['campaign']} "
                f"{row['date']}"
            )

    if problems:
        raise RuntimeError(
            "\n".join(
                problems
            )
        )


# ============================================================
# VALIDATION TAB DATA
# ============================================================

def build_validation_rows(
        sent_rows,
        campaigns
):
    computed = defaultdict(
        lambda: {

            "sent":
                0,

            "bounced":
                0,

            "replies":
                0,

            "ooo":
                0,

            "excluded_sent":
                0,
        }
    )

    for row in (
            sent_rows.values()
    ):
        bucket = (
            computed[
                row[
                    "campaign_id"
                ]
            ]
        )

        bucket[
            "sent"
        ] += row[
            "sent"
        ]

        bucket[
            "bounced"
        ] += row[
            "bounced"
        ]

        bucket[
            "replies"
        ] += row[
            "replies"
        ]

        bucket[
            "ooo"
        ] += row[
            "ooo"
        ]

        bucket["excluded_sent"] += row.get(
            "excluded_sent",
            0,
        )

    output = []

    for (
            campaign_id,
            meta
    ) in campaigns.items():
        calc = (
            computed[
                campaign_id
            ]
        )

        output.append(
            {

                "campaign":
                    meta[
                        "campaign_name"
                    ],

                "campaign_id":
                    campaign_id,

                "api_sent":
                    max(
                        0,
                        meta["analytics_sent"]
                        - calc["excluded_sent"],
                    ),

                "calc_sent":
                    calc[
                        "sent"
                    ],

                "sent_diff":
                    (
                            calc[
                                "sent"
                            ]
                            -
                            max(
                                0,
                                meta["analytics_sent"]
                                - calc["excluded_sent"],
                            )
                    ),

                "api_bounced":
                    meta[
                        "analytics_bounces"
                    ],

                "calc_bounced":
                    calc[
                        "bounced"
                    ],

                "bounce_diff":
                    (
                            calc[
                                "bounced"
                            ]
                            -
                            meta[
                                "analytics_bounces"
                            ]
                    ),

                "api_replies":
                    meta[
                        "analytics_replies"
                    ],

                "calc_replies":
                    calc[
                        "replies"
                    ],

                "api_ooo":
                    meta[
                        "analytics_ooo"
                    ],

                "calc_ooo":
                    calc[
                        "ooo"
                    ],
            }
        )

    return output


# ============================================================
# CREATE EXCEL
# ============================================================

def create_excel(
        sent_rows,
        daily_bounce_rates,
        late_audit,
        exclusion_audit,
        labels,
        validation_rows
):
    workbook = (
        xlsxwriter.Workbook(
            OUTPUT_FILE
        )
    )

    report = (
        workbook.add_worksheet(
            "Report"
        )
    )

    late_sheet = (
        workbook.add_worksheet(
            "Late Event Audit"
        )
    )

    exclusion_sheet = (
        workbook.add_worksheet(
            "Exclusion Audit"
        )
    )

    label_sheet = (
        workbook.add_worksheet(
            "Instantly Labels"
        )
    )

    validation_sheet = (
        workbook.add_worksheet(
            "Validation"
        )
    )

    # ========================================================
    # FORMATS
    # ========================================================

    header = (
        workbook.add_format(
            {

                "bold":
                    True,

                "font_color":
                    "#FFFFFF",

                "bg_color":
                    "#1F4E78",

                "border":
                    1,

                "align":
                    "center",

                "valign":
                    "vcenter",
            }
        )
    )

    normal = (
        workbook.add_format(
            {

                "border":
                    1,

                "valign":
                    "vcenter",
            }
        )
    )

    center = (
        workbook.add_format(
            {

                "border":
                    1,

                "align":
                    "center",

                "valign":
                    "vcenter",
            }
        )
    )

    date_format = (
        workbook.add_format(
            {

                "border":
                    1,

                "align":
                    "center",

                "num_format":
                    "mm-dd-yyyy",
            }
        )
    )

    percent_format = (
        workbook.add_format(
            {

                "border":
                    1,

                "align":
                    "center",

                "num_format":
                    "0.00%",
            }
        )
    )

    diff_ok = (
        workbook.add_format(
            {

                "border":
                    1,

                "align":
                    "center",

                "bg_color":
                    "#E2F0D9",
            }
        )
    )

    diff_bad = (
        workbook.add_format(
            {

                "border":
                    1,

                "align":
                    "center",

                "bg_color":
                    "#FCE4D6",
            }
        )
    )

    # ========================================================
    # REPORT A:O
    # ========================================================

    report_headers = [

        "Date",

        "Avg Bounce Rate",

        "",

        "Date",

        "Campaign",

        "Sequence",

        "Sent Volume",

        "Bounced Mails",

        "Bounce Rate",

        "Replies",

        "Reply Rate",

        "Positive",

        "Negative",

        "Future",

        "OOO",
        "Campaign ID",
    ]

    for (
            column,
            value
    ) in enumerate(
        report_headers
    ):

        if column == 2:
            continue

        report.write(
            0,
            column,
            value,
            header
        )

    # ========================================================
    # A:B DAILY BOUNCE RATE
    # ========================================================

    excel_row = 1

    for day in iterate_dates(
            min(daily_bounce_rates),
            END_DATE
    ):
        report.write_datetime(
            excel_row,
            0,
            datetime.combine(
                day,
                datetime.min.time()
            ),
            date_format
        )

        report.write_number(
            excel_row,
            1,
            daily_bounce_rates[
                day
            ],
            percent_format
        )

        excel_row += 1

    # ========================================================
    # D:O DETAIL DATA
    # ========================================================

    sorted_rows = sorted(

        sent_rows.values(),

        key=lambda row: (

            row[
                "date"
            ],

            row[
                "campaign"
            ].lower()
        )
    )

    for (
            excel_row,
            row
    ) in enumerate(
        sorted_rows,
        start=1
    ):
        sent = row[
            "sent"
        ]

        bounce_rate = (
            row[
                "bounced"
            ]
            / sent
            if sent
            else 0
        )

        reply_rate = (
            row[
                "replies"
            ]
            / sent
            if sent
            else 0
        )

        # D Date
        report.write_datetime(
            excel_row,
            3,
            datetime.combine(
                row[
                    "date"
                ],
                datetime.min.time()
            ),
            date_format
        )

        # E Campaign
        report.write(
            excel_row,
            4,
            row[
                "campaign"
            ],
            normal
        )

        # F Sequence
        report.write(
            excel_row,
            5,
            row[
                "sequence"
            ],
            center
        )

        # G Sent
        report.write_number(
            excel_row,
            6,
            row[
                "sent"
            ],
            center
        )

        # H Bounce
        report.write_number(
            excel_row,
            7,
            row[
                "bounced"
            ],
            center
        )

        # I Bounce Rate
        report.write_number(
            excel_row,
            8,
            bounce_rate,
            percent_format
        )

        # J Replies
        report.write_number(
            excel_row,
            9,
            row[
                "replies"
            ],
            center
        )

        # K Reply Rate
        report.write_number(
            excel_row,
            10,
            reply_rate,
            percent_format
        )

        # L Positive
        report.write_number(
            excel_row,
            11,
            row[
                "positive"
            ],
            center
        )

        # M Negative
        report.write_number(
            excel_row,
            12,
            row[
                "negative"
            ],
            center
        )

        # N Future
        report.write_number(
            excel_row,
            13,
            row[
                "future"
            ],
            center
        )

        # O OOO
        report.write_number(
            excel_row,
            14,
            row[
                "ooo"
            ],
            center
        )

        report.write_string(excel_row, 15, row["campaign_id"])

    # ========================================================
    # REPORT WIDTHS
    # ========================================================

    report.set_column(
        "A:A",
        14
    )

    report.set_column(
        "B:B",
        18
    )

    report.set_column(
        "C:C",
        3
    )

    report.set_column(
        "D:D",
        14
    )

    report.set_column(
        "E:E",
        95
    )

    report.set_column(
        "F:F",
        16
    )

    report.set_column(
        "G:O",
        15
    )

    report.set_column("P:P", 40, None, {"hidden": True})

    report.freeze_panes(
        1,
        0
    )

    if sorted_rows:
        report.autofilter(
            0,
            3,
            len(
                sorted_rows
            ),
            14
        )

    # ========================================================
    # LATE EVENT AUDIT
    # ========================================================

    late_headers = [

        "Event Type",

        "Event Date",

        "Campaign",

        "Count",

        "Attributed To Date",

        "Attributed Sequence",

        "Status",
    ]

    for (
            column,
            value
    ) in enumerate(
        late_headers
    ):
        late_sheet.write(
            0,
            column,
            value,
            header
        )

    for (
            row_num,
            item
    ) in enumerate(
        late_audit,
        start=1
    ):

        late_sheet.write(
            row_num,
            0,
            item[
                "event_type"
            ],
            normal
        )

        if item[
            "event_date"
        ]:
            late_sheet.write_datetime(
                row_num,
                1,
                datetime.combine(
                    item[
                        "event_date"
                    ],
                    datetime.min.time()
                ),
                date_format
            )

        late_sheet.write(
            row_num,
            2,
            item[
                "campaign"
            ],
            normal
        )

        late_sheet.write_number(
            row_num,
            3,
            item[
                "count"
            ],
            center
        )

        if item[
            "target_date"
        ]:
            late_sheet.write_datetime(
                row_num,
                4,
                datetime.combine(
                    item[
                        "target_date"
                    ],
                    datetime.min.time()
                ),
                date_format
            )

        late_sheet.write(
            row_num,
            5,
            item[
                "target_sequence"
            ],
            center
        )

        late_sheet.write(
            row_num,
            6,
            item[
                "status"
            ],
            normal
        )

    late_sheet.set_column(
        "A:A",
        14
    )

    late_sheet.set_column(
        "B:B",
        14
    )

    late_sheet.set_column(
        "C:C",
        95
    )

    late_sheet.set_column(
        "D:F",
        20
    )

    late_sheet.set_column(
        "G:G",
        40
    )

    late_sheet.freeze_panes(
        1,
        0
    )

    # ========================================================
    # EXCLUSION AUDIT
    # ========================================================

    exclusion_headers = [

        "Type",

        "Date",

        "Campaign",

        "Mailbox",

        "Detail",
    ]

    for (
            column,
            value
    ) in enumerate(
        exclusion_headers
    ):
        exclusion_sheet.write(
            0,
            column,
            value,
            header
        )

    for (
            row_num,
            item
    ) in enumerate(
        exclusion_audit,
        start=1
    ):

        exclusion_sheet.write(
            row_num,
            0,
            item[
                "type"
            ],
            normal
        )

        if item.get(
                "date"
        ):
            exclusion_sheet.write_datetime(
                row_num,
                1,
                datetime.combine(
                    item[
                        "date"
                    ],
                    datetime.min.time()
                ),
                date_format
            )

        exclusion_sheet.write(
            row_num,
            2,
            item.get(
                "campaign",
                ""
            ),
            normal
        )

        exclusion_sheet.write(
            row_num,
            3,
            item.get(
                "mailbox",
                ""
            ),
            normal
        )

        exclusion_sheet.write(
            row_num,
            4,
            item.get(
                "detail",
                ""
            ),
            normal
        )

    exclusion_sheet.set_column(
        "A:A",
        24
    )

    exclusion_sheet.set_column(
        "B:B",
        14
    )

    exclusion_sheet.set_column(
        "C:C",
        95
    )

    exclusion_sheet.set_column(
        "D:D",
        34
    )

    exclusion_sheet.set_column(
        "E:E",
        45
    )

    exclusion_sheet.freeze_panes(
        1,
        0
    )

    # ========================================================
    # LABELS TAB
    # ========================================================

    label_headers = [

        "Label",

        "Interest Status",

        "Category",

        "Description",
    ]

    for (
            column,
            value
    ) in enumerate(
        label_headers
    ):
        label_sheet.write(
            0,
            column,
            value,
            header
        )

    for (
            row_num,
            item
    ) in enumerate(
        labels,
        start=1
    ):

        label_sheet.write(
            row_num,
            0,
            item.get(
                "label",
                ""
            ),
            normal
        )

        status = (
            item.get(
                "interest_status"
            )
        )

        if isinstance(
                status,
                (
                        int,
                        float
                )
        ):

            label_sheet.write_number(
                row_num,
                1,
                status,
                center
            )

        else:

            label_sheet.write(
                row_num,
                1,
                str(
                    status
                    or ""
                ),
                center
            )

        label_sheet.write(
            row_num,
            2,
            item.get(
                "interest_status_label",
                ""
            ),
            center
        )

        label_sheet.write(
            row_num,
            3,
            item.get(
                "description",
                ""
            ),
            normal
        )

    label_sheet.set_column(
        "A:A",
        30
    )

    label_sheet.set_column(
        "B:B",
        18
    )

    label_sheet.set_column(
        "C:C",
        18
    )

    label_sheet.set_column(
        "D:D",
        60
    )

    label_sheet.freeze_panes(
        1,
        0
    )

    # ========================================================
    # VALIDATION TAB
    # ========================================================

    validation_headers = [

        "Campaign",

        "Campaign ID",

        "API Sent",

        "Calculated Sent",

        "Sent Diff",

        "API Bounced",

        "Calculated Bounced",

        "Bounce Diff",

        "API Replies",

        "Calculated Replies",

        "API OOO",

        "Calculated OOO",
    ]

    for (
            column,
            value
    ) in enumerate(
        validation_headers
    ):
        validation_sheet.write(
            0,
            column,
            value,
            header
        )

    for (
            row_num,
            item
    ) in enumerate(
        validation_rows,
        start=1
    ):
        validation_sheet.write(
            row_num,
            0,
            item[
                "campaign"
            ],
            normal
        )

        validation_sheet.write(
            row_num,
            1,
            item[
                "campaign_id"
            ],
            normal
        )

        validation_sheet.write_number(
            row_num,
            2,
            item[
                "api_sent"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            3,
            item[
                "calc_sent"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            4,
            item[
                "sent_diff"
            ],
            (
                diff_ok
                if (
                        item[
                            "sent_diff"
                        ]
                        == 0
                )
                else diff_bad
            )
        )

        validation_sheet.write_number(
            row_num,
            5,
            item[
                "api_bounced"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            6,
            item[
                "calc_bounced"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            7,
            item[
                "bounce_diff"
            ],
            (
                diff_ok
                if (
                        item[
                            "bounce_diff"
                        ]
                        == 0
                )
                else diff_bad
            )
        )

        validation_sheet.write_number(
            row_num,
            8,
            item[
                "api_replies"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            9,
            item[
                "calc_replies"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            10,
            item[
                "api_ooo"
            ],
            center
        )

        validation_sheet.write_number(
            row_num,
            11,
            item[
                "calc_ooo"
            ],
            center
        )

    validation_sheet.set_column(
        "A:A",
        95
    )

    validation_sheet.set_column(
        "B:B",
        40
    )

    validation_sheet.set_column(
        "C:L",
        18
    )

    validation_sheet.freeze_panes(
        1,
        0
    )

    workbook.close()


# ============================================================
# FINAL SUMMARY
# ============================================================

def print_summary(
        sent_rows,
        late_audit,
        exclusion_audit
):
    total_sent = sum(
        row[
            "sent"
        ]
        for row
        in sent_rows.values()
    )

    total_bounced = sum(
        row[
            "bounced"
        ]
        for row
        in sent_rows.values()
    )

    total_replies = sum(
        row[
            "replies"
        ]
        for row
        in sent_rows.values()
    )

    total_positive = sum(
        row[
            "positive"
        ]
        for row
        in sent_rows.values()
    )

    total_negative = sum(
        row[
            "negative"
        ]
        for row
        in sent_rows.values()
    )

    total_future = sum(
        row[
            "future"
        ]
        for row
        in sent_rows.values()
    )

    total_ooo = sum(
        row[
            "ooo"
        ]
        for row
        in sent_rows.values()
    )

    overall_bounce = (
        total_bounced
        / total_sent
        if total_sent
        else 0
    )

    overall_reply = (
        total_replies
        / total_sent
        if total_sent
        else 0
    )

    print()

    print(
        "=" * 80
    )

    print(
        "FINAL REPORT SUMMARY"
    )

    print(
        "=" * 80
    )

    print(
        f"Period              : "
        f"{START_DATE} "
        f"-> {END_DATE}"
    )

    print(
        f"Report rows         : "
        f"{len(sent_rows):,}"
    )

    print(
        f"Total Sent          : "
        f"{total_sent:,}"
    )

    print(
        f"Total Bounced       : "
        f"{total_bounced:,}"
    )

    print(
        f"Overall Bounce Rate : "
        f"{overall_bounce:.2%}"
    )

    print(
        f"Total Replies       : "
        f"{total_replies:,}"
    )

    print(
        f"Overall Reply Rate  : "
        f"{overall_reply:.2%}"
    )

    print(
        f"Positive            : "
        f"{total_positive:,}"
    )

    print(
        f"Negative            : "
        f"{total_negative:,}"
    )

    print(
        f"Future              : "
        f"{total_future:,}"
    )

    print(
        f"OOO                 : "
        f"{total_ooo:,}"
    )

    print(
        f"Late events moved   : "
        f"{len(late_audit):,}"
    )

    print(
        f"Excluded events     : "
        f"{len(exclusion_audit):,}"
    )

    print(
        "=" * 80
    )


# ============================================================
# MAIN
# ============================================================

def read_existing_report_rows():
    """Read saved detail as a historical snapshot; never add it to refreshed days."""
    path = Path(OUTPUT_FILE)
    if not path.exists():
        return {}
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Report" not in workbook:
            raise RuntimeError(f"Existing workbook has no Report sheet: {path}")
        id_by_name = {}
        if "Validation" in workbook:
            for cells in list(workbook["Validation"].values)[1:]:
                if len(cells) > 1 and cells[0] and cells[1]:
                    id_by_name[cells[0]] = cells[1]
        saved = {}
        for cells in list(workbook["Report"].values)[1:]:
            if len(cells) < 15 or not isinstance(cells[3], (date, datetime)):
                continue
            day = cells[3].date() if isinstance(cells[3], datetime) else cells[3]
            campaign = cells[4]
            sequence = cells[5]
            if not campaign or not sequence:
                continue
            campaign_id = (
                cells[15] if len(cells) > 15 and cells[15]
                else id_by_name.get(campaign, campaign)
            )
            if campaign_id in EXCLUDED_CAMPAIGN_IDS:
                continue
            row = {
                "date": day, "campaign_id": campaign_id,
                "campaign": campaign, "sequence": sequence,
                "sent": safe_int(cells[6]), "bounced": safe_int(cells[7]),
                "replies": safe_int(cells[9]), "positive": safe_int(cells[11]),
                "negative": safe_int(cells[12]), "future": safe_int(cells[13]),
                "ooo": safe_int(cells[14]), "excluded_sent": 0,
            }
            key = (day, campaign_id, sequence)
            if key in saved and saved[key] != row:
                raise RuntimeError(f"Conflicting duplicate report row: {key}")
            saved[key] = row
        return saved
    finally:
        workbook.close()


def update_last_30_days(existing=None):
    """Refresh 30 IST calendar days including today; retain older rows.

    `existing` is the previous report's rows keyed (date, campaign_id,
    sequence).  When it is None they are read from the saved Excel file.
    """
    global START_DATE, END_DATE
    END_DATE = datetime.now(IST).date()
    START_DATE = max(FIRST_REPORT_DATE, END_DATE - timedelta(days=REFRESH_DAYS - 1))
    if existing is None:
        existing = read_existing_report_rows()
    if existing:
        last_saved = max(day for day, _, _ in existing)
        if last_saved < START_DATE - timedelta(days=1):
            START_DATE = last_saved + timedelta(days=1)
    return main(existing_rows=existing)


def main(existing_rows=None):
    # --------------------------------------------------------
    # API KEY CHECK
    # --------------------------------------------------------

    if (
            not INSTANTLY_API_KEY
            or
            "PASTE_YOUR"
            in INSTANTLY_API_KEY
    ):
        raise RuntimeError(
            "No Instantly API key. Add it on the Settings page, in "
            ".streamlit/secrets.toml, or in the INSTANTLY_API_KEY "
            "environment variable."
        )

    if "…" in INSTANTLY_API_KEY or "..." in INSTANTLY_API_KEY or not INSTANTLY_API_KEY.isascii():
        raise RuntimeError(
            "The Instantly API key looks shortened or mistyped (it contains '…' "
            "or other non-standard characters). Paste the full key into the "
            "app's Secrets as INSTANTLY_API_KEY."
        )

    session.headers["Authorization"] = f"Bearer {INSTANTLY_API_KEY}"

    if END_DATE < START_DATE:
        raise RuntimeError(
            "END_DATE is before START_DATE."
        )

    print(
        "=" * 80
    )

    print(
        "INSTANTLY CORRECTED REPORT -> EXCEL"
    )

    print(
        "=" * 80
    )

    print(
        f"Start date          : "
        f"{START_DATE}"
    )

    print(
        f"End date            : "
        f"{END_DATE}"
    )

    print(
        f"Output              : "
        f"{OUTPUT_FILE}"
    )

    print(
        f"Excluded campaigns  : "
        f"{len(EXCLUDED_CAMPAIGN_IDS)}"
    )

    print(
        f"Excluded mailboxes  : "
        f"{', '.join(sorted(EXCLUDED_MAILBOXES))}"
    )

    print(
        "=" * 80
    )

    # ========================================================
    # 1. FETCH LEAD LABELS
    # ========================================================
    report_stage(0)

    print()

    print(
        "Fetching lead labels..."
    )

    labels = (
        fetch_all_lead_labels()
    )

    (
        future_statuses,
        custom_positive,
        custom_negative
    ) = build_status_maps(
        labels
    )

    print(
        f"Labels found: "
        f"{len(labels)}"
    )

    print(
        f"Future status values: "
        f"{sorted(future_statuses)}"
    )

    # ========================================================
    # 2. FIND CAMPAIGNS WITH ACTIVITY
    # ========================================================
    report_stage(1)

    print()

    print(
        "Fetching campaign "
        "period analytics..."
    )

    campaigns = (
        fetch_campaigns_with_activity()
    )

    print(
        f"Included campaigns "
        f"with activity: "
        f"{len(campaigns)}"
    )

    # ========================================================
    # 3. CREATE SENT ROWS
    # ========================================================
    report_stage(2)

    print()

    print(
        "Building sent rows..."
    )

    sent_rows = (
        build_sent_rows(
            campaigns
        )
    )

    print(
        f"Rows before mailbox "
        f"exclusion: "
        f"{len(sent_rows)}"
    )

    late_audit = []

    exclusion_audit = []

    # ========================================================
    # 4. EXCLUDE RUPESH OUTBOUND EMAILS
    # ========================================================
    report_stage(3)

    print()

    print(
        "Applying outbound "
        "mailbox exclusions..."
    )

    apply_excluded_mailbox_sends(
        sent_rows,
        exclusion_audit
    )

    active_campaign_ids = {
        row["campaign_id"] for row in sent_rows.values() if row["sent"] > 0
    }
    for campaign_id in list(campaigns):
        if campaign_id not in active_campaign_ids:
            del campaigns[campaign_id]
    sent_rows = {
        key: row for key, row in sent_rows.items()
        if row["campaign_id"] in active_campaign_ids
    }

    print(
        f"Rows after mailbox "
        f"exclusion: "
        f"{len(sent_rows)}"
    )

    # ========================================================
    # 5. REPLIES
    # ========================================================
    report_stage(4)

    print()

    print(
        "Applying replies "
        "and classifications..."
    )

    apply_received_replies(

        sent_rows,

        campaigns,

        future_statuses,

        custom_positive,

        custom_negative,

        late_audit,

        exclusion_audit
    )

    # ========================================================
    # 6. BOUNCES
    # ========================================================
    report_stage(5)

    print()

    print(
        "Applying bounces..."
    )

    apply_bounces(

        sent_rows,

        campaigns,

        late_audit,

        exclusion_audit
    )

    # ========================================================
    # 7. VALIDATION
    # ========================================================
    report_stage(6)

    validate_rows(
        sent_rows
    )

    # ========================================================
    # 9. API CROSS CHECK
    # ========================================================

    validation_rows = (
        build_validation_rows(
            sent_rows,
            campaigns
        )
    )

    # Replace the entire refresh window, rather than appending a second
    # copy of each campaign/date/sequence. Earlier dates stay on Report.
    historical = {
        key: row for key, row in (existing_rows or {}).items()
        if row["date"] < START_DATE and row["sent"] > 0
    }
    # Also retain earlier zero-send rows only for campaigns with a send.
    historical_campaigns = {row["campaign_id"] for row in historical.values()}
    for key, row in (existing_rows or {}).items():
        if row["date"] < START_DATE and row["campaign_id"] in historical_campaigns:
            historical[key] = row
    merged_rows = {
        (row["date"], row["campaign_id"], row["sequence"]): row
        for row in sent_rows.values()
    }
    merged_rows.update(historical)
    daily_bounce_rates = build_daily_bounce_rates(merged_rows)

    # ========================================================
    # 10. EXCEL
    # ========================================================
    report_stage(7)

    print()

    print(
        "Creating Excel file..."
    )

    create_excel(

        merged_rows,

        daily_bounce_rates,

        late_audit,

        exclusion_audit,

        labels,

        validation_rows
    )

    # ========================================================
    # 11. SUMMARY
    # ========================================================

    print_summary(
        sent_rows,
        late_audit,
        exclusion_audit
    )

    print()

    print(
        "SUCCESS"
    )

    print(
        f"Excel created: "
        f"{OUTPUT_FILE}"
    )

    print()

    print(
        "Open the Report tab and "
        "copy columns A:O into "
        "your Google Sheet."
    )

    print(
        "Before copying, check the "
        "Validation and Late Event Audit tabs."
    )

    def total(key):
        return sum(row[key] for row in sent_rows.values())

    return {
        "start_date": START_DATE.isoformat(),
        "end_date": END_DATE.isoformat(),
        "totals": {
            key: total(key)
            for key in (
                "sent", "bounced", "replies",
                "positive", "negative", "future", "ooo",
            )
        },
        "daily_bounce_rates": {
            day.isoformat(): rate for day, rate in daily_bounce_rates.items()
        },
        "daily_sent": {
            day.isoformat(): sum(
                row["sent"] for row in merged_rows.values() if row["date"] == day
            )
            for day in daily_bounce_rates
        },
        "daily_bounced": {
            day.isoformat(): sum(
                row["bounced"] for row in merged_rows.values() if row["date"] == day
            )
            for day in daily_bounce_rates
        },
        "rows": [
            {**row, "date": row["date"].isoformat()}
            for row in merged_rows.values()
        ],
        "validation": validation_rows,
        "mismatched_campaigns": [
            item["campaign"] for item in validation_rows
            if item["sent_diff"] != 0 or item["bounce_diff"] != 0
        ],
        "late_events": len(late_audit),
        "excluded_events": len(exclusion_audit),
    }


# ============================================================
# RUN
# ============================================================

if __name__ == "__main__":
    update_last_30_days()