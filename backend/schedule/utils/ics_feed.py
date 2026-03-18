"""Build per-person ICS calendar feeds from schedule assignments."""

from datetime import datetime, timedelta

from icalendar import Calendar, Event, Timezone, TimezoneDaylight, TimezoneStandard

_TZID_PARAMS = {"TZID": "America/Los_Angeles"}


def _build_pacific_vtimezone():
    """Build a VTIMEZONE component for America/Los_Angeles."""
    tz = Timezone()
    tz.add("TZID", "America/Los_Angeles")

    std = TimezoneStandard()
    std.add("DTSTART", datetime(1970, 11, 1, 2, 0, 0))
    std.add("RRULE", {"FREQ": "YEARLY", "BYMONTH": 11, "BYDAY": "1SU"})
    std.add("TZOFFSETFROM", timedelta(hours=-7))
    std.add("TZOFFSETTO", timedelta(hours=-8))
    std.add("TZNAME", "PST")
    tz.add_component(std)

    dlt = TimezoneDaylight()
    dlt.add("DTSTART", datetime(1970, 3, 8, 2, 0, 0))
    dlt.add("RRULE", {"FREQ": "YEARLY", "BYMONTH": 3, "BYDAY": "2SU"})
    dlt.add("TZOFFSETFROM", timedelta(hours=-8))
    dlt.add("TZOFFSETTO", timedelta(hours=-7))
    dlt.add("TZNAME", "PDT")
    tz.add_component(dlt)

    return tz


def build_person_feed(person_name, assignments):
    """Build ICS bytes for one person's shift assignments.

    assignments: list of dicts with keys person_name, date, shift_type,
                 role, meal_break, shift_start, shift_end.
    """
    cal = Calendar()
    cal.add("PRODID", "-//SLAC ACR Schedule//EN")
    cal.add("VERSION", "2.0")
    cal.add("CALSCALE", "GREGORIAN")
    cal.add("METHOD", "PUBLISH")
    cal.add("X-WR-CALNAME", f"{person_name} ACR Schedule")
    cal.add("X-WR-TIMEZONE", "America/Los_Angeles")
    cal.add("REFRESH-INTERVAL;VALUE=DURATION", "PT4H")

    cal.add_component(_build_pacific_vtimezone())

    for a in assignments:
        event = Event()

        role = a.get("role", "")
        summary = f"{a['shift_type']} Shift"
        if role and role != "Operator":
            summary += f" - {role}"
        event.add("SUMMARY", summary)

        shift_start = datetime.fromisoformat(a["shift_start"])
        shift_end = datetime.fromisoformat(a["shift_end"])
        event.add("DTSTART", shift_start, parameters=_TZID_PARAMS)
        event.add("DTEND", shift_end, parameters=_TZID_PARAMS)

        desc_parts = []
        if a.get("meal_break"):
            desc_parts.append(f"Meal break: {a['meal_break']}")
        desc_parts.append(f"Role: {role}")
        event.add("DESCRIPTION", "\n".join(desc_parts))

        event.add("UID", f"{person_name}-{a['date']}-{a['shift_type']}@acr-schedule")
        event.add("DTSTAMP", datetime.utcnow())

        cal.add_component(event)

    return cal.to_ical()
