from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from django.conf import settings
from django.http import HttpResponse
import os
from .utils.parse_excel import parse_excel_file
from .utils.parse_schedule import parse_assignments, get_person_names
from .utils.ics_feed import build_person_feed


def _read_schedule_file():
    """Read the Excel schedule file and return (file_data, error_response)."""
    default_path = os.path.join(settings.BASE_DIR, 'schedule.xlsx')
    file_path = os.getenv('SCHEDULE_FILE_PATH', default_path)
    if not os.path.exists(file_path):
        return None, Response(
            {"error": f"Schedule file not found at {file_path}"},
            status=status.HTTP_404_NOT_FOUND,
        )
    with open(file_path, 'rb') as f:
        return f.read(), None


class ScheduleAPIView(APIView):
    def get(self, request, format=None):
        """Return the parsed Excel schedule as JSON.

        The path can be overridden with the `SCHEDULE_FILE_PATH` environment
        variable (use an absolute path).  Defaults to `<BASE_DIR>/schedule.xlsx`.
        """
        try:
            file_data, err = _read_schedule_file()
            if err:
                return err
            sheets_data = parse_excel_file(file_data)
            return Response({"sheets": sheets_data}, status=status.HTTP_200_OK)
        except Exception as e:
            return Response({"error": str(e)}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)


class CalendarFeedAPIView(APIView):
    def get(self, request, name):
        """Return an ICS calendar feed for the given person."""
        try:
            file_data, err = _read_schedule_file()
            if err:
                return err
            all_assignments = parse_assignments(file_data)
            person_assignments = [
                a for a in all_assignments if a["person_name"] == name
            ]
            if not person_assignments:
                return Response(
                    {"error": f"No schedule found for '{name}'"},
                    status=status.HTTP_404_NOT_FOUND,
                )
            ics_bytes = build_person_feed(name, person_assignments)
            response = HttpResponse(ics_bytes, content_type="text/calendar")
            response["Content-Disposition"] = f'inline; filename="{name}.ics"'
            response["Cache-Control"] = "no-cache"
            return response
        except Exception as e:
            return Response({"error": str(e)}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)


class CalendarListAPIView(APIView):
    def get(self, request):
        """Return a list of all person names with available calendar feeds."""
        try:
            file_data, err = _read_schedule_file()
            if err:
                return err
            names = get_person_names(file_data)
            return Response({"persons": names}, status=status.HTTP_200_OK)
        except Exception as e:
            return Response({"error": str(e)}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)