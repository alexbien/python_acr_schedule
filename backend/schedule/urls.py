from django.urls import path
from .views import ScheduleAPIView, CalendarFeedAPIView, CalendarListAPIView

urlpatterns = [
    path('', ScheduleAPIView.as_view(), name='schedule'),
    path('feed/', CalendarListAPIView.as_view(), name='calendar-list'),
    path('feed/<str:name>.ics', CalendarFeedAPIView.as_view(), name='calendar-feed'),
]