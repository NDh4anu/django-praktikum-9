from django.urls import path
from .views import course_list, course_detail, assignment_detail

urlpatterns = [
    path('', course_list, name='course_list'),
    path('course/<int:pk>/', course_detail, name='course_detail'),
    path('assignment/<int:pk>/', assignment_detail, name='assignment_detail'),
]
