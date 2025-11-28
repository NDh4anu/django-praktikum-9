from django.contrib import admin
from .models import Course, Lesson, Student, Assignment, Submission


@admin.register(Course)
class CourseAdmin(admin.ModelAdmin):
    list_display = ('title', 'instructor', 'created_at')
    search_fields = ('title', 'description')
    list_filter = ('instructor', 'created_at')


@admin.register(Lesson)
class LessonAdmin(admin.ModelAdmin):
    list_display = ('title', 'course')
    list_filter = ('course',)
    search_fields = ('title', 'content')


@admin.register(Student)
class StudentAdmin(admin.ModelAdmin):
    list_display = ('user',)
    filter_horizontal = ('courses',)
    search_fields = ('user__username',)


@admin.register(Assignment)
class AssignmentAdmin(admin.ModelAdmin):
    list_display = ('title', 'course', 'deadline')
    list_filter = ('course', 'deadline')
    search_fields = ('title',)


@admin.register(Submission)
class SubmissionAdmin(admin.ModelAdmin):
    list_display = ('student', 'assignment', 'grade', 'submitted_at')
    list_filter = ('assignment', 'grade')
    search_fields = ('student__user__username', 'assignment__title')
