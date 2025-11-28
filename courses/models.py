from django.db import models
from django.contrib.auth.models import User


# Model mata kuliah
class Course(models.Model):
    title = models.CharField(max_length=100, db_index=True)  # Index untuk pencarian
    description = models.TextField()
    instructor = models.ForeignKey(User, on_delete=models.SET_NULL, null=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        indexes = [
            models.Index(fields=['title', 'instructor']),  # Composite index
            models.Index(fields=['created_at']),  # Index untuk sorting
        ]

    def __str__(self):
        return self.title


# Model pelajaran
class Lesson(models.Model):
    course = models.ForeignKey(Course, on_delete=models.CASCADE, related_name="lessons")
    title = models.CharField(max_length=200, db_index=True)  # Index untuk pencarian
    content = models.TextField()

    class Meta:
        indexes = [
            models.Index(fields=['course', 'title']),  # Composite index
        ]

    def __str__(self):
        return f"{self.course.title} - {self.title}"


# Model mahasiswa
class Student(models.Model):
    user = models.OneToOneField(User, on_delete=models.CASCADE)
    courses = models.ManyToManyField(Course, related_name="students")

    def __str__(self):
        return self.user.username


# Model tugas
class Assignment(models.Model):
    course = models.ForeignKey(Course, on_delete=models.CASCADE, related_name="assignments")
    title = models.CharField(max_length=200, db_index=True)  # Index untuk pencarian
    deadline = models.DateTimeField(db_index=True)  # Index untuk filter deadline

    class Meta:
        indexes = [
            models.Index(fields=['course', 'deadline']),  # Composite index
        ]

    def __str__(self):
        return f"{self.course.title} - {self.title}"


# Model tugas yang dikumpulkan
class Submission(models.Model):
    assignment = models.ForeignKey(Assignment, on_delete=models.CASCADE, related_name="submissions")
    student = models.ForeignKey(Student, on_delete=models.CASCADE, related_name="submissions")
    file = models.FileField(upload_to="submissions/")
    grade = models.FloatField(null=True, blank=True, db_index=True)  # Index untuk filter nilai
    submitted_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ('assignment', 'student')  # 1 mahasiswa hanya 1 kali submit
        indexes = [
            models.Index(fields=['assignment', 'student']),  # Composite index
            models.Index(fields=['submitted_at']),  # Index untuk sorting
        ]

    def __str__(self):
        return f"{self.student} - {self.assignment}"
