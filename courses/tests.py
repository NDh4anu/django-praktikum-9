from django.test import TestCase
from django.contrib.auth.models import User
from django.utils import timezone
from django.db import IntegrityError
from datetime import timedelta
from .models import Course, Lesson, Student, Assignment, Submission


class CourseModelTest(TestCase):
    """Test cases for Course model."""

    def setUp(self):
        """Set up test data."""
        self.instructor = User.objects.create_user(
            username='test_dosen',
            email='dosen@test.com',
            password='testpass123'
        )
        self.course = Course.objects.create(
            title='Test Course',
            description='Test Description',
            instructor=self.instructor
        )

    def test_course_creation(self):
        """Test course is created correctly."""
        self.assertEqual(self.course.title, 'Test Course')
        self.assertEqual(self.course.instructor, self.instructor)
        self.assertIsNotNone(self.course.created_at)

    def test_course_str(self):
        """Test course string representation."""
        self.assertEqual(str(self.course), 'Test Course')

    def test_course_instructor_can_be_null(self):
        """Test course can have null instructor."""
        course = Course.objects.create(
            title='No Instructor Course',
            description='Course without instructor'
        )
        self.assertIsNone(course.instructor)


class LessonModelTest(TestCase):
    """Test cases for Lesson model (One-to-Many relationship)."""

    def setUp(self):
        """Set up test data."""
        self.course = Course.objects.create(
            title='Test Course',
            description='Test Description'
        )
        self.lesson = Lesson.objects.create(
            course=self.course,
            title='Test Lesson',
            content='Lesson content here'
        )

    def test_lesson_creation(self):
        """Test lesson is created correctly."""
        self.assertEqual(self.lesson.title, 'Test Lesson')
        self.assertEqual(self.lesson.course, self.course)

    def test_lesson_str(self):
        """Test lesson string representation."""
        self.assertEqual(str(self.lesson), 'Test Course - Test Lesson')

    def test_lesson_course_relationship(self):
        """Test one-to-many relationship: Course -> Lessons."""
        Lesson.objects.create(course=self.course, title='Lesson 2', content='Content 2')
        self.assertEqual(self.course.lessons.count(), 2)

    def test_lesson_cascade_delete(self):
        """Test lessons are deleted when course is deleted."""
        course_id = self.course.id
        self.course.delete()
        self.assertEqual(Lesson.objects.filter(course_id=course_id).count(), 0)


class StudentModelTest(TestCase):
    """Test cases for Student model (One-to-One and Many-to-Many relationships)."""

    def setUp(self):
        """Set up test data."""
        self.user = User.objects.create_user(
            username='test_student',
            email='student@test.com',
            password='testpass123'
        )
        self.student = Student.objects.create(user=self.user)
        self.course1 = Course.objects.create(title='Course 1', description='Desc 1')
        self.course2 = Course.objects.create(title='Course 2', description='Desc 2')

    def test_student_creation(self):
        """Test student is created correctly."""
        self.assertEqual(self.student.user, self.user)

    def test_student_str(self):
        """Test student string representation."""
        self.assertEqual(str(self.student), 'test_student')

    def test_student_one_to_one_user(self):
        """Test one-to-one relationship: Student -> User."""
        with self.assertRaises(IntegrityError):
            Student.objects.create(user=self.user)  # Should fail - duplicate

    def test_student_many_to_many_courses(self):
        """Test many-to-many relationship: Student <-> Courses."""
        self.student.courses.add(self.course1, self.course2)
        self.assertEqual(self.student.courses.count(), 2)
        self.assertIn(self.student, self.course1.students.all())


class AssignmentModelTest(TestCase):
    """Test cases for Assignment model."""

    def setUp(self):
        """Set up test data."""
        self.course = Course.objects.create(title='Test Course', description='Desc')
        self.assignment = Assignment.objects.create(
            course=self.course,
            title='Test Assignment',
            deadline=timezone.now() + timedelta(days=7)
        )

    def test_assignment_creation(self):
        """Test assignment is created correctly."""
        self.assertEqual(self.assignment.title, 'Test Assignment')
        self.assertEqual(self.assignment.course, self.course)

    def test_assignment_str(self):
        """Test assignment string representation."""
        self.assertEqual(str(self.assignment), 'Test Course - Test Assignment')

    def test_assignment_course_relationship(self):
        """Test course -> assignments relationship."""
        Assignment.objects.create(
            course=self.course,
            title='Assignment 2',
            deadline=timezone.now() + timedelta(days=14)
        )
        self.assertEqual(self.course.assignments.count(), 2)


class SubmissionModelTest(TestCase):
    """Test cases for Submission model."""

    def setUp(self):
        """Set up test data."""
        self.user = User.objects.create_user(username='mhs_test', password='test123')
        self.student = Student.objects.create(user=self.user)
        self.course = Course.objects.create(title='Test Course', description='Desc')
        self.assignment = Assignment.objects.create(
            course=self.course,
            title='Test Assignment',
            deadline=timezone.now() + timedelta(days=7)
        )

    def test_submission_creation(self):
        """Test submission is created correctly."""
        submission = Submission.objects.create(
            assignment=self.assignment,
            student=self.student,
            file='test.pdf'
        )
        self.assertEqual(submission.student, self.student)
        self.assertEqual(submission.assignment, self.assignment)
        self.assertIsNone(submission.grade)

    def test_submission_unique_constraint(self):
        """Test unique_together constraint: one submission per student per assignment."""
        Submission.objects.create(
            assignment=self.assignment,
            student=self.student,
            file='first.pdf'
        )
        with self.assertRaises(IntegrityError):
            Submission.objects.create(
                assignment=self.assignment,
                student=self.student,
                file='second.pdf'
            )

    def test_submission_grade(self):
        """Test submission grading."""
        submission = Submission.objects.create(
            assignment=self.assignment,
            student=self.student,
            file='test.pdf',
            grade=85.5
        )
        self.assertEqual(submission.grade, 85.5)


class RelationshipIntegrationTest(TestCase):
    """Integration tests for model relationships."""

    def test_full_lms_workflow(self):
        """Test complete LMS data flow."""
        # Create instructor and course
        instructor = User.objects.create_user(username='dosen', password='pass')
        course = Course.objects.create(
            title='Django Course',
            description='Learn Django',
            instructor=instructor
        )

        # Create lessons
        lesson1 = Lesson.objects.create(course=course, title='Intro', content='Intro content')
        lesson2 = Lesson.objects.create(course=course, title='Models', content='Model content')

        # Create assignment
        assignment = Assignment.objects.create(
            course=course,
            title='Tugas 1',
            deadline=timezone.now() + timedelta(days=7)
        )

        # Create student and enroll
        student_user = User.objects.create_user(username='mhs1', password='pass')
        student = Student.objects.create(user=student_user)
        student.courses.add(course)

        # Submit assignment
        submission = Submission.objects.create(
            assignment=assignment,
            student=student,
            file='tugas1.pdf'
        )

        # Verify relationships
        self.assertEqual(course.lessons.count(), 2)
        self.assertEqual(course.assignments.count(), 1)
        self.assertEqual(course.students.count(), 1)
        self.assertEqual(student.courses.count(), 1)
        self.assertEqual(assignment.submissions.count(), 1)
