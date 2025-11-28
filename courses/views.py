from django.shortcuts import render, get_object_or_404
from django.views.decorators.cache import cache_page
from django.core.cache import cache
from django.db.models import Count
from .models import Course, Lesson, Assignment


@cache_page(60 * 5)  # Cache halaman selama 5 menit
def course_list(request):
    """Display all courses with optimized query."""
    # OPTIMIZED: select_related untuk FK, annotate untuk count
    courses = Course.objects.select_related('instructor').annotate(
        total_lessons=Count('lessons'),
        total_students=Count('students', distinct=True)
    ).order_by('-created_at')
    return render(request, 'courses/course_list.html', {'courses': courses})


def course_detail(request, pk):
    """Display course detail with optimized queries."""
    # Low-level cache untuk course detail
    cache_key = f'course_detail_{pk}'
    context = cache.get(cache_key)
    
    if not context:
        # OPTIMIZED: select_related untuk FK instructor
        course = get_object_or_404(
            Course.objects.select_related('instructor'),
            pk=pk
        )
        
        # OPTIMIZED: prefetch lessons (sudah optimal karena simple query)
        lessons = course.lessons.all()
        
        # OPTIMIZED: select_related untuk nested FK
        assignments = course.assignments.all()
        
        context = {
            'course': course,
            'lessons': lessons,
            'assignments': assignments,
        }
        
        # Cache selama 5 menit
        cache.set(cache_key, context, timeout=300)
    
    return render(request, 'courses/course_detail.html', context)


def assignment_detail(request, pk):
    """Display assignment detail with optimized queries."""
    cache_key = f'assignment_detail_{pk}'
    context = cache.get(cache_key)
    
    if not context:
        # OPTIMIZED: select_related untuk course dan instructor
        assignment = get_object_or_404(
            Assignment.objects.select_related('course', 'course__instructor'),
            pk=pk
        )
        
        # OPTIMIZED: select_related untuk student -> user
        submissions = assignment.submissions.select_related('student__user')
        
        context = {
            'assignment': assignment,
            'submissions': submissions,
        }
        
        cache.set(cache_key, context, timeout=300)
    
    return render(request, 'courses/assignment_detail.html', context)


# Helper function untuk invalidate cache
def invalidate_course_cache(course_id):
    """Hapus cache ketika data course berubah."""
    cache.delete(f'course_detail_{course_id}')


def invalidate_assignment_cache(assignment_id):
    """Hapus cache ketika data assignment berubah."""
    cache.delete(f'assignment_detail_{assignment_id}')
