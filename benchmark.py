"""
Performance Benchmark Script for Simple LMS
============================================
Script untuk mengukur performa query sebelum dan sesudah optimasi.

Penggunaan:
    python benchmark.py
    
Output:
    - Laporan benchmark di terminal
    - File CSV untuk data grafik
    - File Excel (.xlsx) dengan grafik
    - File PDF laporan lengkap
"""

import os
import sys
import time
import csv
from datetime import datetime
import django

# Setup Django
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
django.setup()

from django.db import connection, reset_queries
from django.conf import settings
from django.core.cache import cache
from courses.models import Course, Lesson, Assignment, Submission, Student
from django.contrib.auth.models import User
from django.db.models import Count, Avg, Prefetch

# Import untuk export
try:
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm, mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    import matplotlib
    matplotlib.use('Agg')  # Non-interactive backend
    import matplotlib.pyplot as plt
    MATPLOTLIB_AVAILABLE = True
except ImportError:
    MATPLOTLIB_AVAILABLE = False


def count_queries(func):
    """Decorator untuk menghitung jumlah query SQL."""
    def wrapper(*args, **kwargs):
        reset_queries()
        settings.DEBUG = True
        start_time = time.time()
        result = func(*args, **kwargs)
        end_time = time.time()
        queries = connection.queries.copy()
        execution_time = end_time - start_time
        return result, queries, execution_time
    return wrapper


def format_sql(sql, max_length=80):
    """Format SQL query untuk display."""
    if len(sql) > max_length:
        return sql[:max_length] + "..."
    return sql


# ============================================
# SEBELUM OPTIMASI (Simulasi N+1 Problem)
# ============================================

@count_queries
def course_list_unoptimized():
    """Query tanpa optimasi - menyebabkan N+1 problem."""
    courses = Course.objects.all()
    results = []
    for course in courses:
        instructor_name = course.instructor.username if course.instructor else "N/A"
        lesson_count = course.lessons.count()
        student_count = course.students.count()
        results.append({
            'title': course.title,
            'instructor': instructor_name,
            'lessons': lesson_count,
            'students': student_count
        })
    return results


@count_queries
def course_detail_unoptimized(course_id):
    """Query detail course tanpa optimasi."""
    course = Course.objects.get(pk=course_id)
    instructor = course.instructor.username if course.instructor else "N/A"
    lessons = list(course.lessons.all())
    assignments = list(course.assignments.all())
    for assignment in assignments:
        _ = assignment.course.title
        subs = list(assignment.submissions.all())
        for sub in subs:
            _ = sub.student.user.username
    return {'course': course.title, 'lessons': len(lessons), 'assignments': len(assignments)}


@count_queries
def assignment_detail_unoptimized(assignment_id):
    """Query detail assignment tanpa optimasi."""
    assignment = Assignment.objects.get(pk=assignment_id)
    course_title = assignment.course.title
    instructor = assignment.course.instructor.username if assignment.course.instructor else "N/A"
    submissions = list(assignment.submissions.all())
    for sub in submissions:
        _ = sub.student.user.username
        _ = sub.assignment.course.title
    return {'assignment': assignment.title, 'submissions': len(submissions)}


@count_queries
def student_courses_unoptimized():
    """Query daftar mahasiswa dan course mereka tanpa optimasi."""
    students = Student.objects.all()
    results = []
    for student in students:
        username = student.user.username
        courses = list(student.courses.all())
        for course in courses:
            _ = course.instructor.username if course.instructor else "N/A"
        results.append({'student': username, 'courses': len(courses)})
    return results


# ============================================
# SESUDAH OPTIMASI (Menggunakan select_related & prefetch_related)
# ============================================

@count_queries
def course_list_optimized():
    """Query dengan optimasi select_related dan annotate."""
    courses = Course.objects.select_related('instructor').annotate(
        total_lessons=Count('lessons', distinct=True),
        total_students=Count('students', distinct=True)
    )
    results = []
    for course in courses:
        results.append({
            'title': course.title,
            'instructor': course.instructor.username if course.instructor else "N/A",
            'lessons': course.total_lessons,
            'students': course.total_students
        })
    return results


@count_queries
def course_detail_optimized(course_id):
    """Query detail course dengan optimasi."""
    course = Course.objects.select_related('instructor').prefetch_related(
        'lessons',
        Prefetch(
            'assignments',
            queryset=Assignment.objects.prefetch_related(
                Prefetch('submissions', queryset=Submission.objects.select_related('student__user'))
            )
        )
    ).get(pk=course_id)
    
    lessons = list(course.lessons.all())
    assignments = list(course.assignments.all())
    for assignment in assignments:
        for sub in assignment.submissions.all():
            _ = sub.student.user.username
    return {'course': course.title, 'lessons': len(lessons), 'assignments': len(assignments)}


@count_queries
def assignment_detail_optimized(assignment_id):
    """Query detail assignment dengan optimasi."""
    assignment = Assignment.objects.select_related(
        'course', 
        'course__instructor'
    ).prefetch_related(
        Prefetch('submissions', queryset=Submission.objects.select_related('student__user'))
    ).get(pk=assignment_id)
    
    submissions = list(assignment.submissions.all())
    for sub in submissions:
        _ = sub.student.user.username
        _ = sub.assignment.course.title
    return {'assignment': assignment.title, 'submissions': len(submissions)}


@count_queries
def student_courses_optimized():
    """Query daftar mahasiswa dan course dengan optimasi."""
    students = Student.objects.select_related('user').prefetch_related(
        Prefetch('courses', queryset=Course.objects.select_related('instructor'))
    )
    results = []
    for student in students:
        username = student.user.username
        courses = list(student.courses.all())
        for course in courses:
            _ = course.instructor.username if course.instructor else "N/A"
        results.append({'student': username, 'courses': len(courses)})
    return results


# ============================================
# BENCHMARK CACHE
# ============================================

def cache_benchmark(iterations=5):
    """Test performa cache hit vs miss dengan beberapa iterasi."""
    cache_key = 'benchmark_courses'
    results = {'miss': [], 'hit': []}
    
    for i in range(iterations):
        # Clear cache
        cache.delete(cache_key)
        
        # Cache MISS
        reset_queries()
        start = time.time()
        data = cache.get(cache_key)
        if not data:
            data = list(Course.objects.select_related('instructor').all())
            cache.set(cache_key, data, timeout=300)
        results['miss'].append({
            'time': time.time() - start,
            'queries': len(connection.queries)
        })
        
        # Cache HIT
        reset_queries()
        start = time.time()
        data = cache.get(cache_key)
        results['hit'].append({
            'time': time.time() - start,
            'queries': len(connection.queries)
        })
    
    # Hitung rata-rata
    avg_miss_time = sum(r['time'] for r in results['miss']) / iterations
    avg_miss_queries = sum(r['queries'] for r in results['miss']) / iterations
    avg_hit_time = sum(r['time'] for r in results['hit']) / iterations
    avg_hit_queries = sum(r['queries'] for r in results['hit']) / iterations
    
    return {
        'cache_miss': {'time': avg_miss_time, 'queries': avg_miss_queries},
        'cache_hit': {'time': avg_hit_time, 'queries': avg_hit_queries},
        'iterations': iterations
    }


# ============================================
# BENCHMARK INDEX
# ============================================

@count_queries
def index_benchmark_filter():
    """Benchmark filter query yang menggunakan index."""
    # Query dengan field yang di-index
    courses = list(Course.objects.filter(title__icontains='Pemrograman'))
    assignments = list(Assignment.objects.filter(deadline__gte=datetime.now()))
    return {'courses': len(courses), 'assignments': len(assignments)}


# ============================================
# EXPORT KE CSV
# ============================================

def export_to_csv(benchmark_results, filename='benchmark_results.csv'):
    """Export hasil benchmark ke file CSV untuk grafik."""
    with open(filename, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        
        # Header
        writer.writerow(['View', 'Metrik', 'Sebelum Optimasi', 'Sesudah Optimasi', 'Peningkatan (%)'])
        
        for result in benchmark_results:
            # Query count
            improvement = ((result['before_queries'] - result['after_queries']) / result['before_queries'] * 100) if result['before_queries'] > 0 else 0
            writer.writerow([
                result['view'],
                'Jumlah Query',
                result['before_queries'],
                result['after_queries'],
                f"{improvement:.1f}"
            ])
            
            # Execution time
            improvement = ((result['before_time'] - result['after_time']) / result['before_time'] * 100) if result['before_time'] > 0 else 0
            writer.writerow([
                result['view'],
                'Waktu Eksekusi (ms)',
                f"{result['before_time']*1000:.2f}",
                f"{result['after_time']*1000:.2f}",
                f"{improvement:.1f}"
            ])
    
    print(f"   Data benchmark disimpan ke: {filename}")


# ============================================
# EXPORT KE EXCEL
# ============================================

def export_to_excel(benchmark_results, cache_results, filename='benchmark_report.xlsx'):
    """Export hasil benchmark ke file Excel dengan grafik."""
    if not EXCEL_AVAILABLE:
        print("   [!] openpyxl tidak tersedia. Install dengan: pip install openpyxl")
        return
    
    wb = Workbook()
    
    # Style definitions
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ============================================
    # Sheet 1: Ringkasan
    # ============================================
    ws1 = wb.active
    ws1.title = "Ringkasan"
    
    # Title
    ws1['A1'] = "LAPORAN BENCHMARK PERFORMA DATABASE - SIMPLE LMS"
    ws1['A1'].font = Font(bold=True, size=14)
    ws1.merge_cells('A1:E1')
    
    ws1['A3'] = f"Tanggal: {datetime.now().strftime('%d %B %Y, %H:%M:%S')}"
    ws1['A4'] = f"Database: SQLite3"
    ws1['A5'] = f"Cache: {settings.CACHES['default']['BACKEND'].split('.')[-1]}"
    
    # Tabel ringkasan query
    ws1['A7'] = "RINGKASAN OPTIMASI QUERY"
    ws1['A7'].font = Font(bold=True, size=12)
    
    headers = ['View', 'Query Sebelum', 'Query Sesudah', 'Pengurangan', 'Peningkatan (%)']
    for col, header in enumerate(headers, 1):
        cell = ws1.cell(row=8, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center')
    
    for row, result in enumerate(benchmark_results, 9):
        reduction = result['before_queries'] - result['after_queries']
        pct = (reduction / result['before_queries'] * 100) if result['before_queries'] > 0 else 0
        
        ws1.cell(row=row, column=1, value=result['view']).border = border
        ws1.cell(row=row, column=2, value=result['before_queries']).border = border
        ws1.cell(row=row, column=3, value=result['after_queries']).border = border
        ws1.cell(row=row, column=4, value=reduction).border = border
        ws1.cell(row=row, column=5, value=f"{pct:.1f}%").border = border
    
    # Total row
    total_row = 9 + len(benchmark_results)
    total_before = sum(r['before_queries'] for r in benchmark_results)
    total_after = sum(r['after_queries'] for r in benchmark_results)
    total_reduction = total_before - total_after
    total_pct = (total_reduction / total_before * 100) if total_before > 0 else 0
    
    ws1.cell(row=total_row, column=1, value="TOTAL").font = Font(bold=True)
    ws1.cell(row=total_row, column=2, value=total_before).font = Font(bold=True)
    ws1.cell(row=total_row, column=3, value=total_after).font = Font(bold=True)
    ws1.cell(row=total_row, column=4, value=total_reduction).font = Font(bold=True)
    ws1.cell(row=total_row, column=5, value=f"{total_pct:.1f}%").font = Font(bold=True)
    
    for col in range(1, 6):
        ws1.cell(row=total_row, column=col).border = border
    
    # Adjust column widths
    ws1.column_dimensions['A'].width = 25
    ws1.column_dimensions['B'].width = 15
    ws1.column_dimensions['C'].width = 15
    ws1.column_dimensions['D'].width = 15
    ws1.column_dimensions['E'].width = 15
    
    # ============================================
    # Sheet 2: Detail Query
    # ============================================
    ws2 = wb.create_sheet("Detail Query")
    
    headers = ['View', 'Query Sebelum', 'Query Sesudah', 'Waktu Sebelum (ms)', 'Waktu Sesudah (ms)']
    for col, header in enumerate(headers, 1):
        cell = ws2.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
    
    for row, result in enumerate(benchmark_results, 2):
        ws2.cell(row=row, column=1, value=result['view']).border = border
        ws2.cell(row=row, column=2, value=result['before_queries']).border = border
        ws2.cell(row=row, column=3, value=result['after_queries']).border = border
        ws2.cell(row=row, column=4, value=round(result['before_time']*1000, 2)).border = border
        ws2.cell(row=row, column=5, value=round(result['after_time']*1000, 2)).border = border
    
    # Add chart
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Perbandingan Jumlah Query"
    chart.y_axis.title = "Jumlah Query"
    chart.x_axis.title = "View"
    
    data = Reference(ws2, min_col=2, min_row=1, max_col=3, max_row=len(benchmark_results)+1)
    cats = Reference(ws2, min_col=1, min_row=2, max_row=len(benchmark_results)+1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.width = 15
    chart.height = 10
    
    ws2.add_chart(chart, "G2")
    
    # Adjust column widths
    for col in range(1, 6):
        ws2.column_dimensions[get_column_letter(col)].width = 18
    
    # ============================================
    # Sheet 3: Cache Performance
    # ============================================
    ws3 = wb.create_sheet("Cache Performance")
    
    ws3['A1'] = "BENCHMARK CACHE"
    ws3['A1'].font = Font(bold=True, size=12)
    
    headers = ['Metrik', 'Cache Miss', 'Cache Hit', 'Peningkatan']
    for col, header in enumerate(headers, 1):
        cell = ws3.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
    
    ws3.cell(row=4, column=1, value="Jumlah Query").border = border
    ws3.cell(row=4, column=2, value=int(cache_results['cache_miss']['queries'])).border = border
    ws3.cell(row=4, column=3, value=int(cache_results['cache_hit']['queries'])).border = border
    ws3.cell(row=4, column=4, value="100%").border = border
    
    cache_improvement = ((cache_results['cache_miss']['time'] - cache_results['cache_hit']['time']) / cache_results['cache_miss']['time'] * 100) if cache_results['cache_miss']['time'] > 0 else 0
    ws3.cell(row=5, column=1, value="Waktu Response (ms)").border = border
    ws3.cell(row=5, column=2, value=round(cache_results['cache_miss']['time']*1000, 2)).border = border
    ws3.cell(row=5, column=3, value=round(cache_results['cache_hit']['time']*1000, 2)).border = border
    ws3.cell(row=5, column=4, value=f"{cache_improvement:.1f}%").border = border
    
    for col in range(1, 5):
        ws3.column_dimensions[get_column_letter(col)].width = 18
    
    # Save
    wb.save(filename)
    print(f"   Laporan Excel disimpan ke: {filename}")


# ============================================
# GENERATE CHART IMAGE
# ============================================

def generate_charts(benchmark_results, cache_results):
    """Generate chart images untuk PDF."""
    if not MATPLOTLIB_AVAILABLE:
        return None, None
    
    # Chart 1: Query Comparison
    plt.figure(figsize=(10, 6))
    views = [r['view'] for r in benchmark_results]
    before = [r['before_queries'] for r in benchmark_results]
    after = [r['after_queries'] for r in benchmark_results]
    
    x = range(len(views))
    width = 0.35
    
    plt.bar([i - width/2 for i in x], before, width, label='Sebelum Optimasi', color='#E74C3C')
    plt.bar([i + width/2 for i in x], after, width, label='Sesudah Optimasi', color='#27AE60')
    
    plt.xlabel('View')
    plt.ylabel('Jumlah Query SQL')
    plt.title('Perbandingan Jumlah Query Sebelum dan Sesudah Optimasi')
    plt.xticks(x, views, rotation=15, ha='right')
    plt.legend()
    plt.tight_layout()
    
    query_chart = 'chart_query_comparison.png'
    plt.savefig(query_chart, dpi=150, bbox_inches='tight')
    plt.close()
    
    # Chart 2: Cache Performance
    plt.figure(figsize=(8, 5))
    labels = ['Cache Miss', 'Cache Hit']
    queries = [cache_results['cache_miss']['queries'], cache_results['cache_hit']['queries']]
    times = [cache_results['cache_miss']['time']*1000, cache_results['cache_hit']['time']*1000]
    
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5))
    
    # Query chart
    bars1 = ax1.bar(labels, queries, color=['#E74C3C', '#27AE60'])
    ax1.set_ylabel('Jumlah Query')
    ax1.set_title('Perbandingan Query: Cache Miss vs Hit')
    ax1.bar_label(bars1, fmt='%.0f')
    
    # Time chart
    bars2 = ax2.bar(labels, times, color=['#E74C3C', '#27AE60'])
    ax2.set_ylabel('Waktu (ms)')
    ax2.set_title('Perbandingan Waktu Response')
    ax2.bar_label(bars2, fmt='%.2f')
    
    plt.tight_layout()
    
    cache_chart = 'chart_cache_performance.png'
    plt.savefig(cache_chart, dpi=150, bbox_inches='tight')
    plt.close()
    
    return query_chart, cache_chart


# ============================================
# EXPORT KE PDF
# ============================================

def export_to_pdf(benchmark_results, cache_results, filename='benchmark_report.pdf'):
    """Export hasil benchmark ke file PDF."""
    if not PDF_AVAILABLE:
        print("   [!] reportlab tidak tersedia. Install dengan: pip install reportlab")
        return
    
    doc = SimpleDocTemplate(
        filename,
        pagesize=A4,
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm
    )
    
    styles = getSampleStyleSheet()
    
    # Custom styles
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        alignment=TA_CENTER,
        spaceAfter=30
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        spaceBefore=20,
        spaceAfter=10
    )
    
    normal_style = ParagraphStyle(
        'CustomNormal',
        parent=styles['Normal'],
        fontSize=10,
        alignment=TA_JUSTIFY,
        spaceAfter=10
    )
    
    elements = []
    
    # ============================================
    # Halaman 1: Cover dan Informasi
    # ============================================
    elements.append(Paragraph("LAPORAN BENCHMARK PERFORMA DATABASE", title_style))
    elements.append(Paragraph("Simple LMS - Django Application", styles['Heading2']))
    elements.append(Spacer(1, 50))
    
    info_data = [
        ['Tanggal', datetime.now().strftime('%d %B %Y, %H:%M:%S')],
        ['Database', 'SQLite3'],
        ['Cache Backend', settings.CACHES['default']['BACKEND'].split('.')[-1]],
        ['Framework', 'Django 5.2.8'],
    ]
    
    info_table = Table(info_data, colWidths=[4*cm, 8*cm])
    info_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
    ]))
    elements.append(info_table)
    elements.append(Spacer(1, 30))
    
    # Statistik Data
    elements.append(Paragraph("Statistik Data", heading_style))
    stats_data = [
        ['Model', 'Jumlah Record'],
        ['Course', str(Course.objects.count())],
        ['Lesson', str(Lesson.objects.count())],
        ['Assignment', str(Assignment.objects.count())],
        ['Student', str(Student.objects.count())],
        ['Submission', str(Submission.objects.count())],
        ['User', str(User.objects.count())],
    ]
    
    stats_table = Table(stats_data, colWidths=[6*cm, 4*cm])
    stats_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.Color(0.267, 0.447, 0.769)),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
    ]))
    elements.append(stats_table)
    
    elements.append(PageBreak())
    
    # ============================================
    # Halaman 2: Optimasi Query
    # ============================================
    elements.append(Paragraph("BAGIAN 1: OPTIMASI QUERY", title_style))
    
    elements.append(Paragraph("Teknik Optimasi yang Digunakan:", heading_style))
    elements.append(Paragraph(
        "1. <b>select_related()</b> - Menggabungkan query ForeignKey dalam satu SQL JOIN, "
        "menghilangkan N+1 problem pada relasi One-to-Many dan One-to-One.",
        normal_style
    ))
    elements.append(Paragraph(
        "2. <b>prefetch_related()</b> - Melakukan batch loading untuk relasi Many-to-Many, "
        "mengeksekusi query terpisah namun efisien.",
        normal_style
    ))
    elements.append(Paragraph(
        "3. <b>annotate()</b> - Melakukan agregasi (COUNT, SUM, AVG) di level database, "
        "menghindari kalkulasi di Python.",
        normal_style
    ))
    elements.append(Spacer(1, 20))
    
    # Tabel hasil optimasi
    elements.append(Paragraph("Hasil Benchmark Optimasi Query:", heading_style))
    
    table_data = [['View', 'Sebelum', 'Sesudah', 'Pengurangan', 'Peningkatan']]
    total_before = 0
    total_after = 0
    
    for r in benchmark_results:
        reduction = r['before_queries'] - r['after_queries']
        pct = (reduction / r['before_queries'] * 100) if r['before_queries'] > 0 else 0
        table_data.append([
            r['view'],
            str(r['before_queries']),
            str(r['after_queries']),
            str(reduction),
            f"{pct:.1f}%"
        ])
        total_before += r['before_queries']
        total_after += r['after_queries']
    
    total_reduction = total_before - total_after
    total_pct = (total_reduction / total_before * 100) if total_before > 0 else 0
    table_data.append(['TOTAL', str(total_before), str(total_after), str(total_reduction), f"{total_pct:.1f}%"])
    
    query_table = Table(table_data, colWidths=[4.5*cm, 2.5*cm, 2.5*cm, 2.5*cm, 2.5*cm])
    query_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.Color(0.267, 0.447, 0.769)),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
        ('BACKGROUND', (0, -1), (-1, -1), colors.Color(0.9, 0.9, 0.9)),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
    ]))
    elements.append(query_table)
    elements.append(Spacer(1, 20))
    
    # Add chart if available
    query_chart, cache_chart = generate_charts(benchmark_results, cache_results)
    if query_chart and os.path.exists(query_chart):
        elements.append(Paragraph("Grafik Perbandingan Query:", heading_style))
        elements.append(Image(query_chart, width=14*cm, height=8*cm))
    
    elements.append(PageBreak())
    
    # ============================================
    # Halaman 3: Caching
    # ============================================
    elements.append(Paragraph("BAGIAN 2: CACHING", title_style))
    
    elements.append(Paragraph("Konfigurasi Cache:", heading_style))
    elements.append(Paragraph(
        f"Backend: {settings.CACHES['default']['BACKEND'].split('.')[-1]}<br/>"
        "Strategi caching yang diimplementasikan meliputi per-view cache dengan "
        "decorator @cache_page dan low-level cache menggunakan cache.get/set.",
        normal_style
    ))
    elements.append(Spacer(1, 15))
    
    # Tabel cache
    elements.append(Paragraph("Hasil Benchmark Cache:", heading_style))
    cache_improvement = ((cache_results['cache_miss']['time'] - cache_results['cache_hit']['time']) / cache_results['cache_miss']['time'] * 100) if cache_results['cache_miss']['time'] > 0 else 0
    
    cache_data = [
        ['Metrik', 'Cache Miss', 'Cache Hit', 'Peningkatan'],
        ['Jumlah Query', str(int(cache_results['cache_miss']['queries'])), str(int(cache_results['cache_hit']['queries'])), '100%'],
        ['Waktu (ms)', f"{cache_results['cache_miss']['time']*1000:.2f}", f"{cache_results['cache_hit']['time']*1000:.2f}", f"{cache_improvement:.1f}%"],
    ]
    
    cache_table = Table(cache_data, colWidths=[4*cm, 3*cm, 3*cm, 3*cm])
    cache_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.Color(0.267, 0.447, 0.769)),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
    ]))
    elements.append(cache_table)
    elements.append(Spacer(1, 20))
    
    if cache_chart and os.path.exists(cache_chart):
        elements.append(Paragraph("Grafik Performa Cache:", heading_style))
        elements.append(Image(cache_chart, width=14*cm, height=6*cm))
    
    elements.append(PageBreak())
    
    # ============================================
    # Halaman 4: Indexing
    # ============================================
    elements.append(Paragraph("BAGIAN 3: DATABASE INDEXING", title_style))
    
    elements.append(Paragraph(
        "Index database ditambahkan pada kolom-kolom yang sering digunakan dalam "
        "operasi filter, sorting, dan join untuk mempercepat query.",
        normal_style
    ))
    elements.append(Spacer(1, 15))
    
    elements.append(Paragraph("Index yang Ditambahkan:", heading_style))
    
    index_data = [
        ['Model', 'Field/Index', 'Tipe'],
        ['Course', 'title', 'db_index'],
        ['Course', '(title, instructor)', 'Composite'],
        ['Course', '(created_at)', 'Composite'],
        ['Lesson', 'title', 'db_index'],
        ['Lesson', '(course, title)', 'Composite'],
        ['Assignment', 'title', 'db_index'],
        ['Assignment', 'deadline', 'db_index'],
        ['Assignment', '(course, deadline)', 'Composite'],
        ['Submission', 'grade', 'db_index'],
        ['Submission', '(assignment, student)', 'Composite'],
        ['Submission', '(submitted_at)', 'Composite'],
    ]
    
    index_table = Table(index_data, colWidths=[3.5*cm, 5*cm, 3*cm])
    index_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.Color(0.267, 0.447, 0.769)),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
    ]))
    elements.append(index_table)
    
    elements.append(PageBreak())
    
    # ============================================
    # Halaman 5: Kesimpulan
    # ============================================
    elements.append(Paragraph("BAGIAN 4: KESIMPULAN", title_style))
    
    elements.append(Paragraph("Ringkasan Hasil Optimasi:", heading_style))
    elements.append(Paragraph(
        f"<b>1. Optimasi Query</b><br/>"
        f"Total pengurangan query: {total_reduction} query ({total_pct:.1f}%)<br/>"
        f"Teknik: select_related(), prefetch_related(), annotate()",
        normal_style
    ))
    elements.append(Paragraph(
        f"<b>2. Caching</b><br/>"
        f"Cache hit menghilangkan 100% query database<br/>"
        f"Peningkatan kecepatan response: {cache_improvement:.1f}%",
        normal_style
    ))
    elements.append(Paragraph(
        "<b>3. Indexing</b><br/>"
        "11 index ditambahkan pada 4 model<br/>"
        "Mempercepat operasi filter, sorting, dan join",
        normal_style
    ))
    elements.append(Spacer(1, 30))
    
    elements.append(Paragraph("Rekomendasi:", heading_style))
    elements.append(Paragraph(
        "1. Gunakan select_related() untuk setiap akses ForeignKey dalam loop<br/>"
        "2. Implementasikan Redis cache untuk production environment<br/>"
        "3. Monitor query menggunakan Django Debug Toolbar secara berkala<br/>"
        "4. Pertimbangkan database connection pooling untuk traffic tinggi",
        normal_style
    ))
    
    # Build PDF
    doc.build(elements)
    print(f"   Laporan PDF disimpan ke: {filename}")
    
    # Cleanup chart files
    if query_chart and os.path.exists(query_chart):
        os.remove(query_chart)
    if cache_chart and os.path.exists(cache_chart):
        os.remove(cache_chart)


# ============================================
# JALANKAN BENCHMARK
# ============================================

def run_benchmark():
    """Jalankan semua benchmark dan cetak hasil."""
    
    print()
    print("=" * 70)
    print("        LAPORAN BENCHMARK PERFORMA DATABASE - SIMPLE LMS")
    print("=" * 70)
    print()
    print(f"Tanggal       : {datetime.now().strftime('%d %B %Y, %H:%M:%S')}")
    print(f"Database      : SQLite3")
    print(f"Cache Backend : {settings.CACHES['default']['BACKEND'].split('.')[-1]}")
    print()
    
    # Cek data
    course = Course.objects.first()
    assignment = Assignment.objects.first()
    
    if not course:
        print("ERROR: Data tidak ditemukan.")
        print("Jalankan: python manage.py loaddata initial_data")
        return
    
    # Statistik data
    print("-" * 70)
    print("STATISTIK DATA")
    print("-" * 70)
    print(f"   Jumlah Course     : {Course.objects.count()}")
    print(f"   Jumlah Lesson     : {Lesson.objects.count()}")
    print(f"   Jumlah Assignment : {Assignment.objects.count()}")
    print(f"   Jumlah Student    : {Student.objects.count()}")
    print(f"   Jumlah Submission : {Submission.objects.count()}")
    print(f"   Jumlah User       : {User.objects.count()}")
    print()
    
    course_id = course.id
    assignment_id = assignment.id if assignment else None
    
    benchmark_results = []
    
    # ============================================
    # BAGIAN 1: BENCHMARK QUERY OPTIMIZATION
    # ============================================
    
    print("=" * 70)
    print("BAGIAN 1: BENCHMARK OPTIMASI QUERY")
    print("=" * 70)
    print()
    print("Teknik yang digunakan:")
    print("   - select_related() untuk ForeignKey (menghindari N+1)")
    print("   - prefetch_related() untuk ManyToMany (batch loading)")
    print("   - annotate() untuk agregasi di level database")
    print()
    
    # 1.1 Course List
    print("-" * 70)
    print("1.1 VIEW: DAFTAR COURSE (course_list)")
    print("-" * 70)
    print()
    
    _, before_queries, before_time = course_list_unoptimized()
    _, after_queries, after_time = course_list_optimized()
    
    print("   SEBELUM OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(before_queries)}")
    print(f"      - Waktu Eksekusi    : {before_time*1000:.2f} ms")
    print()
    print("   SESUDAH OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(after_queries)}")
    print(f"      - Waktu Eksekusi    : {after_time*1000:.2f} ms")
    print()
    
    query_reduction = len(before_queries) - len(after_queries)
    query_pct = (query_reduction / len(before_queries) * 100) if len(before_queries) > 0 else 0
    time_pct = ((before_time - after_time) / before_time * 100) if before_time > 0 else 0
    
    print("   PENINGKATAN:")
    print(f"      - Pengurangan Query : {query_reduction} query ({query_pct:.1f}%)")
    print(f"      - Percepatan Waktu  : {time_pct:.1f}%")
    print()
    
    benchmark_results.append({
        'view': 'Course List',
        'before_queries': len(before_queries),
        'after_queries': len(after_queries),
        'before_time': before_time,
        'after_time': after_time
    })
    
    # Detail query sebelum optimasi
    print("   DETAIL QUERY SEBELUM OPTIMASI:")
    for i, q in enumerate(before_queries[:5], 1):
        print(f"      {i}. {format_sql(q['sql'], 60)}")
    if len(before_queries) > 5:
        print(f"      ... dan {len(before_queries) - 5} query lainnya")
    print()
    
    print("   DETAIL QUERY SESUDAH OPTIMASI:")
    for i, q in enumerate(after_queries[:5], 1):
        print(f"      {i}. {format_sql(q['sql'], 60)}")
    print()
    
    # 1.2 Course Detail
    print("-" * 70)
    print("1.2 VIEW: DETAIL COURSE (course_detail)")
    print("-" * 70)
    print()
    
    _, before_queries, before_time = course_detail_unoptimized(course_id)
    _, after_queries, after_time = course_detail_optimized(course_id)
    
    print("   SEBELUM OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(before_queries)}")
    print(f"      - Waktu Eksekusi    : {before_time*1000:.2f} ms")
    print()
    print("   SESUDAH OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(after_queries)}")
    print(f"      - Waktu Eksekusi    : {after_time*1000:.2f} ms")
    print()
    
    query_reduction = len(before_queries) - len(after_queries)
    query_pct = (query_reduction / len(before_queries) * 100) if len(before_queries) > 0 else 0
    time_pct = ((before_time - after_time) / before_time * 100) if before_time > 0 else 0
    
    print("   PENINGKATAN:")
    print(f"      - Pengurangan Query : {query_reduction} query ({query_pct:.1f}%)")
    print(f"      - Percepatan Waktu  : {time_pct:.1f}%")
    print()
    
    benchmark_results.append({
        'view': 'Course Detail',
        'before_queries': len(before_queries),
        'after_queries': len(after_queries),
        'before_time': before_time,
        'after_time': after_time
    })
    
    # 1.3 Assignment Detail
    if assignment_id:
        print("-" * 70)
        print("1.3 VIEW: DETAIL ASSIGNMENT (assignment_detail)")
        print("-" * 70)
        print()
        
        _, before_queries, before_time = assignment_detail_unoptimized(assignment_id)
        _, after_queries, after_time = assignment_detail_optimized(assignment_id)
        
        print("   SEBELUM OPTIMASI:")
        print(f"      - Jumlah Query SQL  : {len(before_queries)}")
        print(f"      - Waktu Eksekusi    : {before_time*1000:.2f} ms")
        print()
        print("   SESUDAH OPTIMASI:")
        print(f"      - Jumlah Query SQL  : {len(after_queries)}")
        print(f"      - Waktu Eksekusi    : {after_time*1000:.2f} ms")
        print()
        
        query_reduction = len(before_queries) - len(after_queries)
        query_pct = (query_reduction / len(before_queries) * 100) if len(before_queries) > 0 else 0
        time_pct = ((before_time - after_time) / before_time * 100) if before_time > 0 else 0
        
        print("   PENINGKATAN:")
        print(f"      - Pengurangan Query : {query_reduction} query ({query_pct:.1f}%)")
        print(f"      - Percepatan Waktu  : {time_pct:.1f}%")
        print()
        
        benchmark_results.append({
            'view': 'Assignment Detail',
            'before_queries': len(before_queries),
            'after_queries': len(after_queries),
            'before_time': before_time,
            'after_time': after_time
        })
    
    # 1.4 Student Courses (M2M)
    print("-" * 70)
    print("1.4 VIEW: DAFTAR MAHASISWA DAN COURSE (Many-to-Many)")
    print("-" * 70)
    print()
    
    _, before_queries, before_time = student_courses_unoptimized()
    _, after_queries, after_time = student_courses_optimized()
    
    print("   SEBELUM OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(before_queries)}")
    print(f"      - Waktu Eksekusi    : {before_time*1000:.2f} ms")
    print()
    print("   SESUDAH OPTIMASI:")
    print(f"      - Jumlah Query SQL  : {len(after_queries)}")
    print(f"      - Waktu Eksekusi    : {after_time*1000:.2f} ms")
    print()
    
    query_reduction = len(before_queries) - len(after_queries)
    query_pct = (query_reduction / len(before_queries) * 100) if len(before_queries) > 0 else 0
    time_pct = ((before_time - after_time) / before_time * 100) if before_time > 0 else 0
    
    print("   PENINGKATAN:")
    print(f"      - Pengurangan Query : {query_reduction} query ({query_pct:.1f}%)")
    print(f"      - Percepatan Waktu  : {time_pct:.1f}%")
    print()
    
    benchmark_results.append({
        'view': 'Student Courses (M2M)',
        'before_queries': len(before_queries),
        'after_queries': len(after_queries),
        'before_time': before_time,
        'after_time': after_time
    })
    
    # ============================================
    # BAGIAN 2: BENCHMARK CACHING
    # ============================================
    
    print("=" * 70)
    print("BAGIAN 2: BENCHMARK CACHING")
    print("=" * 70)
    print()
    print("Konfigurasi Cache:")
    print(f"   - Backend  : {settings.CACHES['default']['BACKEND'].split('.')[-1]}")
    if 'redis' in settings.CACHES['default']['BACKEND'].lower():
        print(f"   - Location : {settings.CACHES['default']['LOCATION']}")
    print()
    
    cache_results = cache_benchmark(iterations=5)
    
    print("-" * 70)
    print("HASIL BENCHMARK CACHE (rata-rata dari 5 iterasi)")
    print("-" * 70)
    print()
    print("   CACHE MISS (data belum ada di cache):")
    print(f"      - Jumlah Query SQL  : {cache_results['cache_miss']['queries']:.0f}")
    print(f"      - Waktu Response    : {cache_results['cache_miss']['time']*1000:.2f} ms")
    print()
    print("   CACHE HIT (data diambil dari cache):")
    print(f"      - Jumlah Query SQL  : {cache_results['cache_hit']['queries']:.0f}")
    print(f"      - Waktu Response    : {cache_results['cache_hit']['time']*1000:.2f} ms")
    print()
    
    cache_time_improvement = ((cache_results['cache_miss']['time'] - cache_results['cache_hit']['time']) / cache_results['cache_miss']['time'] * 100) if cache_results['cache_miss']['time'] > 0 else 0
    
    print("   PENINGKATAN:")
    print(f"      - Pengurangan Query : {cache_results['cache_miss']['queries']:.0f} -> {cache_results['cache_hit']['queries']:.0f} (100%)")
    print(f"      - Percepatan Waktu  : {cache_time_improvement:.1f}%")
    print()
    
    # ============================================
    # BAGIAN 3: INDEXING
    # ============================================
    
    print("=" * 70)
    print("BAGIAN 3: DATABASE INDEXING")
    print("=" * 70)
    print()
    print("Index yang ditambahkan pada model:")
    print()
    print("   Model Course:")
    print("      - title (db_index=True)")
    print("      - Composite index: (title, instructor)")
    print("      - Composite index: (created_at)")
    print()
    print("   Model Lesson:")
    print("      - title (db_index=True)")
    print("      - Composite index: (course, title)")
    print()
    print("   Model Assignment:")
    print("      - title (db_index=True)")
    print("      - deadline (db_index=True)")
    print("      - Composite index: (course, deadline)")
    print()
    print("   Model Submission:")
    print("      - grade (db_index=True)")
    print("      - Composite index: (assignment, student)")
    print("      - Composite index: (submitted_at)")
    print()
    
    _, index_queries, index_time = index_benchmark_filter()
    print("-" * 70)
    print("BENCHMARK FILTER QUERY DENGAN INDEX")
    print("-" * 70)
    print()
    print(f"   Query filter pada kolom ter-index:")
    print(f"      - Jumlah Query SQL  : {len(index_queries)}")
    print(f"      - Waktu Eksekusi    : {index_time*1000:.2f} ms")
    print()
    
    # ============================================
    # BAGIAN 4: RINGKASAN
    # ============================================
    
    print("=" * 70)
    print("BAGIAN 4: RINGKASAN DAN KESIMPULAN")
    print("=" * 70)
    print()
    
    print("-" * 70)
    print("TABEL RINGKASAN OPTIMASI QUERY")
    print("-" * 70)
    print()
    print(f"   {'View':<25} {'Sebelum':<12} {'Sesudah':<12} {'Pengurangan':<15}")
    print(f"   {'-'*25} {'-'*12} {'-'*12} {'-'*15}")
    
    total_before = 0
    total_after = 0
    for r in benchmark_results:
        reduction = r['before_queries'] - r['after_queries']
        pct = (reduction / r['before_queries'] * 100) if r['before_queries'] > 0 else 0
        print(f"   {r['view']:<25} {r['before_queries']:<12} {r['after_queries']:<12} {reduction} ({pct:.0f}%)")
        total_before += r['before_queries']
        total_after += r['after_queries']
    
    print(f"   {'-'*25} {'-'*12} {'-'*12} {'-'*15}")
    total_reduction = total_before - total_after
    total_pct = (total_reduction / total_before * 100) if total_before > 0 else 0
    print(f"   {'TOTAL':<25} {total_before:<12} {total_after:<12} {total_reduction} ({total_pct:.0f}%)")
    print()
    
    print("-" * 70)
    print("KESIMPULAN")
    print("-" * 70)
    print()
    print("   1. OPTIMASI QUERY:")
    print(f"      - Total pengurangan query: {total_reduction} query ({total_pct:.0f}%)")
    print("      - Teknik: select_related(), prefetch_related(), annotate()")
    print()
    print("   2. CACHING:")
    print(f"      - Cache hit menghilangkan 100% query database")
    print(f"      - Peningkatan kecepatan: {cache_time_improvement:.1f}%")
    print()
    print("   3. INDEXING:")
    print("      - 10 index ditambahkan pada 4 model")
    print("      - Mempercepat operasi filter dan join")
    print()
    print("=" * 70)
    print()
    
    # Export to files
    print("-" * 70)
    print("EXPORT LAPORAN")
    print("-" * 70)
    print()
    export_to_csv(benchmark_results)
    export_to_excel(benchmark_results, cache_results)
    export_to_pdf(benchmark_results, cache_results)
    print()
    print("=" * 70)
    print()


if __name__ == '__main__':
    run_benchmark()
