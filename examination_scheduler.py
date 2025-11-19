"""Exam timetable scheduler for generating exam schedules."""
import pandas as pd
import random
from file_manager import FileManager
from excel_sheet_loader import ExcelSheet_Loader
from hub import TARGET_SEMESTERS, DEPARTMENTS, PRE_MID, POST_MID, DAYS

class ExaminationScheduler:
    """Handles scheduling of exams for Pre-Mid and Post-Mid courses."""
    
    def __init__(self, data_frames, timeTable_Scheduler):
        self.dfs = data_frames
        self.schedule_gen = timeTable_Scheduler
        self.exam_classrooms = self._get_exam_classrooms()
        self.faculty_list = self._get_faculty_list()
    
    def get_all_pre_mid_courses(self):
        """Get all Pre-Mid courses from all target semesters."""
        all_pre_mid = []
        
        for semester in TARGET_SEMESTERS:
            # Get all semester courses
            sem_courses_all = ExcelSheet_Loader.get_semester_courses(self.dfs, semester)
            if sem_courses_all.empty:
                continue
            
            # Parse LTPSC
            sem_courses_parsed = ExcelSheet_Loader.parse_ltpsc(sem_courses_all)
            if sem_courses_parsed.empty:
                continue
            
            # Get Pre-Mid courses for each department
            for department in DEPARTMENTS:
                # Filter for department
                if 'Department' in sem_courses_parsed.columns:
                    dept_mask = sem_courses_parsed['Department'].astype(str).str.contains(f"^{department}$", na=False, regex=True)
                    dept_courses = sem_courses_parsed[dept_mask].copy()
                else:
                    dept_courses = sem_courses_parsed.copy()
                
                if dept_courses.empty:
                    continue
                
                # Divide by session
                pre_mid_courses, post_mid_courses = ExcelSheet_Loader.divide_courses_by_session(
                    dept_courses, department, all_sem_courses=sem_courses_parsed
                )
                
                # Add Pre-Mid courses (with semester and department info)
                if not pre_mid_courses.empty:
                    pre_mid_courses = pre_mid_courses.copy()
                    pre_mid_courses['Semester'] = semester
                    pre_mid_courses['Dept_Session'] = f"{department}_{PRE_MID}"
                    all_pre_mid.append(pre_mid_courses)
        
        if not all_pre_mid:
            return pd.DataFrame()
        
        # Combine all Pre-Mid courses
        all_pre_mid_df = pd.concat(all_pre_mid, ignore_index=True)
        
        # Remove duplicates by Course Code (same course in multiple departments)
        if 'Course Code' in all_pre_mid_df.columns:
            all_pre_mid_df = all_pre_mid_df.drop_duplicates(subset=['Course Code'], keep='first').reset_index(drop=True)
        
        return all_pre_mid_df
    
    def get_all_post_mid_courses(self):
        """Get all Post-Mid courses from all target semesters."""
        all_post_mid = []
        
        for semester in TARGET_SEMESTERS:
            # Get all semester courses
            sem_courses_all = ExcelSheet_Loader.get_semester_courses(self.dfs, semester)
            if sem_courses_all.empty:
                continue
            
            # Parse LTPSC
            sem_courses_parsed = ExcelSheet_Loader.parse_ltpsc(sem_courses_all)
            if sem_courses_parsed.empty:
                continue
            
            # Get Post-Mid courses for each department
            for department in DEPARTMENTS:
                # Filter for department
                if 'Department' in sem_courses_parsed.columns:
                    dept_mask = sem_courses_parsed['Department'].astype(str).str.contains(f"^{department}$", na=False, regex=True)
                    dept_courses = sem_courses_parsed[dept_mask].copy()
                else:
                    dept_courses = sem_courses_parsed.copy()
                
                if dept_courses.empty:
                    continue
                
                # Divide by session
                pre_mid_courses, post_mid_courses = ExcelSheet_Loader.divide_courses_by_session(
                    dept_courses, department, all_sem_courses=sem_courses_parsed
                )
                
                # Add Post-Mid courses (with semester and department info)
                if not post_mid_courses.empty:
                    post_mid_courses = post_mid_courses.copy()
                    post_mid_courses['Semester'] = semester
                    post_mid_courses['Dept_Session'] = f"{department}_{POST_MID}"
                    all_post_mid.append(post_mid_courses)
        
        if not all_post_mid:
            return pd.DataFrame()
        
        # Combine all Post-Mid courses
        all_post_mid_df = pd.concat(all_post_mid, ignore_index=True)
        
        # Remove duplicates by Course Code (same course in multiple departments)
        if 'Course Code' in all_post_mid_df.columns:
            all_post_mid_df = all_post_mid_df.drop_duplicates(subset=['Course Code'], keep='first').reset_index(drop=True)
        
        return all_post_mid_df
    
    def _get_exam_classrooms(self):
        """Get list of exam classrooms (non-lab, non-auditorium normal classrooms)."""
        exam_rooms = []
        if not self.schedule_gen or not self.schedule_gen.classrooms:
            return exam_rooms
        
        # Get classroom data to check room types
        classroom_df = self.dfs.get('classroom')
        if classroom_df is None or classroom_df.empty:
            # Fallback: use nonlab_rooms from schedule_gen
            exam_rooms = [room[0] for room in self.schedule_gen.nonlab_rooms if room[0] != 'C004']
            return exam_rooms
        
        # Find room number and type columns
        room_col = None
        type_col = None
        for col in classroom_df.columns:
            col_lower = str(col).lower()
            if room_col is None and any(k in col_lower for k in ['room', 'number', 'name']):
                room_col = col
            if type_col is None and any(k in col_lower for k in ['type', 'category']):
                type_col = col
        
        if room_col is None:
            room_col = classroom_df.columns[0]
        
        # Filter for normal classrooms (not lab, not auditorium)
        for _, row in classroom_df.iterrows():
            room_name = str(row.get(room_col, '')).strip()
            if not room_name:
                continue
            
            room_type = ''
            if type_col:
                room_type = str(row.get(type_col, '')).strip().lower()
            
            # Exclude labs and auditoriums
            if 'lab' in room_type or 'auditorium' in room_type:
                continue
            if 'lab' in room_name.lower() or room_name.upper() == 'C004':
                continue
            
            # Include normal classrooms
            if 'classroom' in room_type or room_name.startswith('C'):
                exam_rooms.append(room_name)
        
        # Remove duplicates and sort
        exam_rooms = sorted(list(set(exam_rooms)))
        return exam_rooms
    
    def _get_faculty_list(self):
        """Get list of faculty names from faculty_availability.xlsx."""
        faculty_list = []
        faculty_df = self.dfs.get('facultyavailability')
        if faculty_df is None or faculty_df.empty:
            # Try alternative key names
            for key in self.dfs.keys():
                if 'faculty' in key.lower():
                    faculty_df = self.dfs[key]
                    break
        
        if faculty_df is None or faculty_df.empty:
            print("WARNING: No faculty availability data found")
            return faculty_list
        
        # Find faculty name column
        faculty_col = None
        for col in faculty_df.columns:
            col_lower = str(col).lower()
            if 'faculty' in col_lower or 'name' in col_lower or 'instructor' in col_lower:
                faculty_col = col
                break
        
        if faculty_col is None:
            faculty_col = faculty_df.columns[0]
        
        # Extract unique faculty names
        faculty_list = faculty_df[faculty_col].dropna().unique().tolist()
        faculty_list = [str(f).strip() for f in faculty_list if str(f).strip()]
        faculty_list = sorted(list(set(faculty_list)))
        
        print(f"Loaded {len(faculty_list)} faculty members for invigilation")
        return faculty_list
    
    def _generate_invigilation_data(self, exam_days, fn_df=None, an_df=None, num_classrooms_per_session=None):
        """Generate invigilation assignments for exam days.
        If fn_df and an_df are provided, calculates classrooms needed based on actual scheduled exams.
        Otherwise uses num_classrooms_per_session (default: adaptive based on days).
        Returns DataFrame with columns: Day, Session, Classroom, Invigilator 1, Invigilator 2"""
        if not self.exam_classrooms:
            print("WARNING: No exam classrooms available for invigilation")
            return pd.DataFrame()
        
        if not self.faculty_list:
            print("WARNING: No faculty available for invigilation")
            return pd.DataFrame()
        
        invigilation_data = []
        sessions = ['FN', 'AN']
        
        # Calculate number of classrooms needed per session
        # If exam dataframes are provided, count actual exams scheduled
        if fn_df is not None and an_df is not None:
            # Count maximum exams on any single day/session
            max_exams_per_session = 0
            for day in exam_days:
                if day in fn_df.columns:
                    fn_courses = fn_df[day].iloc[0] if not fn_df.empty else ''
                    if fn_courses and str(fn_courses).strip():
                        exam_count = len([c.strip() for c in str(fn_courses).split(',') if c.strip()])
                        max_exams_per_session = max(max_exams_per_session, exam_count)
                if day in an_df.columns:
                    an_courses = an_df[day].iloc[0] if not an_df.empty else ''
                    if an_courses and str(an_courses).strip():
                        exam_count = len([c.strip() for c in str(an_courses).split(',') if c.strip()])
                        max_exams_per_session = max(max_exams_per_session, exam_count)
            
            # Use max exams + buffer (at least 2 extra rooms for flexibility)
            num_classrooms_per_session = max(max_exams_per_session + 2, 5)
        elif num_classrooms_per_session is None:
            # Default: adaptive based on number of exam days
            # More days might mean more courses, so scale accordingly
            num_classrooms_per_session = min(max(10, len(exam_days) * 2), len(self.exam_classrooms))
        
        # Ensure we don't exceed available classrooms
        num_classrooms_per_session = min(num_classrooms_per_session, len(self.exam_classrooms))
        
        print(f"    Generating invigilation for {len(exam_days)} days, {num_classrooms_per_session} classrooms per session")
        
        for day in exam_days:
            for session in sessions:
                # Select classrooms for this day/session
                selected_rooms = random.sample(self.exam_classrooms, num_classrooms_per_session)
                
                # Assign 2 invigilators per classroom
                available_faculty = self.faculty_list.copy()
                random.shuffle(available_faculty)
                
                faculty_idx = 0
                for room in selected_rooms:
                    # Get 2 different invigilators
                    invigilator1 = available_faculty[faculty_idx % len(available_faculty)]
                    faculty_idx += 1
                    invigilator2 = available_faculty[faculty_idx % len(available_faculty)]
                    faculty_idx += 1
                    
                    # Ensure different invigilators
                    if invigilator1 == invigilator2 and len(available_faculty) > 1:
                        invigilator2 = available_faculty[(faculty_idx) % len(available_faculty)]
                        faculty_idx += 1
                    
                    invigilation_data.append({
                        'Day': day,
                        'Session': session,
                        'Classroom': room,
                        'Invigilator 1': invigilator1,
                        'Invigilator 2': invigilator2
                    })
        
        invigilation_df = pd.DataFrame(invigilation_data)
        return invigilation_df
    
    def schedule_exams(self, courses_df, num_days=7):
        """Schedule exams across specified number of days.
        Ensures each session (FN/AN) has at most one exam per department per day.
        This means a student from a department will have only one exam per session.
        Creates format with days as columns and all courses distributed.
        Returns two DataFrames: one for FN session, one for AN session."""
        if courses_df.empty:
            return pd.DataFrame(), pd.DataFrame()
        
        # Get unique course codes
        if 'Course Code' not in courses_df.columns:
            return pd.DataFrame(), pd.DataFrame()
        
        # Group courses by department
        # IMPORTANT: Normalize CSE-A and CSE-B to CSE (they are the same department)
        def normalize_department(dept):
            """Normalize department names: CSE-A and CSE-B -> CSE"""
            if not dept:
                return dept
            dept_str = str(dept).strip()
            if dept_str in ['CSE-A', 'CSE-B', 'CSE']:
                return 'CSE'
            return dept_str
        
        courses_by_dept = {}
        # Also create a mapping from course_code to department for quick lookup
        course_to_dept = {}
        if 'Department' in courses_df.columns:
            for _, row in courses_df.iterrows():
                course_code = str(row.get('Course Code', '')).strip()
                dept = str(row.get('Department', '')).strip()
                if course_code and dept:
                    # Normalize department (CSE-A, CSE-B -> CSE)
                    normalized_dept = normalize_department(dept)
                    if normalized_dept not in courses_by_dept:
                        courses_by_dept[normalized_dept] = []
                    if course_code not in courses_by_dept[normalized_dept]:
                        courses_by_dept[normalized_dept].append(course_code)
                    course_to_dept[course_code] = normalized_dept
        else:
            # If no department column, treat all as one group
            all_courses = courses_df['Course Code'].dropna().unique().tolist()
            courses_by_dept['ALL'] = [str(c).strip() for c in all_courses if str(c).strip()]
            for course in courses_by_dept['ALL']:
                course_to_dept[course] = 'ALL'
        
        # Shuffle courses within each department for random distribution
        for dept in courses_by_dept:
            random.shuffle(courses_by_dept[dept])
        
        # Generate exam days list: Saturday, Monday, Tuesday, Wednesday, Thursday, Friday, then repeat weekdays
        base_days = ['Saturday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
        exam_days = []
        for i in range(num_days):
            if i == 0:
                exam_days.append('Saturday')
            elif i == 1:
                exam_days.append('Monday')
            else:
                # After Saturday and Monday, alternate between weekdays
                day_index = ((i - 2) % 5) + 1  # 1-5 for Monday-Friday
                exam_days.append(base_days[day_index])
        
        # Initialize schedule for FN and AN sessions
        # Each session is a dictionary: {day: [course1, course2, ...]}
        fn_schedule = {day: [] for day in exam_days}
        an_schedule = {day: [] for day in exam_days}
        
        # Track which departments already have exams in each session for each day
        # Format: {(day, session): set([dept1, dept2, ...])}
        dept_scheduled = {(day, 'FN'): set() for day in exam_days}
        dept_scheduled.update({(day, 'AN'): set() for day in exam_days})
        
        # Track which course index we're at for each department
        dept_indices = {dept: 0 for dept in courses_by_dept}
        
        # Helper function to normalize department (CSE-A, CSE-B -> CSE)
        def normalize_dept_for_check(dept):
            """Normalize department for checking: CSE-A and CSE-B -> CSE"""
            if not dept:
                return dept
            dept_str = str(dept).strip()
            if dept_str in ['CSE-A', 'CSE-B', 'CSE']:
                return 'CSE'
            return dept_str
        
        # Helper function to check if a department already has an exam in a session on a day
        def dept_has_exam_in_session(day, session, dept):
            normalized_dept = normalize_dept_for_check(dept)
            return normalized_dept in dept_scheduled[(day, session)]
        
        # Helper function to add a course to a session and track the department
        def add_course_to_session(day, session, course, dept):
            normalized_dept = normalize_dept_for_check(dept)
            if session == 'FN':
                fn_schedule[day].append(course)
            else:
                an_schedule[day].append(course)
            dept_scheduled[(day, session)].add(normalized_dept)
        
        # Schedule exams ensuring one course per department per session per day
        # IMPORTANT: Each department can have BOTH FN and AN exams on the same day
        for day_idx, day in enumerate(exam_days):
            # For each day, try to assign courses to BOTH FN and AN for each department
            # This maximizes slot usage: each day provides 2 slots per department
            dept_list = list(courses_by_dept.keys())
            random.shuffle(dept_list)  # Randomize department order
            
            # First pass: Try to assign to FN session for all departments
            for dept in dept_list:
                if dept_indices[dept] >= len(courses_by_dept[dept]):
                    continue  # No more courses for this department
                
                # Check if this department already has an exam in FN session on this day
                if not dept_has_exam_in_session(day, 'FN', dept):
                    course = courses_by_dept[dept][dept_indices[dept]]
                    dept_indices[dept] += 1
                    add_course_to_session(day, 'FN', course, dept)
            
            # Second pass: Try to assign to AN session for all departments (can be same day as FN)
            for dept in dept_list:
                if dept_indices[dept] >= len(courses_by_dept[dept]):
                    continue  # No more courses for this department
                
                # Check if this department already has an exam in AN session on this day
                if not dept_has_exam_in_session(day, 'AN', dept):
                    course = courses_by_dept[dept][dept_indices[dept]]
                    dept_indices[dept] += 1
                    add_course_to_session(day, 'AN', course, dept)
        
        # After ensuring one per department per session per day, distribute remaining courses
        # Calculate remaining courses per department
        remaining_by_dept = {}
        for dept in courses_by_dept:
            remaining = len(courses_by_dept[dept]) - dept_indices[dept]
            if remaining > 0:
                remaining_by_dept[dept] = courses_by_dept[dept][dept_indices[dept]:]
        
        # Distribute remaining courses across days and sessions
        # IMPORTANT: Ensure no department has more than one exam per session per day
        if remaining_by_dept:
            all_remaining = []
            for dept, courses in remaining_by_dept.items():
                for course in courses:
                    all_remaining.append((dept, course))
            
            random.shuffle(all_remaining)
            
            # Distribute remaining courses, ensuring constraint is maintained
            for idx, (dept, course) in enumerate(all_remaining):
                # Try to find a day and session where this department doesn't have an exam yet
                assigned = False
                
                # Systematically check all day/session combinations
                # Create list of all possible (day, session) combinations
                all_combinations = []
                for day in exam_days:
                    all_combinations.append((day, 'FN'))
                    all_combinations.append((day, 'AN'))
                
                # Shuffle for random distribution
                random.shuffle(all_combinations)
                
                # Try each combination
                for day, session in all_combinations:
                    # Check if this department already has an exam in this session on this day
                    if not dept_has_exam_in_session(day, session, dept):
                        add_course_to_session(day, session, course, dept)
                        assigned = True
                        break
                
                # If we couldn't assign, it means all slots for this department are full
                if not assigned:
                    # Count how many slots are already used for this department
                    used_slots = 0
                    for day in exam_days:
                        if dept_has_exam_in_session(day, 'FN', dept):
                            used_slots += 1
                        if dept_has_exam_in_session(day, 'AN', dept):
                            used_slots += 1
                    
                    total_slots = len(exam_days) * 2  # 2 sessions per day
                    print(f"      WARNING: Could not assign remaining course {course} from {dept} ({used_slots}/{total_slots} slots already used)")
        
        # Create DataFrames with days as columns
        # FN Session DataFrame
        fn_data = {}
        for day in exam_days:
            courses = fn_schedule.get(day, [])
            if courses:
                fn_data[day] = [', '.join([str(c) for c in courses])]
            else:
                fn_data[day] = ['']
        
        fn_df = pd.DataFrame(fn_data)
        
        # AN Session DataFrame
        an_data = {}
        for day in exam_days:
            courses = an_schedule.get(day, [])
            if courses:
                an_data[day] = [', '.join([str(c) for c in courses])]
            else:
                an_data[day] = ['']
        
        an_df = pd.DataFrame(an_data)
        
        return fn_df, an_df
    
    def _format_worksheet(self, worksheet, has_index=False, start_row=1):
        """Format worksheet to ensure all text is clearly visible."""
        try:
            from openpyxl.styles import Alignment, Font
            from openpyxl.utils import get_column_letter
            
            max_row = worksheet.max_row
            max_col = worksheet.max_column
            
            if max_row == 0 or max_col == 0:
                return
            
            # Format header row
            header_font = Font(bold=True, size=11)
            header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            
            # Calculate column widths
            column_widths = {}
            for col_idx in range(1, max_col + 1):
                col_letter = get_column_letter(col_idx)
                max_length = 0
                
                for row_idx in range(1, max_row + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    if cell.value is not None:
                        cell_value = str(cell.value)
                        max_length = max(max_length, len(cell_value))
                
                # Set appropriate width
                if max_length > 30:
                    column_widths[col_letter] = min(max(20, max_length * 0.6), 50)
                else:
                    column_widths[col_letter] = min(max(15, max_length * 1.2), 35)
            
            # Apply formatting
            for row_idx in range(1, max_row + 1):
                for col_idx in range(1, max_col + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    col_letter = get_column_letter(col_idx)
                    
                    if row_idx == start_row:
                        cell.font = header_font
                        cell.alignment = header_alignment
                    else:
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    
                    if col_letter in column_widths:
                        worksheet.column_dimensions[col_letter].width = column_widths[col_letter]
            
            # Set row heights
            if start_row <= max_row:
                worksheet.row_dimensions[start_row].height = 30
            
            for row_idx in range(start_row + 1, max_row + 1):
                worksheet.row_dimensions[row_idx].height = 25
                
        except Exception as e:
            print(f"    WARNING: Could not format worksheet: {e}")
    
    def _format_exam_worksheet(self, worksheet):
        """Format exam worksheet with FN and AN sections."""
        try:
            from openpyxl.styles import Alignment, Font
            from openpyxl.utils import get_column_letter
            
            max_row = worksheet.max_row
            max_col = worksheet.max_column
            
            if max_row == 0 or max_col == 0:
                return
            
            # Format headers (FN and AN section headers)
            header_font = Font(bold=True, size=12)
            section_font = Font(bold=True, size=11)
            cell_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            left_alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            
            # Calculate column widths
            column_widths = {}
            for col_idx in range(1, max_col + 1):
                col_letter = get_column_letter(col_idx)
                max_length = 0
                
                for row_idx in range(1, max_row + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    if cell.value is not None:
                        cell_value = str(cell.value)
                        max_length = max(max_length, len(cell_value))
                
                # First column (labels) - narrower
                if col_idx == 1:
                    column_widths[col_letter] = max(20, min(max_length * 1.1, 30))
                else:
                    # Day columns - wider for course codes
                    column_widths[col_letter] = max(15, min(max_length * 0.8, 40))
            
            # Apply formatting
            for row_idx in range(1, max_row + 1):
                for col_idx in range(1, max_col + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    col_letter = get_column_letter(col_idx)
                    
                    cell_value = str(cell.value) if cell.value is not None else ''
                    
                    # Format section headers (FN and AN rows)
                    if 'FN:' in cell_value or 'AN:' in cell_value:
                        cell.font = section_font
                        cell.alignment = left_alignment
                    # Format day/date headers
                    elif row_idx in [2, 3, 6, 7] and col_idx > 1:
                        cell.font = Font(bold=True, size=10)
                        cell.alignment = cell_alignment
                    # Format course code cells
                    elif row_idx in [4, 8] and col_idx > 1:
                        cell.alignment = cell_alignment
                        # Set appropriate height for wrapped text
                        if cell_value:
                            lines = len(cell_value.split(','))
                            worksheet.row_dimensions[row_idx].height = max(25, 20 * lines)
                    # Format first column (labels)
                    elif col_idx == 1:
                        if 'Course Code' in cell_value:
                            cell.font = Font(bold=True, size=10)
                        cell.alignment = left_alignment
                    else:
                        cell.alignment = cell_alignment
                    
                    # Apply column width
                    if col_letter in column_widths:
                        worksheet.column_dimensions[col_letter].width = column_widths[col_letter]
            
            # Set row heights
            worksheet.row_dimensions[1].height = 25  # FN header
            worksheet.row_dimensions[2].height = 25  # FN Day row
            worksheet.row_dimensions[3].height = 25  # FN Date row
            worksheet.row_dimensions[4].height = 30  # FN Course codes (adjustable)
            worksheet.row_dimensions[5].height = 10  # Separator
            worksheet.row_dimensions[6].height = 25  # AN header
            worksheet.row_dimensions[7].height = 25  # AN Day row
            worksheet.row_dimensions[8].height = 25  # AN Date row
            worksheet.row_dimensions[9].height = 30  # AN Course codes (adjustable)
                
        except Exception as e:
            print(f"    WARNING: Could not format exam worksheet: {e}")
    
    def _create_exam_sheet(self, fn_df, an_df, exam_days):
        """Create a formatted exam sheet with FN and AN sections."""
        from datetime import datetime, timedelta
        import calendar
        
        # Find next Saturday from today (or use a fixed start date)
        # For now, use a sample date range (Sept 20, 2025 onwards)
        start_date = datetime(2025, 9, 20)  # Saturday, Sept 20, 2025
        
        # Create dates for each day
        dates = []
        current_date = start_date
        day_names_short = ['Sat', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Mon']
        day_names_full = ['Saturday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Monday']
        
        day_to_date = {}
        current_date = start_date
        
        for i, day in enumerate(exam_days):
            if i == 0:
                # First day (Saturday)
                day_to_date[day] = start_date
                current_date = start_date
            else:
                # Calculate days to add based on previous day
                prev_day = exam_days[i-1]
                if prev_day == 'Saturday':
                    days_to_add = 2  # Skip Sunday
                elif prev_day == 'Friday':
                    days_to_add = 3  # Skip weekend
                elif prev_day == 'Monday' and i > 1:
                    # If previous Monday was not first, calculate normally
                    days_to_add = 1
                else:
                    days_to_add = 1
                
                current_date += timedelta(days=days_to_add)
                day_to_date[day] = current_date
        
        # Create combined sheet structure
        # Section 1: FN (10:00 AM - 11:30 AM)
        fn_rows = []
        
        # FN Header
        fn_header = ['FN: 10:00 AM to 11:30 AM']
        for day in exam_days:
            fn_header.append('')
        fn_rows.append(fn_header)
        
        # FN Day row
        fn_day_row = ['']
        for day in exam_days:
            fn_day_row.append(day)
        fn_rows.append(fn_day_row)
        
        # FN Date row
        fn_date_row = ['']
        for day in exam_days:
            date = day_to_date[day]
            fn_date_row.append(date.strftime('%d-%m-%Y'))
        fn_rows.append(fn_date_row)
        
        # FN Course codes row
        fn_course_row = ['Course Code']
        for day in exam_days:
            if day in fn_df.columns and not fn_df.empty:
                courses = fn_df[day].iloc[0] if len(fn_df[day]) > 0 else ''
                fn_course_row.append(courses if courses else '')
            else:
                fn_course_row.append('')
        fn_rows.append(fn_course_row)
        
        # Empty row separator
        fn_rows.append([''] * (len(exam_days) + 1))
        
        # Section 2: AN (03:00 PM - 04:30 PM)
        an_rows = []
        
        # AN Header
        an_header = ['AN: 03:00 PM to 04:30 PM']
        for day in exam_days:
            an_header.append('')
        an_rows.append(an_header)
        
        # AN Day row
        an_day_row = ['']
        for day in exam_days:
            an_day_row.append(day)
        an_rows.append(an_day_row)
        
        # AN Date row
        an_date_row = ['']
        for day in exam_days:
            date = day_to_date[day]
            an_date_row.append(date.strftime('%d-%m-%Y'))
        an_rows.append(an_date_row)
        
        # AN Course codes row
        an_course_row = ['Course Code']
        for day in exam_days:
            if day in an_df.columns and not an_df.empty:
                courses = an_df[day].iloc[0] if len(an_df[day]) > 0 else ''
                an_course_row.append(courses if courses else '')
            else:
                an_course_row.append('')
        an_rows.append(an_course_row)
        
        # Combine all rows
        all_rows = fn_rows + an_rows
        
        # Create DataFrame
        # Find max columns
        max_cols = max(len(row) for row in all_rows) if all_rows else len(exam_days) + 1
        
        # Pad rows to same length
        padded_rows = []
        for row in all_rows:
            padded_row = row + [''] * (max_cols - len(row))
            padded_rows.append(padded_row)
        
        # Create column names
        column_names = [''] + [f'Day_{i}' for i in range(1, max_cols)]
        
        df = pd.DataFrame(padded_rows, columns=column_names[:max_cols])
        return df
    
    def export_exam_timetable(self):
        """Export exam timetable to Excel file with FN and AN sections."""
        print("\n" + "="*80)
        print("GENERATING EXAM TIMETABLE")
        print("="*80)
        
        filename = "exam_timetable.xlsx"
        filepath = FileManager.get_output_path(filename)
        
        try:
            # Get all Pre-Mid and Post-Mid courses
            print("\nCollecting Pre-Mid courses...")
            pre_mid_courses = self.get_all_pre_mid_courses()
            print(f"Found {len(pre_mid_courses)} unique Pre-Mid courses")
            
            print("\nCollecting Post-Mid courses...")
            post_mid_courses = self.get_all_post_mid_courses()
            print(f"Found {len(post_mid_courses)} unique Post-Mid courses")
            
            # Calculate required number of exam days based on courses per department
            def calculate_required_days(courses_df):
                """Calculate minimum days needed based on max courses per department.
                Normalizes CSE-A and CSE-B to CSE for counting."""
                if courses_df.empty or 'Department' not in courses_df.columns:
                    return 7  # Default
                
                # Normalize department function
                def normalize_dept(dept):
                    if not dept:
                        return dept
                    dept_str = str(dept).strip()
                    if dept_str in ['CSE-A', 'CSE-B', 'CSE']:
                        return 'CSE'
                    return dept_str
                
                # Count courses per department (normalized)
                dept_course_counts = {}
                for _, row in courses_df.iterrows():
                    dept = str(row.get('Department', '')).strip()
                    if dept:
                        normalized_dept = normalize_dept(dept)
                        dept_course_counts[normalized_dept] = dept_course_counts.get(normalized_dept, 0) + 1
                
                if not dept_course_counts:
                    return 7  # Default
                
                # Each department can have 2 exams per day (FN + AN)
                # So we need at least ceil(max_courses / 2) days
                max_courses = max(dept_course_counts.values())
                required_days = (max_courses + 1) // 2  # Ceiling division
                
                # Add buffer days (at least 7, or more if needed)
                num_days = max(7, required_days + 2)  # Add 2 buffer days
                
                print(f"  Calculated required exam days: {num_days} (max courses per dept: {max_courses})")
                return num_days
            
            # Calculate days for Pre-Mid and Post-Mid separately
            pre_mid_days = calculate_required_days(pre_mid_courses)
            post_mid_days = calculate_required_days(post_mid_courses)
            
            # Use the maximum of both
            num_days = max(pre_mid_days, post_mid_days)
            
            # Generate exam days list (Saturday, Monday, Tuesday, Wednesday, Thursday, Friday, then repeat Monday...)
            base_days = ['Saturday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
            exam_days = []
            for i in range(num_days):
                if i == 0:
                    exam_days.append('Saturday')
                elif i == 1:
                    exam_days.append('Monday')
                else:
                    # After Saturday and Monday, alternate between weekdays
                    day_index = ((i - 2) % 5) + 1  # 1-5 for Monday-Friday
                    exam_days.append(base_days[day_index])
            
            print(f"\nUsing {num_days} exam days: {', '.join(exam_days)}")
            
            # Schedule exams (returns FN and AN DataFrames)
            print("\nScheduling Mid-Semester exams (Pre-Mid courses)...")
            mid_fn_df, mid_an_df = self.schedule_exams(pre_mid_courses, num_days=num_days)
            
            print("\nScheduling End-Semester exams (Post-Mid courses)...")
            end_fn_df, end_an_df = self.schedule_exams(post_mid_courses, num_days=num_days)
            
            # Create Excel writer
            writer = pd.ExcelWriter(filepath, engine='openpyxl')
            
            try:
                with writer as w:
                    # Create Mid-Semester sheet
                    if not mid_fn_df.empty or not mid_an_df.empty:
                        mid_sem_sheet = self._create_exam_sheet(mid_fn_df, mid_an_df, exam_days)
                        mid_sem_sheet.to_excel(w, sheet_name='mid sem', index=False, header=False)
                        print(f"  Written Mid-Semester schedule with {len(pre_mid_courses)} courses")
                    else:
                        # Create empty sheet
                        empty_df = pd.DataFrame(columns=exam_days)
                        empty_df.to_excel(w, sheet_name='mid sem', index=False)
                        print("  WARNING: No Pre-Mid courses found - created empty Mid-Semester sheet")
                    
                    # Create End-Semester sheet
                    if not end_fn_df.empty or not end_an_df.empty:
                        end_sem_sheet = self._create_exam_sheet(end_fn_df, end_an_df, exam_days)
                        end_sem_sheet.to_excel(w, sheet_name='end sem', index=False, header=False)
                        print(f"  Written End-Semester schedule with {len(post_mid_courses)} courses")
                    else:
                        # Create empty sheet
                        empty_df = pd.DataFrame(columns=exam_days)
                        empty_df.to_excel(w, sheet_name='end sem', index=False)
                        print("  WARNING: No Post-Mid courses found - created empty End-Semester sheet")
                    
                    # Format worksheets
                    try:
                        # Format mid sem sheet
                        ws_mid = w.sheets['mid sem']
                        self._format_exam_worksheet(ws_mid)
                        
                        # Format end sem sheet
                        ws_end = w.sheets['end sem']
                        self._format_exam_worksheet(ws_end)
                        
                        print("  Applied formatting to worksheets")
                    except Exception as e:
                        print(f"  WARNING: Could not format worksheets: {e}")
                    
                    # Create Invigilation Data sheet
                    invigilation_df = pd.DataFrame()
                    try:
                        print("\nGenerating Invigilation Data...")
                        # Combine mid and end semester schedules to calculate total classrooms needed
                        # Merge FN and AN schedules from both mid and end semesters
                        def combine_exam_schedules(df1, df2):
                            """Combine two exam schedule dataframes, merging courses for same days."""
                            if df1.empty and df2.empty:
                                return pd.DataFrame()
                            if df1.empty:
                                return df2.copy()
                            if df2.empty:
                                return df1.copy()
                            
                            combined = df1.copy()
                            for day in exam_days:
                                if day in df2.columns:
                                    day_courses_1 = str(combined[day].iloc[0]).strip() if day in combined.columns and not combined.empty else ''
                                    day_courses_2 = str(df2[day].iloc[0]).strip() if not df2.empty else ''
                                    
                                    if day_courses_1 and day_courses_2:
                                        # Merge courses, avoiding duplicates
                                        courses_1 = [c.strip() for c in day_courses_1.split(',') if c.strip()]
                                        courses_2 = [c.strip() for c in day_courses_2.split(',') if c.strip()]
                                        all_courses = list(set(courses_1 + courses_2))  # Remove duplicates
                                        combined[day] = [', '.join(all_courses)]
                                    elif day_courses_2:
                                        combined[day] = df2[day]
                            
                            return combined
                        
                        # Combine schedules
                        combined_fn_df = combine_exam_schedules(mid_fn_df, end_fn_df)
                        combined_an_df = combine_exam_schedules(mid_an_df, end_an_df)
                        
                        # Generate invigilation data using combined schedules
                        invigilation_df = self._generate_invigilation_data(
                            exam_days, 
                            fn_df=combined_fn_df if not combined_fn_df.empty else None,
                            an_df=combined_an_df if not combined_an_df.empty else None
                        )
                        if not invigilation_df.empty:
                            invigilation_df.to_excel(w, sheet_name='Invigilation Data', index=False)
                            print(f"  Created Invigilation Data sheet with {len(invigilation_df)} assignments")
                            print(f"    - {len(self.exam_classrooms)} exam classrooms available")
                            print(f"    - {len(self.faculty_list)} faculty available")
                            
                            # Format invigilation sheet
                            try:
                                ws_invig = w.sheets['Invigilation Data']
                                self._format_worksheet(ws_invig, has_index=False, start_row=1)
                                print("  Applied formatting to Invigilation Data sheet")
                            except Exception as e:
                                print(f"  WARNING: Could not format Invigilation Data sheet: {e}")
                        else:
                            print("  WARNING: Could not generate invigilation data")
                    except Exception as e:
                        print(f"  WARNING: Could not create Invigilation Data sheet: {e}")
                        import traceback
                        traceback.print_exc()
                
                print(f"\nSUCCESS: Created {filename}")
                print(f"  - Mid-Semester sheet: {len(pre_mid_courses)} courses distributed")
                print(f"  - End-Semester sheet: {len(post_mid_courses)} courses distributed")
                if not invigilation_df.empty:
                    print(f"  - Invigilation Data sheet: {len(invigilation_df)} assignments")
                print(f"  - File saved in: {FileManager.OUTPUT_DIR}")
                
                return True
                
            except Exception as e:
                print(f"ERROR: Could not write to Excel file: {e}")
                import traceback
                traceback.print_exc()
                return False
                
        except Exception as e:
            print(f"ERROR: Could not create exam timetable: {e}")
            import traceback
            traceback.print_exc()
            return False

