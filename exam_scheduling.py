import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime, timedelta
import os
from collections import defaultdict

class ExamSchedulerSystem:
    def __init__(self, student_file, classroom_file, exam_config_file, invigilator_file):
        """Initialize the exam scheduler system"""
        self.student_file = student_file
        self.classroom_file = classroom_file
        self.exam_config_file = exam_config_file
        self.invigilator_file = invigilator_file
        
        self.students_df = None
        self.classrooms_df = None
        self.exam_config_df = None
        self.invigilators_df = None
        
        self.exam_schedule = []
        self.seating_plans = {}
        self.invigilator_assignments = {}
        
        self.students_per_room = 48
        self.allowed_capacities = [96, 78]
        self.allowed_prefix = 'C'
        self.excluded_prefix = 'L'
    
    def load_data(self):
        """Load all data from Excel files"""
        try:
            # Load student data
            self.students_df = pd.read_excel(self.student_file)
            print(f"✓ Loaded {len(self.students_df)} students")
            
            # Load classroom data and filter
            classrooms_temp = pd.read_excel(self.classroom_file)
            classrooms_temp.columns = classrooms_temp.columns.str.lower().str.strip()
            
            room_col = next((col for col in classrooms_temp.columns if 'room' in col or 'class' in col), None)
            cap_col = next((col for col in classrooms_temp.columns if 'cap' in col or 'seat' in col), None)
            
            classrooms_temp[room_col] = classrooms_temp[room_col].astype(str).str.strip()
            classrooms_temp[cap_col] = pd.to_numeric(classrooms_temp[cap_col], errors='coerce')
            
            # Filter classrooms
            self.classrooms_df = classrooms_temp[
                (classrooms_temp[cap_col].isin(self.allowed_capacities)) &
                (classrooms_temp[room_col].str.upper().str.startswith(self.allowed_prefix)) &
                (~classrooms_temp[room_col].str.upper().str.startswith(self.excluded_prefix))
            ].copy()
            
            print(f"✓ Loaded {len(self.classrooms_df)} classrooms")
            
            # Load exam configuration
            self.exam_config_df = pd.read_excel(self.exam_config_file)
            print(f"✓ Loaded exam configuration")
            
            # Load invigilators
            self.invigilators_df = pd.read_excel(self.invigilator_file)
            print(f"✓ Loaded {len(self.invigilators_df)} invigilators")
            
            return True
        except Exception as e:
            print(f"✗ Error loading data: {e}")
            return False
    
    def prepare_data(self):
        """Prepare and clean data"""
        # Standardize student data
        self.students_df.columns = self.students_df.columns.str.lower().str.strip()
        
        roll_col = next((col for col in self.students_df.columns if 'roll' in col), None)
        sem_col = next((col for col in self.students_df.columns if 'sem' in col), None)
        branch_col = next((col for col in self.students_df.columns if 'branch' in col or 'dept' in col), None)
        
        if roll_col:
            self.students_df.rename(columns={roll_col: 'roll_no'}, inplace=True)
        if sem_col:
            self.students_df.rename(columns={sem_col: 'semester'}, inplace=True)
        if branch_col:
            self.students_df.rename(columns={branch_col: 'branch'}, inplace=True)
        
        self.students_df['semester'] = pd.to_numeric(self.students_df['semester'], errors='coerce')
        self.students_df.dropna(subset=['roll_no'], inplace=True)
        self.students_df.sort_values(['semester', 'roll_no'], inplace=True)
        
        # Standardize classroom data
        self.classrooms_df.columns = self.classrooms_df.columns.str.lower().str.strip()
        room_col = next((col for col in self.classrooms_df.columns if 'room' in col or 'class' in col), None)
        cap_col = next((col for col in self.classrooms_df.columns if 'cap' in col or 'seat' in col), None)
        
        if room_col:
            self.classrooms_df.rename(columns={room_col: 'room_name'}, inplace=True)
        if cap_col:
            self.classrooms_df.rename(columns={cap_col: 'capacity'}, inplace=True)
        
        self.classrooms_df.sort_values('room_name', inplace=True)
        
        # Standardize exam config
        self.exam_config_df.columns = self.exam_config_df.columns.str.lower().str.strip()
        
        # Standardize invigilator data
        if self.invigilators_df is not None:
            self.invigilators_df.columns = self.invigilators_df.columns.str.lower().str.strip()
            name_col = next((col for col in self.invigilators_df.columns if 'name' in col), None)
            if name_col:
                self.invigilators_df.rename(columns={name_col: 'name'}, inplace=True)
        
        print("\n✓ Data preparation complete")
        print(f"  - Semesters: {sorted(self.students_df['semester'].dropna().unique())}")
        print(f"  - Selected classrooms: {', '.join(self.classrooms_df['room_name'].astype(str).tolist())}")
        if self.invigilators_df is not None:
            print(f"  - Available invigilators: {len(self.invigilators_df)}")
    
    def generate_exam_schedule(self):
        """Generate exam schedule from exam_data.xlsx with validation"""
        print("\n📅 Generating exam schedule...")
        
        # Standardize column names
        self.exam_config_df.columns = self.exam_config_df.columns.str.lower().str.strip()
        
        # Check what columns exist
        print(f"   Exam data columns: {list(self.exam_config_df.columns)}")
        
        # Find relevant columns
        date_col = next((col for col in self.exam_config_df.columns if 'date' in col), None)
        time_col = next((col for col in self.exam_config_df.columns if 'time' in col or 'slot' in col), None)
        subject_code_col = next((col for col in self.exam_config_df.columns if 'code' in col or 'subject' in col.split('_')[0]), None)
        subject_name_col = next((col for col in self.exam_config_df.columns if 'name' in col or 'title' in col), None)
        sem_col = next((col for col in self.exam_config_df.columns if 'sem' in col), None)
        
        if not date_col:
            print("⚠ No date column found, using current date")
        
        # Track semester-date-slot combinations
        semester_schedule = {}
        same_day_exams = {}
        conflicts_found = []
        
        for idx, row in self.exam_config_df.iterrows():
            # Extract exam information
            exam_date = pd.to_datetime(row[date_col]) if date_col else datetime.now()
            slot = str(row[time_col]) if time_col else 'Morning'
            
            # Get subject info
            if subject_code_col:
                subject_code = str(row[subject_code_col])
            else:
                subject_code = f"SUB{idx+1}"
            
            if subject_name_col:
                subject_name = str(row[subject_name_col])
            else:
                subject_name = subject_code
            
            if sem_col:
                semester = int(row[sem_col]) if pd.notna(row[sem_col]) else 1
            else:
                semester = 1
            
            # Check for conflicts
            date_str = exam_date.strftime('%Y-%m-%d') if isinstance(exam_date, datetime) else str(exam_date)
            
            if semester not in semester_schedule:
                semester_schedule[semester] = {}
            
            if date_str not in semester_schedule[semester]:
                semester_schedule[semester][date_str] = []
            
            # Check if this semester already has an exam at this date-slot combination
            if slot in semester_schedule[semester][date_str]:
                conflicts_found.append({
                    'semester': semester,
                    'date': date_str,
                    'slot': slot,
                    'subject_code': subject_code,
                    'subject_name': subject_name
                })
                print(f"⚠ CONFLICT: Semester {semester} already has exam on {date_str} {slot}")
                print(f"   Conflicting subject: {subject_code} - {subject_name}")
                continue
            
            # Add to schedule
            semester_schedule[semester][date_str].append(slot)
            
            # Track same-day exams for warning
            if semester not in same_day_exams:
                same_day_exams[semester] = {}
            if date_str not in same_day_exams[semester]:
                same_day_exams[semester][date_str] = []
            same_day_exams[semester][date_str].append(f"{subject_code} ({slot})")
            
            # Get students for this semester
            sem_students = self.students_df[self.students_df['semester'] == semester]
            
            self.exam_schedule.append({
                'date': date_str,
                'slot': slot,
                'subject_code': subject_code,
                'subject_name': subject_name,
                'semester': semester,
                'total_students': len(sem_students),
                'room_invigilators': {}  # Will store {room_name: [inv1, inv2]}
            })
        
        print(f"✓ Generated schedule for {len(self.exam_schedule)} exams")
        
        if conflicts_found:
            print(f"\n⚠ WARNING: {len(conflicts_found)} scheduling conflicts detected and skipped!")
            print("   Same semester cannot have multiple exams at SAME date and SAME time slot")
            print("\n   Conflicting entries:")
            for conflict in conflicts_found:
                print(f"   - Sem {conflict['semester']}: {conflict['subject_code']} on {conflict['date']} {conflict['slot']}")
        
        # Show same-day exams
        print("\n📊 Schedule Summary:")
        for sem in sorted(semester_schedule.keys()):
            total_slots = sum(len(slots) for slots in semester_schedule[sem].values())
            print(f"   Semester {sem}: {total_slots} exams")
            
            for date, exams in same_day_exams.get(sem, {}).items():
                if len(exams) > 1:
                    print(f"      └─ {date}: {len(exams)} exams - {', '.join(exams)}")
        
        return len(conflicts_found) == 0
    
    def assign_invigilators(self):
        """Assign exactly 2 invigilators per classroom with equal distribution"""
        if self.invigilators_df is None or len(self.invigilators_df) == 0:
            print("\n⚠ No invigilators available")
            return
        
        print("\n👥 Assigning invigilators...")
        
        # Get invigilator names
        invigilator_list = self.invigilators_df['name'].tolist() if 'name' in self.invigilators_df.columns else []
        
        if len(invigilator_list) == 0:
            print("⚠ No invigilator names found")
            return
        
        # Track invigilator assignments for workload distribution
        invigilator_duty_count = {inv: 0 for inv in invigilator_list}
        
        # Sort exams by date and slot
        sorted_exams = sorted(self.exam_schedule, key=lambda x: (x['date'], x['slot']))
        
        for exam in sorted_exams:
            # Calculate number of rooms needed
            num_students = exam['total_students']
            num_rooms = (num_students + self.students_per_room - 1) // self.students_per_room
            num_rooms = min(num_rooms, len(self.classrooms_df))
            
            # Get rooms for this exam
            exam_rooms = self.classrooms_df.head(num_rooms)['room_name'].tolist()
            
            # Assign exactly 2 invigilators per room
            room_invigilators = {}
            
            for room in exam_rooms:
                # Sort invigilators by current duty count (assign least loaded first)
                sorted_invs = sorted(invigilator_list, key=lambda x: invigilator_duty_count[x])
                
                # Assign 2 invigilators to this room
                inv1 = sorted_invs[0]
                inv2 = sorted_invs[1] if len(sorted_invs) > 1 else sorted_invs[0]
                
                room_invigilators[room] = [inv1, inv2]
                
                # Update duty counts
                invigilator_duty_count[inv1] += 1
                if inv2 != inv1:
                    invigilator_duty_count[inv2] += 1
            
            # Store room-wise invigilator assignments
            exam['room_invigilators'] = room_invigilators
        
        print(f"✓ Assigned invigilators to {len(self.exam_schedule)} exams")
        
        # Show workload distribution
        print("\n📊 Invigilator Workload Distribution:")
        sorted_workload = sorted(invigilator_duty_count.items(), key=lambda x: x[1], reverse=True)
        for inv, count in sorted_workload:
            print(f"   {inv}: {count} duties")
        
        # Calculate statistics
        duty_counts = list(invigilator_duty_count.values())
        avg_duties = sum(duty_counts) / len(duty_counts) if duty_counts else 0
        max_duties = max(duty_counts) if duty_counts else 0
        min_duties = min(duty_counts) if duty_counts else 0
        print(f"\n   Average: {avg_duties:.1f} duties")
        print(f"   Range: {min_duties} - {max_duties} duties")
    
    def generate_invigilator_duty_report(self):
        """Generate separate Excel file with room-wise invigilator assignments"""
        print(f"\n👥 Generating invigilator duty report...")
        
        output_file = "Invigilator_Duty_Report.xlsx"
        
        # Check if file exists
        if os.path.exists(output_file):
            try:
                os.rename(output_file, output_file)
            except OSError:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                output_file = f"Invigilator_Duty_Report_{timestamp}.xlsx"
        
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Invigilator Duties"
        
        # Styles
        title_font = Font(bold=True, size=16)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        alt_row_fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")
        thick_border = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='medium'),
            bottom=Side(style='medium')
        )
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Title
        sheet.merge_cells('A1:G1')
        sheet['A1'] = 'INVIGILATOR DUTY ROSTER'
        sheet['A1'].font = title_font
        sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        sheet.row_dimensions[1].height = 30
        
        # Headers
        headers = ['Date', 'Day', 'Time/Slot', 'Course Code', 'Semester', 'Room', 'Invigilators']
        for col_idx, header in enumerate(headers, start=1):
            cell = sheet.cell(row=3, column=col_idx)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.border = thick_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        sheet.row_dimensions[3].height = 25
        
        # Collect all duty assignments
        duty_data = []
        for exam in sorted(self.exam_schedule, key=lambda x: (x['date'], x['slot'])):
            exam_date = datetime.strptime(exam['date'], '%Y-%m-%d')
            day_name = exam_date.strftime('%A')
            
            for room, invigilators in exam['room_invigilators'].items():
                duty_data.append({
                    'date': exam['date'],
                    'day': day_name,
                    'slot': exam['slot'],
                    'code': exam['subject_code'],
                    'semester': exam['semester'],
                    'room': room,
                    'inv1': invigilators[0],
                    'inv2': invigilators[1]
                })
        
        # Fill data
        row_idx = 4
        current_exam = None
        
        for duty in duty_data:
            exam_key = (duty['date'], duty['slot'], duty['code'])
            
            # Add spacing between different exams
            if current_exam and current_exam != exam_key:
                row_idx += 1
            
            current_exam = exam_key
            
            # Date
            cell = sheet.cell(row=row_idx, column=1)
            cell.value = duty['date']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Day
            cell = sheet.cell(row=row_idx, column=2)
            cell.value = duty['day']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Slot
            cell = sheet.cell(row=row_idx, column=3)
            cell.value = duty['slot']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Course Code
            cell = sheet.cell(row=row_idx, column=4)
            cell.value = duty['code']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font = Font(bold=True)
            
            # Semester
            cell = sheet.cell(row=row_idx, column=5)
            cell.value = duty['semester']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Room
            cell = sheet.cell(row=row_idx, column=6)
            cell.value = duty['room']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font = Font(bold=True, size=10)
            
            # Invigilators
            cell = sheet.cell(row=row_idx, column=7)
            cell.value = f"{duty['inv1']}, {duty['inv2']}"
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='left', vertical='center')
            
            # Alternate row coloring
            if row_idx % 2 == 0:
                for col in range(1, 8):
                    sheet.cell(row=row_idx, column=col).fill = alt_row_fill
            
            sheet.row_dimensions[row_idx].height = 20
            row_idx += 1
        
        # Adjust column widths
        sheet.column_dimensions['A'].width = 12
        sheet.column_dimensions['B'].width = 12
        sheet.column_dimensions['C'].width = 15
        sheet.column_dimensions['D'].width = 15
        sheet.column_dimensions['E'].width = 10
        sheet.column_dimensions['F'].width = 12
        sheet.column_dimensions['G'].width = 40
        
        # Add summary statistics on a new sheet
        summary_sheet = wb.create_sheet("Summary")
        summary_sheet.merge_cells('A1:C1')
        summary_sheet['A1'] = 'INVIGILATOR WORKLOAD SUMMARY'
        summary_sheet['A1'].font = title_font
        summary_sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        summary_sheet.row_dimensions[1].height = 30
        
        # Calculate duty count per invigilator
        invigilator_duties = defaultdict(int)
        for duty in duty_data:
            invigilator_duties[duty['inv1']] += 1
            if duty['inv2'] != duty['inv1']:
                invigilator_duties[duty['inv2']] += 1
        
        # Headers for summary
        summary_sheet['A3'] = 'Invigilator Name'
        summary_sheet['B3'] = 'Total Duties'
        summary_sheet['C3'] = 'Percentage'
        
        for col in ['A', 'B', 'C']:
            cell = summary_sheet[f'{col}3']
            cell.fill = header_fill
            cell.font = header_font
            cell.border = thick_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        summary_sheet.row_dimensions[3].height = 25
        
        # Fill summary data
        total_duties = sum(invigilator_duties.values())
        row_idx = 4
        
        for inv, count in sorted(invigilator_duties.items(), key=lambda x: x[1], reverse=True):
            summary_sheet[f'A{row_idx}'] = inv
            summary_sheet[f'B{row_idx}'] = count
            summary_sheet[f'C{row_idx}'] = f"{(count/total_duties*100):.1f}%"
            
            for col in ['A', 'B', 'C']:
                cell = summary_sheet[f'{col}{row_idx}']
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            if row_idx % 2 == 0:
                for col in ['A', 'B', 'C']:
                    summary_sheet[f'{col}{row_idx}'].fill = alt_row_fill
            
            row_idx += 1
        
        # Add statistics
        row_idx += 2
        summary_sheet[f'A{row_idx}'] = 'Statistics:'
        summary_sheet[f'A{row_idx}'].font = Font(bold=True)
        row_idx += 1
        
        avg_duties = total_duties / len(invigilator_duties) if invigilator_duties else 0
        max_duties = max(invigilator_duties.values()) if invigilator_duties else 0
        min_duties = min(invigilator_duties.values()) if invigilator_duties else 0
        
        summary_sheet[f'A{row_idx}'] = f'Average duties per invigilator:'
        summary_sheet[f'B{row_idx}'] = f'{avg_duties:.1f}'
        row_idx += 1
        summary_sheet[f'A{row_idx}'] = f'Maximum duties:'
        summary_sheet[f'B{row_idx}'] = max_duties
        row_idx += 1
        summary_sheet[f'A{row_idx}'] = f'Minimum duties:'
        summary_sheet[f'B{row_idx}'] = min_duties
        
        # Adjust column widths
        summary_sheet.column_dimensions['A'].width = 30
        summary_sheet.column_dimensions['B'].width = 15
        summary_sheet.column_dimensions['C'].width = 15
        
        # Save file
        try:
            wb.save(output_file)
            print(f"✓ Invigilator duty report created: {output_file}")
            return True
        except Exception as e:
            print(f"✗ Error creating invigilator duty report: {e}")
            return False
    
    def allocate_students_for_exam(self, semester):
        """Allocate students for a specific exam"""
        # Get students for this semester
        exam_students = self.students_df[self.students_df['semester'] == semester].copy()
        
        if len(exam_students) == 0:
            return []
        
        # Group by branch/department
        semester_groups = {}
        for branch in exam_students['branch'].unique() if 'branch' in exam_students.columns else [semester]:
            branch_students = exam_students[exam_students['branch'] == branch] if 'branch' in exam_students.columns else exam_students
            if len(branch_students) > 0:
                semester_groups[branch] = branch_students.copy().reset_index(drop=True)
        
        # Prepare room allocation
        room_allocations = []
        
        semester_list = sorted(semester_groups.keys())
        semester_indices = {sem: 0 for sem in semester_list}
        
        students_per_column = 12
        num_columns = 4
        
        # Allocate to rooms
        for idx, room in self.classrooms_df.iterrows():
            if sum(semester_indices[s] for s in semester_list) >= len(exam_students):
                break
            
            room_students = []
            sem_idx = 0
            
            # Fill columns
            for col in range(num_columns):
                sem_assigned = False
                attempts = 0
                
                while attempts < len(semester_list) and not sem_assigned:
                    sem = semester_list[sem_idx % len(semester_list)]
                    
                    if semester_indices[sem] < len(semester_groups[sem]):
                        students_to_allocate = min(students_per_column, 
                                                  len(semester_groups[sem]) - semester_indices[sem])
                        
                        for i in range(students_to_allocate):
                            student = semester_groups[sem].iloc[semester_indices[sem]]
                            room_students.append({
                                'roll_no': student['roll_no'],
                                'semester': int(student['semester']),
                                'branch': sem if 'branch' in student else semester,
                                'column': col + 1
                            })
                            semester_indices[sem] += 1
                        
                        sem_assigned = True
                        sem_idx += 1
                    else:
                        sem_idx += 1
                        attempts += 1
            
            if room_students:
                room_allocations.append({
                    'room_name': str(room['room_name']),
                    'capacity': int(room['capacity']),
                    'students': room_students
                })
        
        return room_allocations
    
    def generate_exam_seating_file(self, exam_info, room_allocations):
        """Generate individual exam seating Excel file with invigilator info"""
        if not room_allocations:
            return False
        
        # Create filename
        date_str = exam_info['date'].replace('-', '')
        safe_code = exam_info['subject_code'].replace('/', '_').replace('\\', '_')
        filename = f"Exam_{safe_code}_{date_str}_{exam_info['slot']}.xlsx"
        
        # Check if file exists
        if os.path.exists(filename):
            try:
                os.rename(filename, filename)
            except OSError:
                timestamp = datetime.now().strftime('%H%M%S')
                filename = f"Exam_{safe_code}_{date_str}_{exam_info['slot']}_{timestamp}.xlsx"
        
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        
        # Styles
        title_font = Font(bold=True, size=16)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        door_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
        window_fill = PatternFill(start_color="4ECDC4", end_color="4ECDC4", fill_type="solid")
        board_fill = PatternFill(start_color="8B4513", end_color="8B4513", fill_type="solid")
        student_fill = PatternFill(start_color="F7F7F7", end_color="F7F7F7", fill_type="solid")
        inv_fill = PatternFill(start_color="FFE6CC", end_color="FFE6CC", fill_type="solid")
        
        thick_border = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='medium'),
            bottom=Side(style='medium')
        )
        
        # Create summary sheet
        summary_sheet = wb.create_sheet("Exam Details")
        summary_sheet.merge_cells('A1:D1')
        summary_sheet['A1'] = f"EXAM SEATING ARRANGEMENT"
        summary_sheet['A1'].font = title_font
        summary_sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        summary_sheet.row_dimensions[1].height = 30
        
        summary_sheet['A3'] = 'Date:'
        summary_sheet['B3'] = exam_info['date']
        summary_sheet['A4'] = 'Slot:'
        summary_sheet['B4'] = exam_info['slot']
        summary_sheet['A5'] = 'Subject Code:'
        summary_sheet['B5'] = exam_info['subject_code']
        summary_sheet['A6'] = 'Subject Name:'
        summary_sheet['B6'] = exam_info['subject_name']
        summary_sheet['A7'] = 'Semester:'
        summary_sheet['B7'] = exam_info['semester']
        summary_sheet['A8'] = 'Total Students:'
        summary_sheet['B8'] = exam_info['total_students']
        summary_sheet['A9'] = 'Rooms Used:'
        summary_sheet['B9'] = len(room_allocations)
        
        # Room-wise sheets
        for room in room_allocations:
            sheet_name = str(room['room_name'])[:31]
            sheet = wb.create_sheet(sheet_name)
            
            # Room title
            sheet.merge_cells('A1:F1')
            sheet['A1'] = f"Room {room['room_name']}"
            sheet['A1'].font = title_font
            sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
            sheet.row_dimensions[1].height = 30
            
            # Add invigilator info
            room_name = str(room['room_name'])
            invigilators = exam_info['room_invigilators'].get(room_name, ['TBA', 'TBA'])
            
            sheet.merge_cells('A2:F2')
            sheet['A2'] = f"Invigilators: {invigilators[0]} | {invigilators[1]}"
            sheet['A2'].font = Font(bold=True, size=11)
            sheet['A2'].fill = inv_fill
            sheet['A2'].alignment = Alignment(horizontal='center', vertical='center')
            sheet['A2'].border = thick_border
            sheet.row_dimensions[2].height = 25
            
            # BOARD
            sheet.merge_cells('B4:E4')
            board_cell = sheet['B4']
            board_cell.value = 'BOARD'
            board_cell.fill = board_fill
            board_cell.font = Font(bold=True, color="FFFFFF", size=14)
            board_cell.alignment = Alignment(horizontal='center', vertical='center')
            board_cell.border = thick_border
            sheet.row_dimensions[4].height = 25
            
            start_row = 7
            rows_needed = 12
            
            sheet.column_dimensions['A'].width = 10
            sheet.column_dimensions['F'].width = 10
            
            # WINDOW
            sheet.merge_cells(f'A{start_row}:A{start_row + rows_needed - 1}')
            window_cell = sheet[f'A{start_row}']
            window_cell.value = 'WINDOW'
            window_cell.fill = window_fill
            window_cell.font = Font(bold=True, color="FFFFFF", size=11)
            window_cell.alignment = Alignment(horizontal='center', vertical='center', text_rotation=90)
            window_cell.border = thick_border
            
            # Column labels
            col_letters = ['B', 'C', 'D', 'E']
            col_labels = ['COL1', 'COL2', 'COL3', 'COL4']
            
            for col_letter, col_label in zip(col_letters, col_labels):
                cell = sheet[f'{col_letter}6']
                cell.value = col_label
                cell.font = Font(bold=True, size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
                cell.border = thick_border
                sheet.column_dimensions[col_letter].width = 16
            
            sheet.row_dimensions[6].height = 20
            
            # Fill seating grid
            col_groups = [[], [], [], []]
            for student in room['students']:
                col_num = student.get('column', 1) - 1
                if col_num < 4:
                    col_groups[col_num].append(student)
            
            for row_num in range(rows_needed):
                cell_row = start_row + row_num
                sheet.row_dimensions[cell_row].height = 45
                
                for col_idx, col_letter in enumerate(col_letters):
                    if row_num < len(col_groups[col_idx]):
                        student = col_groups[col_idx][row_num]
                        
                        cell = sheet[f'{col_letter}{cell_row}']
                        cell.value = f"{student['roll_no']}\n{'_' * 20}"
                        cell.fill = student_fill
                        cell.font = Font(size=10, bold=True)
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = thick_border
                    else:
                        cell = sheet[f'{col_letter}{cell_row}']
                        cell.value = ''
                        cell.border = thick_border
            
            # DOOR
            sheet.merge_cells(f'F{start_row}:F{start_row + rows_needed - 1}')
            door_cell = sheet[f'F{start_row}']
            door_cell.value = 'DOOR'
            door_cell.fill = door_fill
            door_cell.font = Font(bold=True, color="FFFFFF", size=11)
            door_cell.alignment = Alignment(horizontal='center', vertical='center', text_rotation=90)
            door_cell.border = thick_border
        
        # Save file
        try:
            wb.save(filename)
            print(f"  ✓ Created: {filename}")
            return True
        except Exception as e:
            print(f"  ✗ Error creating {filename}: {e}")
            return False
    
    def generate_master_timetable(self):
        """Generate master exam timetable Excel file with room-wise invigilators"""
        print(f"\n📅 Generating master exam timetable...")
        
        output_file = "Exam_Master_Timetable.xlsx"
        
        # Check if file exists
        if os.path.exists(output_file):
            try:
                os.rename(output_file, output_file)
            except OSError:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                output_file = f"Exam_Master_Timetable_{timestamp}.xlsx"
        
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Exam Schedule"
        
        # Styles
        title_font = Font(bold=True, size=16)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        thick_border = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='medium'),
            bottom=Side(style='medium')
        )
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Title
        sheet.merge_cells('A1:H1')
        sheet['A1'] = 'Indian Institute of Information Technology Dharwad'
        sheet['A1'].font = title_font
        sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        sheet.row_dimensions[1].height = 25
        
        sheet.merge_cells('A2:H2')
        sheet['A2'] = 'End Semester Examination Schedule'
        sheet['A2'].font = Font(bold=True, size=14)
        sheet['A2'].alignment = Alignment(horizontal='center', vertical='center')
        sheet.row_dimensions[2].height = 20
        
        # Headers
        headers = ['Date', 'Day', 'Time/Slot', 'Course Code', 'Course Name', 'Semester', 'Total Students', 'Rooms & Invigilators']
        for col_idx, header in enumerate(headers, start=1):
            cell = sheet.cell(row=4, column=col_idx)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.border = thick_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        sheet.row_dimensions[4].height = 25
        
        # Group exams by date and time
        schedule_data = []
        for exam in self.exam_schedule:
            exam_date = datetime.strptime(exam['date'], '%Y-%m-%d')
            day_name = exam_date.strftime('%A')
            
            # Format room and invigilator info
            room_inv_text = []
            for room, invs in exam['room_invigilators'].items():
                room_inv_text.append(f"{room}: {invs[0]}, {invs[1]}")
            
            schedule_data.append({
                'date': exam['date'],
                'day': day_name,
                'slot': exam['slot'],
                'code': exam['subject_code'],
                'name': exam['subject_name'],
                'semester': exam['semester'],
                'students': exam['total_students'],
                'room_invigilators': '\n'.join(room_inv_text) if room_inv_text else 'TBA'
            })
        
        # Sort by date and slot
        schedule_data.sort(key=lambda x: (x['date'], x['slot']))
        
        # Fill data
        row_idx = 5
        current_date = None
        
        for exam_data in schedule_data:
            # Add spacing between dates
            if current_date and current_date != exam_data['date']:
                row_idx += 1
            
            current_date = exam_data['date']
            
            # Date
            cell = sheet.cell(row=row_idx, column=1)
            cell.value = exam_data['date']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Day
            cell = sheet.cell(row=row_idx, column=2)
            cell.value = exam_data['day']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Slot
            cell = sheet.cell(row=row_idx, column=3)
            cell.value = exam_data['slot']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Course Code
            cell = sheet.cell(row=row_idx, column=4)
            cell.value = exam_data['code']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font = Font(bold=True)
            
            # Course Name
            cell = sheet.cell(row=row_idx, column=5)
            cell.value = exam_data['name']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='left', vertical='center')
            
            # Semester
            cell = sheet.cell(row=row_idx, column=6)
            cell.value = exam_data['semester']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Total Students
            cell = sheet.cell(row=row_idx, column=7)
            cell.value = exam_data['students']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Rooms & Invigilators
            cell = sheet.cell(row=row_idx, column=8)
            cell.value = exam_data['room_invigilators']
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            
            # Adjust row height based on number of rooms
            num_lines = exam_data['room_invigilators'].count('\n') + 1
            sheet.row_dimensions[row_idx].height = max(20, num_lines * 15)
            
            row_idx += 1
        
        # Adjust column widths
        sheet.column_dimensions['A'].width = 15
        sheet.column_dimensions['B'].width = 12
        sheet.column_dimensions['C'].width = 15
        sheet.column_dimensions['D'].width = 15
        sheet.column_dimensions['E'].width = 40
        sheet.column_dimensions['F'].width = 10
        sheet.column_dimensions['G'].width = 15
        sheet.column_dimensions['H'].width = 50
        
        # Save file
        try:
            wb.save(output_file)
            print(f"✓ Master timetable created: {output_file}")
            return True
        except Exception as e:
            print(f"✗ Error creating master timetable: {e}")
            return False
    
    def generate_all_exam_files(self):
        """Generate seating files for all exams"""
        print(f"\n📄 Generating exam seating files...")
        
        output_dir = "exam_seating_arrangements"
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        original_dir = os.getcwd()
        os.chdir(output_dir)
        
        success_count = 0
        for exam in self.exam_schedule:
            room_allocations = self.allocate_students_for_exam(exam['semester'])
            if self.generate_exam_seating_file(exam, room_allocations):
                success_count += 1
        
        os.chdir(original_dir)
        
        print(f"\n✓ Generated {success_count}/{len(self.exam_schedule)} exam files")
        print(f"✓ Files saved in: {os.path.join(original_dir, output_dir)}")
    
    def run(self):
        """Execute the exam scheduler"""
        print("=" * 70)
        print("EXAM SCHEDULER & SEATING ARRANGEMENT SYSTEM")
        print("=" * 70)
        
        if not self.load_data():
            return False
        
        self.prepare_data()
        
        # Generate schedule with conflict detection
        has_conflicts = not self.generate_exam_schedule()
        
        # Assign invigilators
        self.assign_invigilators()
        
        if has_conflicts:
            print("\n" + "=" * 70)
            print("⚠ SCHEDULING CONFLICTS DETECTED!")
            print("=" * 70)
            print("Please fix the exam_data.xlsx file:")
            print("• Ensure same semester doesn't have multiple exams")
            print("  at the SAME time slot on the SAME day")
            print("• Same semester CAN have multiple exams on same day")
            print("  but in DIFFERENT time slots (Morning/Afternoon)")
            print("=" * 70)
            
            # Ask user if they want to continue anyway
            response = input("\nContinue with valid exams only? (yes/no): ").lower()
            if response != 'yes' and response != 'y':
                print("\nExiting... Please fix conflicts in exam_data.xlsx")
                return False
        
        if len(self.exam_schedule) == 0:
            print("\n⚠ No valid exams to schedule!")
            return False
        
        # Generate master timetable
        self.generate_master_timetable()
        
        # Generate invigilator duty report (NEW FEATURE)
        self.generate_invigilator_duty_report()
        
        # Generate individual exam seating files
        self.generate_all_exam_files()
        
        print("\n" + "=" * 70)
        if has_conflicts:
            print("✓ COMPLETED WITH WARNINGS (Conflicts were skipped)")
        else:
            print("✓ EXAM SCHEDULING COMPLETED SUCCESSFULLY!")
        print("=" * 70)
        print(f"📋 Master Timetable: Exam_Master_Timetable.xlsx")
        print(f"👥 Invigilator Duty Report: Invigilator_Duty_Report.xlsx")
        print(f"📁 Individual Seating: exam_seating_arrangements/ folder")
        print(f"📊 Total Exams Scheduled: {len(self.exam_schedule)}")
        print("=" * 70)
        return True


# Main execution
if __name__ == "__main__":
    # Check which script to run based on file existence
    if os.path.exists('exam_data.xlsx'):
        # Run exam scheduler
        print("\n🔍 Detected exam_data.xlsx - Running EXAM SCHEDULER")
        system = ExamSchedulerSystem(
            student_file='student_data.xlsx',
            classroom_file='classroom_data.xlsx',
            exam_config_file='exam_data.xlsx',
            invigilator_file='invigilator_data.xlsx'
        )
        system.run()
    else:
        # Run regular seating arrangement
        print("\n🔍 Running REGULAR SEATING ARRANGEMENT")
        from seating_arrangement import SeatingArrangementSystem as RegularSeating
        system = RegularSeating(
            student_file='student_data.xlsx',
            classroom_file='classroom_data.xlsx'
        )
        system.run()