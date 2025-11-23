import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime
import os

class SeatingArrangementSystem:
    def __init__(self, student_file, classroom_file):
        """Initialize the seating arrangement system"""
        self.student_file = student_file
        self.classroom_file = classroom_file
        self.students_df = None
        self.classrooms_df = None
        self.seating_plan = []
        self.students_per_room = 48
        self.allowed_capacities = [96, 78]  
        self.allowed_prefix = 'C'  # Only rooms starting with 'C'
        self.excluded_prefix = 'L'  # Exclude rooms starting with 'L'
        
    def load_data(self):
        """Load student and classroom data from Excel files"""
        try:
            # Load student data
            self.students_df = pd.read_excel(self.student_file)
            print(f"✓ Loaded {len(self.students_df)} students")
            
            # Load classroom data
            classrooms_temp = pd.read_excel(self.classroom_file)
            
            # Standardize column names
            classrooms_temp.columns = classrooms_temp.columns.str.lower().str.strip()
            
            # Find room name and capacity columns
            room_col = next((col for col in classrooms_temp.columns if 'room' in col or 'class' in col), None)
            cap_col = next((col for col in classrooms_temp.columns if 'cap' in col or 'seat' in col), None)
            
            if not room_col or not cap_col:
                print("✗ Error: Could not find room name or capacity column")
                return False
            
            # Convert to appropriate types
            classrooms_temp[room_col] = classrooms_temp[room_col].astype(str).str.strip()
            classrooms_temp[cap_col] = pd.to_numeric(classrooms_temp[cap_col], errors='coerce')
            
            # Filter classrooms based on criteria:
            # 1. Capacity must be exactly 96 or 78
            # 2. Room name must start with 'C'
            # 3. Room name must NOT start with 'L'
            
            filtered_rooms = classrooms_temp[
                (classrooms_temp[cap_col].isin(self.allowed_capacities)) &
                (classrooms_temp[room_col].str.upper().str.startswith(self.allowed_prefix)) &
                (~classrooms_temp[room_col].str.upper().str.startswith(self.excluded_prefix))
            ].copy()
            
            self.classrooms_df = filtered_rooms
            
            print(f"✓ Loaded {len(self.classrooms_df)} classrooms")
            print(f"  Criteria: Capacity in {self.allowed_capacities}, starts with '{self.allowed_prefix}', excludes '{self.excluded_prefix}' prefix")
            print(f"  (Filtered from {len(classrooms_temp)} total rooms)")
            
            if len(self.classrooms_df) == 0:
                print(f"✗ Error: No classrooms found matching the criteria")
                return False
            
            # Display column names for verification
            print(f"\nStudent columns: {list(self.students_df.columns)}")
            print(f"Classroom columns: {list(self.classrooms_df.columns)}")
            
            return True
        except Exception as e:
            print(f"✗ Error loading data: {e}")
            return False
    
    def prepare_data(self):
        """Prepare and clean data for processing"""
        # Standardize column names
        self.students_df.columns = self.students_df.columns.str.lower().str.strip()
        self.classrooms_df.columns = self.classrooms_df.columns.str.lower().str.strip()
        
        # Find the correct column names
        roll_col = next((col for col in self.students_df.columns if 'roll' in col), None)
        sem_col = next((col for col in self.students_df.columns if 'sem' in col), None)
        
        room_col = next((col for col in self.classrooms_df.columns if 'room' in col or 'class' in col), None)
        cap_col = next((col for col in self.classrooms_df.columns if 'cap' in col or 'seat' in col), None)
        
        # Rename columns for consistency
        if roll_col:
            self.students_df.rename(columns={roll_col: 'roll_no'}, inplace=True)
        if sem_col:
            self.students_df.rename(columns={sem_col: 'semester'}, inplace=True)
        if room_col:
            self.classrooms_df.rename(columns={room_col: 'room_name'}, inplace=True)
        if cap_col:
            self.classrooms_df.rename(columns={cap_col: 'capacity'}, inplace=True)
        
        # Remove any empty rows
        self.students_df.dropna(subset=['roll_no'], inplace=True)
        self.classrooms_df.dropna(subset=['room_name'], inplace=True)
        
        # Convert semester to numeric
        self.students_df['semester'] = pd.to_numeric(self.students_df['semester'], errors='coerce')
        
        # Sort students by semester and roll number
        self.students_df.sort_values(['semester', 'roll_no'], inplace=True)
        self.students_df.reset_index(drop=True, inplace=True)
        
        # Sort classrooms by capacity (descending) then by room name
        self.classrooms_df.sort_values(['capacity', 'room_name'], ascending=[False, True], inplace=True)
        self.classrooms_df.reset_index(drop=True, inplace=True)
        
        print("\n✓ Data preparation complete")
        print(f"  - Total students: {len(self.students_df)}")
        print(f"  - Semesters: {sorted(self.students_df['semester'].dropna().unique())}")
        print(f"  - Selected classrooms (Capacity: {self.allowed_capacities}, Prefix: '{self.allowed_prefix}'):")
        for idx, room in self.classrooms_df.iterrows():
            print(f"    • {room['room_name']}: {room['capacity']} seats")
        print(f"  - Total available capacity: {self.classrooms_df['capacity'].sum()}")
    
    def allocate_students(self):
        """Allocate students to classrooms - 48 students per room with column-wise semester grouping"""
        total_students = len(self.students_df)
        total_rooms = len(self.classrooms_df)
        rooms_needed = (total_students + self.students_per_room - 1) // self.students_per_room
        
        if rooms_needed > total_rooms:
            print(f"\n⚠ WARNING: Need {rooms_needed} rooms but only {total_rooms} available!")
        
        print(f"\n📊 Allocation Strategy:")
        print(f"   - {self.students_per_room} students per room (exam seating)")
        print(f"   - Using rooms: Capacity in {self.allowed_capacities}, starting with '{self.allowed_prefix}'")
        print(f"   - Excluded: Rooms starting with '{self.excluded_prefix}'")
        print(f"   - Column-wise: Different semester students in each column")
        
        # Group students by semester
        semester_groups = {}
        for sem in self.students_df['semester'].unique():
            if pd.notna(sem):
                semester_groups[int(sem)] = self.students_df[self.students_df['semester'] == sem].copy().reset_index(drop=True)
        
        print(f"\n📊 Student Distribution:")
        for sem, group in semester_groups.items():
            print(f"  Semester {sem}: {len(group)} students")
        
        # Prepare classroom allocation
        classroom_allocation = []
        for idx, room in self.classrooms_df.iterrows():
            classroom_allocation.append({
                'room_name': str(room['room_name']),
                'actual_capacity': int(room['capacity']),
                'exam_capacity': self.students_per_room,  # Fixed at 48 for exam
                'students': []
            })
        
        # Allocate students with column-wise semester grouping (different semesters per column)
        semester_list = sorted(semester_groups.keys())
        semester_indices = {sem: 0 for sem in semester_list}
        
        # Each column has 12 students (48 students / 4 columns = 12 per column)
        students_per_column = 12
        num_columns = 4
        
        # Allocate students room by room
        room_idx = 0
        while room_idx < len(classroom_allocation):
            if sum(semester_indices[s] for s in semester_list) >= total_students:
                break  # All students allocated
            
            room = classroom_allocation[room_idx]
            room_students = []
            column_semester_map = {}
            
            # Fill each column with students from DIFFERENT semesters
            sem_idx = 0
            for col in range(num_columns):
                # Rotate through available semesters
                sem_assigned = False
                attempts = 0
                
                # Try to find a semester with enough students
                while attempts < len(semester_list) and not sem_assigned:
                    sem = semester_list[sem_idx % len(semester_list)]
                    
                    if semester_indices[sem] < len(semester_groups[sem]):
                        # Allocate up to 12 students from this semester to this column
                        students_to_allocate = min(students_per_column, 
                                                  len(semester_groups[sem]) - semester_indices[sem])
                        
                        column_semester_map[col + 1] = sem
                        
                        for i in range(students_to_allocate):
                            student = semester_groups[sem].iloc[semester_indices[sem]]
                            room_students.append({
                                'roll_no': student['roll_no'],
                                'semester': int(student['semester']),
                                'column': col + 1  # Column number (1-4)
                            })
                            semester_indices[sem] += 1
                        
                        sem_assigned = True
                        sem_idx += 1  # Move to next semester for next column
                    else:
                        sem_idx += 1
                        attempts += 1
            
            room['students'] = room_students
            self.seating_plan.append(room)
            
            # Show column distribution for this room
            col_info = []
            for col_num in range(1, 5):
                col_students = [s for s in room_students if s['column'] == col_num]
                if col_students:
                    sem = col_students[0]['semester']
                    col_info.append(f"COL{col_num}:Sem{sem}({len(col_students)})")
            
            dist_str = ", ".join(col_info) if col_info else "Empty"
            print(f"✓ {room['room_name']}: {len(room_students)}/{room['exam_capacity']} seats [{dist_str}]")
            
            room_idx += 1
        
        # Check if all students are allocated
        total_allocated = sum(len(room['students']) for room in self.seating_plan)
        print(f"\n✓ Total allocated: {total_allocated}/{total_students} students")
        
        if total_allocated < total_students:
            print(f"⚠ WARNING: {total_students - total_allocated} students not allocated!")
    
    def generate_individual_room_file(self, room):
        """Generate individual Excel file for each room with door/window/board layout"""
        # Create safe filename
        safe_room_name = str(room['room_name']).replace('/', '_').replace('\\', '_')
        output_file = f"{safe_room_name}_seating.xlsx"
        
        # Check if file exists and is open
        if os.path.exists(output_file):
            try:
                os.rename(output_file, output_file)
            except OSError:
                timestamp = datetime.now().strftime('%H%M%S')
                output_file = f"{safe_room_name}_seating_{timestamp}.xlsx"
        
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = str(room['room_name'])[:31]
        
        # Styles
        title_font = Font(bold=True, size=16)
        label_font = Font(bold=True, size=11)
        door_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
        window_fill = PatternFill(start_color="4ECDC4", end_color="4ECDC4", fill_type="solid")
        board_fill = PatternFill(start_color="8B4513", end_color="8B4513", fill_type="solid")
        student_fill = PatternFill(start_color="F7F7F7", end_color="F7F7F7", fill_type="solid")
        
        thick_border = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='medium'),
            bottom=Side(style='medium')
        )
        
        # Room title
        sheet.merge_cells('A1:F1')
        sheet['A1'] = f"Room {room['room_name']}"
        sheet['A1'].font = title_font
        sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        sheet.row_dimensions[1].height = 30
        
        # BOARD (centered at top)
        sheet.merge_cells('B3:E3')
        board_cell = sheet['B3']
        board_cell.value = 'BOARD'
        board_cell.fill = board_fill
        board_cell.font = Font(bold=True, color="FFFFFF", size=14)
        board_cell.alignment = Alignment(horizontal='center', vertical='center')
        board_cell.border = thick_border
        sheet.row_dimensions[3].height = 25
        
        # Starting row for seating
        start_row = 6
        rows_needed = 12  # 48 students / 4 columns = 12 rows
        
        # Column setup
        sheet.column_dimensions['A'].width = 10  # WINDOW column
        sheet.column_dimensions['F'].width = 10  # DOOR column
        
        # WINDOW label (left side - vertical)
        sheet.merge_cells(f'A{start_row}:A{start_row + rows_needed - 1}')
        window_cell = sheet[f'A{start_row}']
        window_cell.value = 'WINDOW'
        window_cell.fill = window_fill
        window_cell.font = Font(bold=True, color="FFFFFF", size=11)
        window_cell.alignment = Alignment(horizontal='center', vertical='center', text_rotation=90)
        window_cell.border = thick_border
        
        # Column labels (COL1, COL2, COL3, COL4)
        col_letters = ['B', 'C', 'D', 'E']
        col_labels = ['COL1', 'COL2', 'COL3', 'COL4']
        
        for col_letter, col_label in zip(col_letters, col_labels):
            cell = sheet[f'{col_letter}5']
            cell.value = col_label
            cell.font = Font(bold=True, size=11)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
            cell.border = thick_border
            sheet.column_dimensions[col_letter].width = 16
        
        sheet.row_dimensions[5].height = 20
        
        # Seating grid (column-wise allocation)
        col_groups = [[], [], [], []]  # 4 columns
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
        
        # DOOR label (right side - vertical)
        sheet.merge_cells(f'F{start_row}:F{start_row + rows_needed - 1}')
        door_cell = sheet[f'F{start_row}']
        door_cell.value = 'DOOR'
        door_cell.fill = door_fill
        door_cell.font = Font(bold=True, color="FFFFFF", size=11)
        door_cell.alignment = Alignment(horizontal='center', vertical='center', text_rotation=90)
        door_cell.border = thick_border
        
        # Save individual file
        try:
            wb.save(output_file)
            print(f"  ✓ Created: {output_file}")
            return True
        except Exception as e:
            print(f"  ✗ Error creating {output_file}: {e}")
            return False
    
    def generate_reports(self):
        """Generate individual Excel files for each classroom"""
        print(f"\n📄 Generating individual room files...")
        
        # Create output directory if needed
        output_dir = "seating_arrangements"
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
            print(f"✓ Created directory: {output_dir}")
        
        # Change to output directory
        original_dir = os.getcwd()
        os.chdir(output_dir)
        
        success_count = 0
        for room in self.seating_plan:
            if len(room['students']) > 0:  # Only create files for rooms with students
                if self.generate_individual_room_file(room):
                    success_count += 1
        
        # Return to original directory
        os.chdir(original_dir)
        
        print(f"\n✓ Generated {success_count}/{len([r for r in self.seating_plan if len(r['students']) > 0])} room files")
        print(f"✓ Files saved in: {os.path.join(original_dir, output_dir)}")
    
    def run(self):
        """Execute the complete seating arrangement process"""
        print("=" * 70)
        print("AUTOMATED SEATING ARRANGEMENT SYSTEM - EXAM MODE")
        print("=" * 70)
        
        if not self.load_data():
            return False
        
        self.prepare_data()
        self.allocate_students()
        self.generate_reports()
        
        print("\n" + "=" * 70)
        print("✓ SEATING ARRANGEMENT COMPLETED SUCCESSFULLY!")
        print("=" * 70)
        return True


# Main execution
if __name__ == "__main__":
    # Initialize system with your file names
    system = SeatingArrangementSystem(
        student_file='student_data.xlsx',
        classroom_file='classroom_data.xlsx'
    )
    
    # Run the seating arrangement
    system.run()