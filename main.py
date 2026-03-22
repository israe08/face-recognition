import cv2
import numpy as np
import os
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from PIL import Image
import time

STUDENTS_FOLDER = "students"
EXCEL_FILE = "attendance.xlsx"
FRAME_SKIP = 5

class AttendanceSystem:
    def __init__(self):
        self.known_face_data = {}
        self.today_attendance = {}
        self.attendance_list = {}  
        self.load_student_encodings()
        self.create_fresh_excel()
    
    def get_face_descriptor(self, image):
        """Extract face descriptor from image"""
        try:
            face_cascade = cv2.CascadeClassifier(
                cv2.data.haarcascades + 'haarcascade_frontalface_default.xml'
            )
            
            gray = cv2.cvtColor(image, cv2.COLOR_RGB2GRAY)
            faces = face_cascade.detectMultiScale(gray, 1.3, 5)
            
            if len(faces) > 0:
                x, y, w, h = faces[0]
                return image[y:y+h, x:x+w]
            return None
        except:
            return None
    
    def load_student_encodings(self):
        """Load student images"""
        print("Loading student images...\n")
        
        if not os.path.exists(STUDENTS_FOLDER):
            print(f"Error: '{STUDENTS_FOLDER}' folder not found!")
            return
        
        for filename in os.listdir(STUDENTS_FOLDER):
            if filename.lower().endswith(('.jpg', '.jpeg', '.png')):
                file_path = os.path.join(STUDENTS_FOLDER, filename)
                student_name = os.path.splitext(filename)[0]
                
                try:
                    pil_image = Image.open(file_path)
                    if pil_image.mode != 'RGB':
                        pil_image = pil_image.convert('RGB')
                    
                    image_array = np.array(pil_image)
                    
                    face_roi = self.get_face_descriptor(image_array)
                    
                    if face_roi is not None:
                        self.known_face_data[student_name] = face_roi
                        self.today_attendance[student_name] = "Absent"
                        print(f"✓ Loaded: {student_name}")
                    else:
                        print(f"✗ No face found in: {filename}")
                
                except Exception as e:
                    print(f"✗ Error loading {filename}: {e}")
        
        print(f"\nTotal students loaded: {len(self.known_face_data)}\n")
    
    def create_fresh_excel(self):
        """Create a fresh Excel file"""
        today = datetime.now().strftime("%Y-%m-%d")
        
        # Try to delete old file
        try:
            if os.path.exists(EXCEL_FILE):
                os.remove(EXCEL_FILE)
                print(f"Old file removed\n")
        except PermissionError:
            print(f"Warning: Could not delete old file. Using existing file.\n")
        
        # Create new workbook
        try:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Attendance"
            
            # Add date header
            sheet['A1'] = f"Attendance Report - {today}"
            sheet['A1'].font = Font(bold=True, size=14, color="FFFFFF")
            sheet['A1'].fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            sheet.merge_cells('A1:D1')
            sheet['A1'].alignment = Alignment(horizontal="center", vertical="center")
            
            # Add column headers
            sheet['A3'] = "Student Name"
            sheet['B3'] = "Status"
            sheet['C3'] = "Time In"
            sheet['D3'] = "Confidence"
            
            header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            header_font = Font(bold=True)
            
            for col in ['A', 'B', 'C', 'D']:
                sheet[f'{col}3'].fill = header_fill
                sheet[f'{col}3'].font = header_font
                sheet[f'{col}3'].alignment = Alignment(horizontal="center")
            
            # Add all students with ABSENT status
            row = 4
            for student_name in sorted(self.known_face_data.keys()):
                sheet[f'A{row}'] = student_name
                sheet[f'B{row}'] = "ABSENT"
                sheet[f'B{row}'].fill = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")
                sheet[f'A{row}'].alignment = Alignment(horizontal="left")
                sheet[f'B{row}'].alignment = Alignment(horizontal="center")
                row += 1
            
            # Set column widths
            sheet.column_dimensions['A'].width = 25
            sheet.column_dimensions['B'].width = 15
            sheet.column_dimensions['C'].width = 15
            sheet.column_dimensions['D'].width = 15
            
            workbook.save(EXCEL_FILE)
            workbook.close()
            print(f"✓ Excel file created: {EXCEL_FILE}\n")
        
        except Exception as e:
            print(f"✗ Error creating Excel file: {e}\n")
    
    def save_attendance_to_excel(self):
        """Save all attendance data to Excel at the end"""
        try:
            time.sleep(0.5)  # Wait a bit before saving
            workbook = load_workbook(EXCEL_FILE)
            sheet = workbook.active
            
            # Update each student's attendance
            for row in range(4, sheet.max_row + 1):
                student_name = sheet[f'A{row}'].value
                if student_name in self.attendance_list:
                    status, time_in, confidence = self.attendance_list[student_name]
                    sheet[f'B{row}'] = status
                    sheet[f'C{row}'] = time_in
                    sheet[f'D{row}'] = confidence
                    
                    # Green color for PRESENT
                    if status == "PRESENT":
                        present_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                        for col in ['A', 'B', 'C', 'D']:
                            sheet[f'{col}{row}'].fill = present_fill
                    
                    # Center alignment
                    for col in ['B', 'C', 'D']:
                        sheet[f'{col}{row}'].alignment = Alignment(horizontal="center")
            
            workbook.save(EXCEL_FILE)
            workbook.close()
            print(f"\n✓ Attendance saved to Excel!")
        
        except Exception as e:
            print(f"✗ Error saving to Excel: {e}")
    
    def recognize_face(self, face_roi):
        """Recognize face"""
        best_match = None
        best_score = 0
        
        for student_name, known_face in self.known_face_data.items():
            if face_roi.shape[0] > 20 and known_face.shape[0] > 20:
                try:
                    face_roi_resized = cv2.resize(face_roi, (known_face.shape[1], known_face.shape[0]))
                    
                    hist1 = cv2.calcHist([cv2.cvtColor(face_roi_resized, cv2.COLOR_RGB2GRAY)], [0], None, [256], [0, 256])
                    hist2 = cv2.calcHist([cv2.cvtColor(known_face, cv2.COLOR_RGB2GRAY)], [0], None, [256], [0, 256])
                    
                    cv2.normalize(hist1, hist1)
                    cv2.normalize(hist2, hist2)
                    
                    score = cv2.compareHist(hist1, hist2, cv2.HISTCMP_BHATTACHARYYA)
                    score = 1 - score
                    
                    if score > best_score:
                        best_score = score
                        best_match = student_name
                except:
                    continue
        
        if best_score > 0.45:
            return best_match, best_score
        return None, 0
    
    def run(self):
        """Run the attendance system"""
        if not self.known_face_data:
            print("Error: No students loaded!")
            return
        
        print("Opening camera...")
        video_capture = cv2.VideoCapture(0)
        time.sleep(2)
        
        if not video_capture.isOpened():
            print("Error: Could not open camera!")
            return
        
        print("Camera opened successfully!\n")
        print("="*60)
        print("ATTENDANCE SYSTEM RUNNING")
        print("="*60)
        print("Press 'Q' to exit\n")
        
        face_cascade = cv2.CascadeClassifier(
            cv2.data.haarcascades + 'haarcascade_frontalface_default.xml'
        )
        
        frame_count = 0
        detected_students = set()
        
        try:
            while True:
                ret, frame = video_capture.read()
                if not ret:
                    break
                
                frame_count += 1
                
                if frame_count % FRAME_SKIP == 0:
                    rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
                    
                    faces = face_cascade.detectMultiScale(gray, 1.3, 5)
                    
                    for (x, y, w, h) in faces:
                        face_roi = rgb_frame[y:y+h, x:x+w]
                        student_name, confidence = self.recognize_face(face_roi)
                        
                        if student_name:
                            color = (0, 255, 0)  # Green
                            label = f"{student_name} ({confidence:.0%})"
                            
                            if student_name not in detected_students:
                                detected_students.add(student_name)
                                current_time = datetime.now().strftime("%H:%M:%S")
                                self.attendance_list[student_name] = ("PRESENT", current_time, f"{confidence:.2%}")
                                print(f"✓ {student_name} - PRESENT at {current_time} (Confidence: {confidence:.2%})")
                        else:
                            color = (0, 0, 255)  # Red
                            label = "Unknown"
                        
                        cv2.rectangle(frame, (x, y), (x+w, y+h), color, 2)
                        cv2.rectangle(frame, (x, y-35), (x+w, y), color, cv2.FILLED)
                        cv2.putText(frame, label, (x+6, y-6), 
                                   cv2.FONT_HERSHEY_DUPLEX, 0.6, (255, 255, 255), 1)
                
                present_count = len(detected_students)
                total_count = len(self.known_face_data)
                cv2.putText(frame, f"Present: {present_count}/{total_count}", (10, 30),
                           cv2.FONT_HERSHEY_SIMPLEX, 1, (0, 255, 0), 2)
                
                cv2.imshow("Attendance System - Press Q to Exit", frame)
                
                key = cv2.waitKey(1) & 0xFF
                if key == ord('q') or key == ord('Q'):
                    print("\n\nExiting system...")
                    break
        
        except KeyboardInterrupt:
            print("\n\nSystem stopped!")
        
        finally:
            video_capture.release()
            cv2.destroyAllWindows()
            
            # Save attendance to Excel
            self.save_attendance_to_excel()
            
            print("\n" + "="*60)
            print("ATTENDANCE REPORT")
            print("="*60)
            for student in sorted(self.known_face_data.keys()):
                if student in detected_students:
                    status, time_in, confidence = self.attendance_list[student]
                    print(f"✓ {student}: PRESENT - {time_in} ({confidence})")
                else:
                    print(f"✗ {student}: ABSENT")
            print("="*60)
            print(f"✓ File saved: {EXCEL_FILE}")
            print("="*60)

if __name__ == "__main__":
    system = AttendanceSystem()
    system.run()
