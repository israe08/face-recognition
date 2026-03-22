# 🎓 Face Recognition Attendance System

## 📌 Description
This project is a Face Recognition Attendance System developed using Python.  
It uses a webcam to detect and recognize students' faces in real time and automatically records their attendance in an Excel file.

The system loads student images from a folder, compares detected faces with known faces, and marks students as **PRESENT** or **ABSENT** with time and confidence.

---

## ⚙️ Features
- 📷 Real-time face detection using webcam  
- 👤 Face recognition using stored images  
- 📊 Automatic attendance recording in Excel  
- 🕒 Saves time and confidence level  
- 🎨 Colored Excel report (Present/Absent)  
- 🚀 Fast processing with frame skipping  

---

## 🛠️ Technologies Used
- Python  
- OpenCV  
- NumPy  
- PIL (Pillow)  
- OpenPyXL  

---

## 📁 Project Structure

```bash
project-folder/
│
├── students/ # Folder with student images
│ ├── Ahmed.jpg
│ ├── Sara.jpg
│ └── Israe.jpg
│
├── attendance.xlsx # Generated Excel file
├── main.py # Your main program
└── README.md
```

---

## ▶️ How to Run

1. Install required libraries:

```bash
pip install opencv-python numpy pillow openpyxl
Add student images to the students folder
(Each image must contain one clear face and be named with the student's name)
Run the program:
python main.py
The webcam will open and start detecting faces
Press Q to stop the system
Attendance will be saved automatically in attendance.xlsx
```
📊 Output Example

The Excel file includes:

Student Name
Status (PRESENT / ABSENT)
Time In
Confidence

---
## 🎯 Objective

The goal of this project is to automate attendance using computer vision,
reducing manual work and improving accuracy in schools or organizations.

---
## 💡 Notes
Make sure your camera is working
Ensure good lighting for better accuracy
Each image should contain only one face
