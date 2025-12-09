# Face Recognition Attendance System  
An automated attendance system using **OpenCV**, **Face Recognition**, **Excel automation**, and **Email alerts**.  
The system detects students' faces in real time, marks attendance, sends email alerts, and maintains daily + full attendance reports.

---

## Features

### Live Face Recognition  
- Uses webcam feed to detect and recognize students  
- Face encodings stored from training images  
- Marks attendance automatically without manual input  

### Automatic Attendance Marking  
- Captures:
  - Student ID  
  - Name  
  - Time of entry  
  - Status: `Present` / `Late`  
- Late status is based on a configurable cutoff time (default: **9:00 AM**)

### Absentee Email Alerts  
At the end of the session:
- Students who did not appear are detected
- Email alerts are sent automatically  
- Notifies: *"You were marked absent today before 9:00 AM."*

### Attendance Summary (Excel)  
Generates:

1. **Daily Attendance File**  
   `attendance_YYYY-MM-DD.csv`

2. **Daily Summary Report**  
   `summary_YYYY-MM-DD.xlsx`

3. **Overall Attendance Summary**  
   `Attendance_Summary.xlsx`  
   Contains:
   - Days present  
   - Total days  
   - Attendance %  
   - Automatic red highlight for < 75% students  

### Email Alerts for Low Attendance  
If a student's attendance % < 75%, they receive an auto-email alert.

### Clean Folder-Based Structure  
All attendance files are saved in `/attendance/`.

---

## Project Structure

project/
│
├── Faces/ # Training face images (name_usn.jpg)
├── Students.csv # Student details (USN, Name, Email)
├── attendance/ # Auto-created attendance files
│ ├── attendance_2025-12-09.csv
│ ├── summary_2025-12-09.xlsx
│ └── Attendance_Summary.xlsx
│
├── main.py # Main script (this file)
└── README.md

yaml
Copy code

---

## How It Works

### 1️ Load Student Data  
Reads **Students.csv** and stores:
- USN  
- Name  
- Email  

### 2️ Load All Face Images  
Images must follow this format:

Name_USN.jpg
Name_USN.png

makefile
Copy code

Example:
Amar_1DS21AI001.jpg

perl
Copy code

### 3️ Generate Face Encodings  
Creates a numerical encoding for each face using:
face_recognition.face_encodings()

yaml
Copy code

### 4️ Start Webcam  
Every detected face is:
- Encoded  
- Compared with known encodings  
- Marked **Present** or **Late**  

### 5️ Automatic Attendance CSV  
Each entry includes:
- Student ID  
- Name  
- Timestamp  
- Status  

### 6️ After Session Ends  
The script automatically:
1. Detects absentees  
2. Sends absentee emails  
3. Updates summary reports  
4. Highlights <75% attendance in red  
5. Sends low-attendance warning emails  

---

## Attendance Logic

### ✔ Default Cutoff Time  
9:00 AM

pgsql
Copy code

### ✔ Session End Time  
Cutoff + 6 minutes (0.1 hours)

yaml
Copy code

### ✔ Rules  
- If student appears **before 9:00 AM → Present**
- If student appears **after 9:00 AM → Late**
- If student does **not appear → Absent (email sent)**

---

## Requirements

Install needed libraries:

pip install face-recognition opencv-python numpy pandas openpyxl smtplib pyzmail36 imapclient

yaml
Copy code

---

## Email Setup

Replace with your email + app password:

```python
EMAIL_ADDRESS = 'youremail@gmail.com'
EMAIL_PASSWORD = 'your-app-password'
Gmail Users Must Enable:

IMAP

App Passwords (if 2FA is enabled)

 Running the Project
Run the script:

css
Copy code
python main.py
Press Q anytime to stop manually.

 Notes
Students must be added in Students.csv first

Face images must follow correct naming: Name_USN.ext

System auto-creates all attendance files

Excel highlighting is based on percentage < 75%
