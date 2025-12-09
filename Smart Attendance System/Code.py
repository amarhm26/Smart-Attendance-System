import cv2
import numpy as np
import face_recognition
import os
import csv
from datetime import datetime, time, timedelta
import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule, FormulaRule

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
faces_path = os.path.join(BASE_DIR, 'Fces')
students_csv_path = os.path.join(BASE_DIR, 'Students.csv')
attendance_dir = os.path.join(BASE_DIR, 'attendance')
os.makedirs(attendance_dir, exist_ok=True)

# Email credentials
EMAIL_ADDRESS = 'srilekha7786@gmail.com'
EMAIL_PASSWORD = 'ddlj xiau lref zpze'  # For security, consider environment variables instead

# Load student data
images = []
classNames = []
student_ids = {}
student_emails = {}

if os.path.exists(students_csv_path):
    with open(students_csv_path, 'r') as file:
        reader = csv.DictReader(file)
        for row in reader:
            student_ids[row['USN']] = row['Name']
            student_emails[row['USN']] = row['Email']
else:
    print(f"[WARNING] students.csv not found at {students_csv_path}")

# Load and encode images
valid_extensions = ('.jpg', '.jpeg', '.png')
for filename in os.listdir(faces_path):
    if filename.lower().endswith(valid_extensions):
        img_path = os.path.join(faces_path, filename)
        img = cv2.imread(img_path)
        if img is not None:
            try:
                name, student_id = os.path.splitext(filename)[0].split('_')
                if student_id in student_ids:
                    images.append(img)
                    classNames.append(student_ids[student_id])
                else:
                    print(f"[WARNING] USN {student_id} not found in students.csv")
            except ValueError:
                print(f"[WARNING] Invalid filename format: {filename}")
        else:
            print(f"[WARNING] Could not load image: {filename}")

def findEncodings(images):
    encodeList = []
    for img in images:
        img = cv2.cvtColor(img, cv2.COLOR_BGR2RGB)
        encodes = face_recognition.face_encodings(img)
        if encodes:
            encodeList.append(encodes[0])
    return encodeList

encodeListKnown = findEncodings(images)
print(f'[INFO] Total faces encoded: {len(encodeListKnown)}')

# Prepare daily attendance file
today_date = datetime.now().strftime('%Y-%m-%d')
daily_file = os.path.join(attendance_dir, f"attendance_{today_date}.csv")

if not os.path.exists(daily_file):
    with open(daily_file, 'w', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(['Student ID', 'Name', 'Time', 'Status'])
    print(f"[INFO] Created daily attendance file: {daily_file}")
else:
    print(f"[INFO] Using existing attendance file: {daily_file}")

# Cutoff time for attendance
cutoff_dt = datetime.combine(datetime.today(), time(9, 0, 0))  # 9:00 AM cutoff

def markAttendance(student_id, name, now):
    with open(daily_file, 'r+') as f:
        lines = f.readlines()
        studentIdList = [line.split(',')[0] for line in lines[1:]]
        if student_id not in studentIdList:
            dtString = now.strftime('%H:%M:%S')
            status = 'Present'
            if now > cutoff_dt:
                status = 'Late'
            f.write(f'{student_id},{name},{dtString},{status}\n')
            print(f"[INFO] Marked {status}: {student_id} - {name} at {dtString}")

def send_email_alert(name, email, reason):
    try:
        msg = MIMEMultipart()
        msg['From'] = EMAIL_ADDRESS
        msg['To'] = email
        msg['Subject'] = 'Attendance Alert'

        body = f"Dear {name},\n\n{reason}\n\nRegards,\nAttendance Monitoring System"
        msg.attach(MIMEText(body, 'plain'))

        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
        server.sendmail(EMAIL_ADDRESS, email, msg.as_string())
        server.quit()
        print(f"[INFO] Email sent to {name} ({email})")
    except Exception as e:
        print(f"[ERROR] Failed to send email to {name}: {e}")

def notify_absentees():
    present_ids = set()
    cutoff_time = datetime.strptime('24:00:00', '%H:%M:%S')
    with open(daily_file, 'r') as f:
        next(f)
        for line in f:
            student_id, name, time_str, status = line.strip().split(',', 3)
            recorded_time = datetime.strptime(time_str, '%H:%M:%S')
            if recorded_time <= cutoff_time:
                present_ids.add(student_id)

    for student_id, name in student_ids.items():
        if student_id not in present_ids:
            email = student_emails.get(student_id)
            if email:
                send_email_alert(name, email, "You were marked absent for today's class before 9:00 AM.")

def update_summary():
    summary_path = os.path.join(attendance_dir, "Attendance_Summary.xlsx")
    today_summary_path = os.path.join(attendance_dir, f"summary_{today_date}.xlsx")

    all_files = [f for f in os.listdir(attendance_dir) if f.startswith("attendance_") and f.endswith(".csv")]
    attendance_count = {usn: 0 for usn in student_ids}
    total_days = len(all_files)

    for file in all_files:
        df = pd.read_csv(os.path.join(attendance_dir, file))
        for usn in df['Student ID']:
            if usn in attendance_count:
                attendance_count[usn] += 1

    summary = []
    for usn, name in student_ids.items():
        present = attendance_count[usn]
        percentage = round((present / total_days) * 100, 2) if total_days > 0 else 0
        summary.append([usn, name, present, total_days, percentage])

    summary_df = pd.DataFrame(summary, columns=['USN', 'Name', 'Days Present', 'Total Days', 'Percentage'])

    # Save daily snapshot
    summary_df.to_excel(today_summary_path, index=False, engine='openpyxl')

    # Save full summary
    summary_df.to_excel(summary_path, index=False)

    # Highlight Percentage < 75% in red and late status in yellow in summary excel
    wb = load_workbook(summary_path)
    ws = wb.active

    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    # Highlight attendance % < 75 in red
    ws.conditional_formatting.add(
        f"E2:E{ws.max_row}",
        CellIsRule(operator='lessThan', formula=['75'], fill=red_fill)
    )
    wb.save(summary_path)
    print(f"[INFO] Summary with highlights saved at {summary_path}")
    print(f"[INFO] Daily summary saved at {today_summary_path}")

    # Send email alerts for low attendance
    for _, row in summary_df.iterrows():
        if row['Percentage'] < 75:
            email = student_emails.get(row['USN'])
            if email:
                send_email_alert(row['Name'], email, f"Your attendance is below 75%. It is currently {row['Percentage']}%.")

# Define end time as cutoff + 1 hour
end_time = cutoff_dt + timedelta(hours=0.1)

# Start webcam for live face recognition
cap = cv2.VideoCapture(0)
while True:
    now = datetime.now()
    if now >= end_time:
        print("[INFO] Attendance session ended: past 1 hour after cutoff time.")
        break

    success, img = cap.read()
    if not success:
        print("[ERROR] Failed to access webcam.")
        break

    imgSmall = cv2.resize(img, (0, 0), fx=0.25, fy=0.25)
    imgSmall = cv2.cvtColor(imgSmall, cv2.COLOR_BGR2RGB)
    facesCurFrame = face_recognition.face_locations(imgSmall)
    encodesCurFrame = face_recognition.face_encodings(imgSmall, facesCurFrame)

    for encodeFace, faceLoc in zip(encodesCurFrame, facesCurFrame):
        matches = face_recognition.compare_faces(encodeListKnown, encodeFace)
        faceDis = face_recognition.face_distance(encodeListKnown, encodeFace)
        if len(faceDis) > 0:
            matchIndex = np.argmin(faceDis)
            if matches[matchIndex]:
                name = classNames[matchIndex].upper()
                student_id = list(student_ids.keys())[matchIndex]
                y1, x2, y2, x1 = [v * 4 for v in faceLoc]
                cv2.rectangle(img, (x1, y1), (x2, y2), (0, 255, 0), 2)
                cv2.putText(img, f'{name} ({student_id})', (x1 + 6, y2 - 6),
                            cv2.FONT_HERSHEY_SIMPLEX, 1, (255, 255, 255), 2)
                markAttendance(student_id, name, now)
            else:
                y1, x2, y2, x1 = [v * 4 for v in faceLoc]
                cv2.rectangle(img, (x1, y1), (x2, y2), (0, 0, 255), 2)
                cv2.putText(img, 'UNKNOWN', (x1 + 6, y2 - 6),
                            cv2.FONT_HERSHEY_SIMPLEX, 1, (255, 255, 255), 2)

    cv2.imshow('Webcam', img)
    key = cv2.waitKey(1) & 0xFF
    if key == ord('q'):
        print("[INFO] Manual quit pressed.")
        break

cap.release()
cv2.destroyAllWindows()

# After attendance session ends, notify absentees and update summary
notify_absentees()
update_summary()
