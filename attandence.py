# === Imports === 
import cv2
import face_recognition
import numpy as np
import os
import pandas as pd
import geocoder
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import RPi.GPIO as GPIO
from RPLCD.i2c import CharLCD
import time
import atexit

# === Setup ===
def speak(text):
    print("VOICE:", text)
    os.system(f'espeak "{text}" 2>/dev/null')

GPIO.setwarnings(False)
lcd = CharLCD('PCF8574', 0x27, cols=16, rows=2)
lcd.clear()

def lcd_display(line1, line2=""):
    lcd.clear()
    lcd.write_string(line1)
    if line2:
        lcd.cursor_pos = (1, 0)
        lcd.write_string(line2)

BULB_PIN = 17
GPIO.setmode(GPIO.BCM)
GPIO.setup(BULB_PIN, GPIO.OUT)
GPIO.output(BULB_PIN, GPIO.LOW)

def cleanup():
    GPIO.cleanup()
    lcd.clear()

atexit.register(cleanup)

# === Variables ===
known_dir = 'known_faces'
excel_file = 'attendance.xlsx'
columns = ['Name', 'Roll Number', 'Date', 'Time', 'Subject', 'Entry/Exit', 'Location', 'Status', 'Match Details', 'Email Sent']
CAMPUS_LAT = 17.384
CAMPUS_LNG = 78.4564
LOCATION_THRESHOLD = 0.01

# === Email Config ===
SENDER_EMAIL = "buchikondamadhuri@gmail.com"
SENDER_PASSWORD = "wbqgytlevkjjrdek"   

# === Parent Emails ===
parent_emails = {
    '22361A0545': 'buchikondaharshitha@gmail.com',
    '22361A0518': 'ayeshamehreen026@gmail.com',
    '22361A0525': 'bhavanireddypadamati@gmail.com',
    '22361A0503': 'adithyakanna7@gmail.com'
}

# === Functions ===
def format_excel(filepath):
    wb = load_workbook(filepath)
    ws = wb.active
    ws.merge_cells('A1:J1')
    cell = ws['A1']
    cell.value = "Smart Attendance System"
    cell.fill = PatternFill(start_color='800000', end_color='800000', fill_type='solid')
    cell.font = Font(bold=True, color='FFFF00', size=14)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    for col in range(1, 11):  
        ws.column_dimensions[get_column_letter(col)].width = 20
    wb.save(filepath)

if not os.path.exists(excel_file):
    df = pd.DataFrame(columns=columns)
    df.to_excel(excel_file, index=False, startrow=3)
    format_excel(excel_file)

known_encodings, known_names = [], []
for filename in os.listdir(known_dir):
    if filename.lower().endswith(('.jpg', '.png', '.jpeg', '.jfif')):
        img = face_recognition.load_image_file(os.path.join(known_dir, filename))
        enc = face_recognition.face_encodings(img)
        if enc:
            known_encodings.append(enc[0])
            known_names.append(os.path.splitext(filename)[0])

def send_email(to_email, subject, message):
    msg = MIMEMultipart()
    msg['From'] = SENDER_EMAIL
    msg['To'] = to_email
    msg['Subject'] = subject
    msg.attach(MIMEText(message, 'plain'))

    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.send_message(msg)
        server.quit()
        print(f"Email sent to {to_email}")
    except Exception as e:
        print(f"Failed to send email to {to_email}: {e}")

def is_on_campus():
    try:
        g = geocoder.ip('me')
        lat, lng = g.latlng
        if abs(lat - CAMPUS_LAT) < LOCATION_THRESHOLD and abs(lng - CAMPUS_LNG) < LOCATION_THRESHOLD:
            return True, f"{lat},{lng}"
    except:
        pass
    return False, "Location unknown"

def attendance_already_marked(student, session, date_str):
    df = pd.read_excel(excel_file, skiprows=3, engine='openpyxl')
    existing = df[(df['Name'] == student) & (df['Date'] == date_str) & (df['Entry/Exit'] == session)]
    return not existing.empty

def entry_marked(student, date_str):
    df = pd.read_excel(excel_file, skiprows=3, engine='openpyxl')
    existing = df[(df['Name'] == student) & (df['Date'] == date_str) & (df['Entry/Exit'] == "Entry")]
    return not existing.empty

def take_attendance():
    now = datetime.now()
    date_str = now.strftime('%Y-%m-%d')

    if now.time() < datetime.strptime("18:00:00", "%H:%M:%S").time():
        session = "Entry"
    elif now.time() > datetime.strptime("23:00:00", "%H:%M:%S").time():
        session = "Exit"
    else:
        speak("You are late. Attendance window is closed.")
        lcd_display("Window Closed", "You are late")
        time.sleep(3)
        lcd_display("Try before 10", "Or after 11 PM")
        time.sleep(3)
        return

    cap = cv2.VideoCapture(0)
    if not cap.isOpened():
        speak("Camera not accessible.")
        lcd_display("Camera Error")
        return

    lcd_display("Activating", "Camera...Wait")
    speak("Activating camera. Please wait.")

    for _ in range(10):
        ret, _ = cap.read()
        if not ret:
            continue
        time.sleep(0.1)

    speak("Camera activated.")
    lcd_display("Looking for", "your face")

    face_found = False
    timeout = time.time() + 30

    while not face_found and time.time() < timeout:
        ret, frame = cap.read()
        if not ret:
            continue

        rgb_frame = cv2.cvtColor(cv2.resize(frame, (0, 0), fx=0.25, fy=0.25), cv2.COLOR_BGR2RGB)
        faces = face_recognition.face_locations(rgb_frame)

        if not faces:
            lcd_display("No face found")
            speak("No face found. Please adjust.")
            time.sleep(2)
            continue

        encodings = face_recognition.face_encodings(rgb_frame, faces)

        for enc in encodings:
            matches = face_recognition.compare_faces(known_encodings, enc)
            if True in matches:
                index = np.argmin(face_recognition.face_distance(known_encodings, enc))
                name = known_names[index]

                student, roll = (name.split('_', 1) if '_' in name else (''.join(filter(str.isalpha, name)), ''.join(filter(str.isdigit, name))))

                df = pd.read_excel(excel_file, skiprows=3, engine='openpyxl')
                record = df[(df['Name'] == student) & (df['Date'] == date_str) & (df['Entry/Exit'] == session)]

                if not record.empty:
                    speak(f"{student} already marked {session.lower()}")
                    lcd_display("Already marked", session)
                    cap.release()
                    return

                if session == "Exit" and not entry_marked(student, date_str):
                    speak(f"Entry attendance not found for {student}. Cannot mark exit.")
                    lcd_display("Entry missing", "Cannot mark exit")
                    cap.release()
                    return

                time_str = now.strftime('%H:%M:%S')
                subject = "Smart Attendance"
                on_campus, location = is_on_campus()
                status = "Present" if on_campus else "Location not matched"

                distance = face_recognition.face_distance(known_encodings, enc)[index]
                match_details = f"Matched {name} with distance {distance:.2f}"

                row = {
                    'Name': student,
                    'Roll Number': "'" + roll,
                    'Date': date_str,
                    'Time': time_str,
                    'Subject': subject,
                    'Entry/Exit': session,
                    'Location': location,
                    'Status': status,
                    'Match Details': match_details,
                    'Email Sent': 'Yes'
                }

                df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
                with pd.ExcelWriter(excel_file, engine='openpyxl', mode='w') as writer:
                    df.to_excel(writer, index=False, startrow=3)
                format_excel(excel_file)

                if status == "Present":
                    lcd_display("Attendance", "Marked")
                    GPIO.output(BULB_PIN, GPIO.HIGH)
                    time.sleep(2)
                    lcd_display(roll, student)
                    time.sleep(3)
                    GPIO.output(BULB_PIN, GPIO.LOW)
                else:
                    lcd_display("Location Error", "Absent")

                speak(f"{student} marked {status}")

                parent_email = parent_emails.get(roll)
                if parent_email:
                    email_subject = "Attendance Notification"
                    email_text = f"Dear Parent, your child {student} (Roll No: {roll}) attendance marked: {session} - {status} on {date_str} at {time_str}."
                    send_email(parent_email, email_subject, email_text)
                    speak("Email notification sent to parent.")

                face_found = True
                cap.release()
                return
            else:
                lcd_display("Face not", "Recognized")
                speak("Face not recognized")
                time.sleep(2)

    cap.release()
    lcd_display("Timeout", "Try again")
    speak("Face not recognized. Try again later.")

# === Main ===
if __name__ == "__main__":
    while True:
        take_attendance()
        speak("Is there anyone else to mark their attendance? Please answer yes or no.")
        lcd_display("Anyone else?", "yes/no")
        response = input("Is there anyone else to mark their attendance? (yes/no): ").strip().lower()
        if response != 'yes':
            speak("Attendance session ended.")
            lcd_display("Session Ended")
            time.sleep(5)
            lcd.clear()
            break