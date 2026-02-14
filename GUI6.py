import os
import re
import time
import threading
import warnings
from datetime import datetime
import logging
import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk
import cv2
import face_recognition
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import smtplib

warnings.filterwarnings("ignore", ".*missing ScriptRunContext.*")
logging.getLogger("streamlit.runtime.scriptrunner_utils").setLevel(logging.ERROR)

# Configuration
GUEST_ID = "0"
GUEST_NAME = "GUEST"
THRESHOLD_ABSENCE = 0.15
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 587
EMAIL_USER = os.getenv("SMTP_EMAIL_USER")
EMAIL_PASS = os.getenv("SMTP_EMAIL_PASSWORD")

# Directory and file setup
dir_path = os.path.abspath("./c++_111")
COURSE_NAME = os.path.basename(dir_path)
EXCEL_FILENAME = f"{COURSE_NAME}.xlsx"
course_code, section = COURSE_NAME.split("_")

# Email Functions
def send_email(to_address, subject, body):
    try:
        msg = MIMEMultipart()
        msg['From'] = EMAIL_USER
        msg['To'] = to_address
        msg['Subject'] = subject
        msg.attach(MIMEText(body, 'plain'))

        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(EMAIL_USER, EMAIL_PASS)
        server.send_message(msg)
        server.quit()
    except Exception:
        logging.exception(f"Failed to send email to {to_address}")

def email_status(sid, name, status):
    addr_map = student_emails
    if sid in addr_map:
        to_addr = addr_map[sid]
        subj = f"Attendance Status for {course_code} {section} – {status}"
        body = (
            f"Hello {name},\n\n"
            f"Your attendance status for {course_code} - Section {section},\n"
            f"is: {status}\n\n"
            "Regards,\n"
            "Attendance System"
        )
        threading.Thread(target=send_email, args=(to_addr, subj, body), daemon=True).start()

# Excel Functions
def init_excel():
    if not os.path.exists(EXCEL_FILENAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Attendance"
        ws.append(["ID", "Full Name"])
        wb.save(EXCEL_FILENAME)

def add_student(sid, name):
    wb = load_workbook(EXCEL_FILENAME)
    ws = wb["Attendance"]
    ws.append([sid, name])
    wb.save(EXCEL_FILENAME)
    wb.close()

def read_roster():
    wb = load_workbook(EXCEL_FILENAME)
    ws = wb["Attendance"]
    roster = {}
    for r in range(2, ws.max_row + 1):
        sid = ws.cell(r, 1).value
        name = ws.cell(r, 2).value
        if sid:
            roster[str(sid)] = name
    wb.close()
    return roster

def prepare_today():
    wb = load_workbook(EXCEL_FILENAME)
    ws = wb["Attendance"]
    today = datetime.now().strftime("%Y-%m-%d")
    hdrs = [c.value for c in ws[1]]
    if today in hdrs:
        idx = hdrs.index(today) + 1
        for r in range(2, ws.max_row + 1):
            ws.cell(r, idx).value = None
    else:
        last_date_idx = max(i for i, val in enumerate(hdrs) if isinstance(val, str) and val.count("-") == 2) + 2
        ws.insert_cols(last_date_idx)
        ws.cell(1, last_date_idx).value = today
        idx = last_date_idx

    red = PatternFill("solid", fgColor="FFC7CE")
    for r in range(2, ws.max_row + 1):
        sid = str(ws.cell(r, 1).value)
        ws.cell(r, idx).value = "Absent"
        ws.cell(r, idx).fill = red

    wb.save(EXCEL_FILENAME)
    wb.close()

def mark_present(sid, name):
    if sid in marked:
        return
    wb = load_workbook(EXCEL_FILENAME)
    ws = wb["Attendance"]
    today = datetime.now().strftime("%Y-%m-%d")
    hdrs = [c.value for c in ws[1]]
    if today not in hdrs:
        wb.close()
        return
    idx = hdrs.index(today) + 1
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r,1).value) == sid:
            ws.cell(r, idx).value = "Present"
            ws.cell(r, idx).fill = PatternFill("solid", fgColor="C6EFCE")
            marked.add(sid)
            break
    wb.save(EXCEL_FILENAME)
    wb.close()

def finalize():
    wb        = load_workbook(EXCEL_FILENAME)
    ws        = wb["Attendance"]
    hdrs      = [c.value for c in ws[1]]
    today     = datetime.now().strftime("%Y-%m-%d")
    date_cols = [i+1 for i,h in enumerate(hdrs) if h and re.match(r"^\d{4}-\d{2}-\d{2}$", h)]

    if "Attendance/Total" in hdrs:
        tc = hdrs.index("Attendance/Total") + 1
        pc = hdrs.index("Absent %") + 1
    else:
        tc = ws.max_column + 1
        ws.cell(1, tc).value = "Attendance/Total"
        pc = tc + 1
        ws.cell(1, pc).value = "Absent %"

    blue = PatternFill("solid", fgColor="BDD7EE")
    red  = PatternFill("solid", fgColor="FFC7CE")
    white  = PatternFill("solid", fgColor="FFFFFF")

    if today in hdrs:
        today_idx = hdrs.index(today) + 1
    else:
        wb.error(f"⚠️ Today's column not found: {today}")
        wb.close()
        return

    for r in range(2, ws.max_row + 1):
        sid     = str(ws.cell(r, 1).value)
        name    = ws.cell(r, 2).value
        pres    = sum(ws.cell(r,c).value == "Present" for c in date_cols)
        total   = len(date_cols)
        absent  = total - pres
        pct     = round(absent / total * 100, 1) if total else 0

        # Write summary values
        ws.cell(r, tc).value = f"{pres}/{total}"
        pct_cell = ws.cell(r, pc)
        pct_cell.value = f"{pct}%"
        pct_cell.fill = blue if pct <= 50 else red

        if total and absent / total > THRESHOLD_ABSENCE:
            ws.cell(r, 1).fill = red
            ws.cell(r, 2).fill = red
                    # Send email if absence exceeds threshold
            email_status(sid, name, f"Absent rate {pct}% – Warning")
            today_status = ws.cell(r, today_idx).value 
        else:
            ws.cell(r, 1).fill = white
            ws.cell(r, 2).fill = white      

        # Email only today's status
        today_status = ws.cell(r, today_idx).value
        if sid in student_emails and today_status:
            email_status(sid, name, today_status)

    try:
        wb.save(EXCEL_FILENAME)
    except PermissionError:
        wb.error(f"🚨 Close {EXCEL_FILENAME} in Excel first.")
    wb.close()
    


# Encoding faces
init_excel()
roster = read_roster()
student_emails = {sid: f"{sid}@ses.yu.edu.jo" for sid in roster}
marked = set()
encode_list = []
id_list = []
for fn in os.listdir(dir_path):
    img = cv2.imread(os.path.join(dir_path, fn))
    if img is None:
        continue
    parts = os.path.splitext(fn)[0].split('_')
    if len(parts) < 2:
        continue
    sid = parts[-1]
    name = ' '.join(parts[:-1])
    if sid not in roster:
        add_student(sid, name)
        roster[sid] = name
        student_emails[sid] = f"{sid}@ses.yu.edu.jo"
    encs = face_recognition.face_encodings(cv2.cvtColor(img, cv2.COLOR_BGR2RGB))
    if encs:
        encode_list.append(encs[0])
        id_list.append(sid)

# GUI Setup
root = tk.Tk()
root.title(f"Attendance for {course_code} - Section {section}")
video_label = tk.Label(root)
video_label.pack()

cap = None
running = False

def update_frame():
    global cap, running
    if not running:
        return
    ok, frame = cap.read()
    if ok:
        small = cv2.resize(frame, (0,0), fx=0.25, fy=0.25)
        rgb_small = cv2.cvtColor(small, cv2.COLOR_BGR2RGB)
        locs = face_recognition.face_locations(rgb_small)
        encs = face_recognition.face_encodings(rgb_small, locs)

        for enc, loc in zip(encs, locs):
            dists = face_recognition.face_distance(encode_list, enc)
            y1, x2, y2, x1 = [v*4 for v in loc]
            if dists.size and dists.min() < 0.50:
                idx = np.argmin(dists)
                sid = id_list[idx]
                nm = roster.get(sid, "")
                cv2.rectangle(frame, (x1,y1), (x2,y2), (0,255,0), 2)
                cv2.putText(frame, nm, (x1-100, y1-10), cv2.FONT_HERSHEY_SIMPLEX, 1, (0,255,0), 2)
                mark_present(sid, nm)
            else:
                cv2.rectangle(frame, (x1,y1), (x2,y2), (0,0,255), 2)
                cv2.putText(frame, GUEST_NAME, (x1+30,y1-10), cv2.FONT_HERSHEY_SIMPLEX, 1, (0,0,255), 2)
                mark_present(GUEST_ID, GUEST_NAME)

        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        img = Image.fromarray(rgb_frame)
        imgtk = ImageTk.PhotoImage(image=img)
        video_label.imgtk = imgtk
        video_label.configure(image=imgtk)

    video_label.after(100, update_frame)

def start_attendance():
    global running, cap
    prepare_today()
    cap = cv2.VideoCapture(0)
    running = True
    start_button.config(state=tk.DISABLED)
    stop_button.config(state=tk.NORMAL)
    update_frame()

def stop_attendance():
    global running, cap
    if cap:
        cap.release()
    finalize()
    running = False
    start_button.config(state=tk.NORMAL)
    stop_button.config(state=tk.DISABLED)
    messagebox.showinfo("Attendance", "🗒️ Attendance Finalized")

start_button = tk.Button(root, text="✅ Run Attendance", command=start_attendance, bg="green", fg="white")
start_button.pack(pady=10)

stop_button = tk.Button(root, text="🗒️ Finalize Attendance", command=stop_attendance, bg="red", fg="white", state=tk.DISABLED)
stop_button.pack(pady=5)

root.mainloop()

