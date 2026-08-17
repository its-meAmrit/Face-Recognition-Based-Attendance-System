import os
import cv2
import face_recognition
import mediapipe as mp
from openpyxl import Workbook, load_workbook
from datetime import datetime
import smtplib
from email.message import EmailMessage
import calendar
import pandas as pd


from config import (
    SENDER_EMAIL,
    SENDER_APP_PASSWORD,
    TEACHER_EMAIL,
    KNOWN_FACES_DIR,
    LOG_DIR,
    PARENT_EMAIL_PATH,
)

# Initialize MediaPipe Face Detection
mp_face_detection = mp.solutions.face_detection
mp_drawing = mp.solutions.drawing_utils
face_detection = mp_face_detection.FaceDetection(min_detection_confidence=0.6)


# Function to send email notification to parents
def send_email_notification(name, student_class, parent_email):
    msg = EmailMessage()
    msg['Subject'] = 'Attendance Alert: Absence Notification'
    msg['From'] = SENDER_EMAIL
    msg['To'] = parent_email
    msg.set_content(
        f"Dear Parent,\n\nThis is to inform you that your child, {name} from class "
        f"{student_class}, was marked absent today.\n\nBest Regards,\nSchool Attendance System"
    )

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(SENDER_EMAIL, SENDER_APP_PASSWORD)
            server.send_message(msg)
        print(f"Email sent to {parent_email} successfully!")
    except Exception as e:
        print(f"Failed to send email to {parent_email}: {e}")


# Load parent emails from Excel sheet
def load_parent_emails(parent_email_path):
    parent_emails = {}
    workbook = load_workbook(parent_email_path)
    sheet = workbook.active
    for row in sheet.iter_rows(min_row=2, values_only=True):
        student_name, student_class, parent_email = row
        parent_emails[student_name] = (student_class, parent_email)
    return parent_emails


# Function to generate attendance report
def generate_attendance_report(log_file_path):
    df = pd.read_excel(log_file_path)
    attendance_summary = df.copy()

    # Calculate attendance percentage for each student
    attendance_summary['Total Present'] = attendance_summary.iloc[:, 2:].apply(
        lambda x: (x == "Present").sum(), axis=1
    )
    attendance_summary['Total Days'] = len(attendance_summary.columns) - 2  # Subtract Name and Class columns
    attendance_summary['Attendance Percentage'] = (
        attendance_summary['Total Present'] / attendance_summary['Total Days']
    ) * 100
    return attendance_summary[['Name', 'Class', 'Total Present', 'Attendance Percentage']]


def main():
    # Ensure the log directory exists
    os.makedirs(LOG_DIR, exist_ok=True)

    # Load parent emails
    parent_emails = load_parent_emails(PARENT_EMAIL_PATH)

    # Initialize lists to store known face encodings, names, and classes
    known_face_encodings = []
    known_face_names = []
    known_face_classes = []

    # Load all images from the directory and encode them
    for filename in os.listdir(KNOWN_FACES_DIR):
        if filename.endswith(".jpg") or filename.endswith(".png"):
            image_path = os.path.join(KNOWN_FACES_DIR, filename)
            image = face_recognition.load_image_file(image_path)
            face_encodings = face_recognition.face_encodings(image)
            if face_encodings:
                face_encoding = face_encodings[0]  # Assuming only one face per image
                name_class = os.path.splitext(filename)[0].split(",")
                if len(name_class) == 2:
                    name, student_class = name_class
                    known_face_names.append(name)
                    known_face_classes.append(student_class)
                    known_face_encodings.append(face_encoding)
                else:
                    print(f"Skipping file {filename}: invalid format")
                    continue

    # Get current month and year for filename and headers
    current_month = datetime.now().month
    current_year = datetime.now().year
    month_name = calendar.month_name[current_month]
    num_days = calendar.monthrange(current_year, current_month)[1]

    # Generate the Excel file name based on current month and year
    log_file_path = os.path.join(LOG_DIR, f"attendance_{month_name}_{current_year}.xlsx")

    # Create or load the Excel file for the month
    if not os.path.exists(log_file_path):
        workbook = Workbook()
        sheet = workbook.active
        headers = ["Name", "Class"]
        headers.extend([f"{day:02d}-{month_name}" for day in range(1, num_days + 1)])
        sheet.append(headers)
        workbook.save(log_file_path)
    else:
        workbook = load_workbook(log_file_path)
        sheet = workbook.active

    # Determine the column index for today
    today_str = datetime.now().strftime("%d-%B")
    today_col = None

    for idx, cell in enumerate(sheet[1], start=1):
        if cell.value == today_str:
            today_col = idx
            break

    if today_col is None:
        raise ValueError(f"Today's date ({today_str}) not found in the header.")

    # Initialize a set to keep track of logged names for today
    logged_names = set()

    # Load already logged names for today
    for row in sheet.iter_rows(min_row=2):
        if row[today_col - 1].value == "Present":
            logged_names.add(row[0].value)

    # Initialize VideoCapture object to capture video from the camera
    cap = cv2.VideoCapture(0)

    font = cv2.FONT_HERSHEY_SIMPLEX
    font_scale = 0.6
    font_color = (255, 255, 255)  # White
    thickness = 2
    org = (10, 30)  # Position on the frame (x, y)

    while True:
        ret, frame = cap.read()

        if not ret:
            break

        # Add the current time to the frame
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cv2.putText(frame, current_time, org, font, font_scale, font_color, thickness, cv2.LINE_AA)

        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        results = face_detection.process(rgb_frame)

        if results.detections:
            face_locations = []
            for detection in results.detections:
                bboxC = detection.location_data.relative_bounding_box
                ih, iw, _ = frame.shape
                left = int(bboxC.xmin * iw)
                top = int(bboxC.ymin * ih)
                width = int(bboxC.width * iw)
                height = int(bboxC.height * ih)
                right = left + width
                bottom = top + height
                face_locations.append((top, right, bottom, left))

            face_encodings = face_recognition.face_encodings(frame, face_locations)

            for (top, right, bottom, left), face_encoding in zip(face_locations, face_encodings):
                matches = face_recognition.compare_faces(known_face_encodings, face_encoding)
                name = "Unknown"

                if True in matches:
                    first_match_index = matches.index(True)
                    name = known_face_names[first_match_index]
                    student_class = known_face_classes[first_match_index]

                    if name not in logged_names:
                        row_idx = None
                        for row in sheet.iter_rows(min_row=2):
                            if row[0].value == name:
                                row_idx = row[0].row
                                break
                        if row_idx:
                            sheet.cell(row=row_idx, column=today_col).value = "Present"
                        else:
                            new_row = [name, student_class] + [""] * num_days
                            new_row[today_col - 1] = "Present"
                            sheet.append(new_row)
                        logged_names.add(name)
                        workbook.save(log_file_path)

                # Draw rectangles and names
                cv2.rectangle(frame, (left, top), (right, bottom), (0, 0, 255), 2)
                cv2.rectangle(frame, (left, bottom - 25), (right, bottom), (0, 0, 255), cv2.FILLED)
                cv2.putText(frame, name, (left + 6, bottom - 6), font, 0.5, (255, 255, 255), 1)

        cv2.imshow('Face Recognition', frame)

        if cv2.waitKey(1) & 0xFF in [ord('x'), ord('q')]:
            break

    cap.release()
    cv2.destroyAllWindows()

    # Log absentees and send notifications to parents
    for name, student_class in zip(known_face_names, known_face_classes):
        if name not in logged_names:
            row_idx = None
            for row in sheet.iter_rows(min_row=2):
                if row[0].value == name:
                    row_idx = row[0].row
                    break
            if row_idx:
                sheet.cell(row=row_idx, column=today_col).value = "Absent"
                parent_email = parent_emails.get(name)
                if parent_email:
                    send_email_notification(name, student_class, parent_email[1])
            else:
                new_row = [name, student_class] + [""] * num_days
                new_row[today_col - 1] = "Absent"
                sheet.append(new_row)

    # Save the final Excel file
    workbook.save(log_file_path)

    # Create the report email message
    msg = EmailMessage()
    msg['Subject'] = 'Attendance Report'
    msg['From'] = SENDER_EMAIL
    msg['To'] = TEACHER_EMAIL
    msg.set_content("Please find attached the attendance report for today.")

    # Attach the Excel file
    with open(log_file_path, "rb") as f:
        file_data = f.read()
        file_name = os.path.basename(log_file_path)
        msg.add_attachment(file_data, maintype="application", subtype="octet-stream", filename=file_name)

    # Send the email
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(SENDER_EMAIL, SENDER_APP_PASSWORD)
            server.send_message(msg)
        print("Email sent successfully!")
    except Exception as e:
        print(f"Failed to send email: {e}")

    # Generate and save attendance report
    attendance_report = generate_attendance_report(log_file_path)
    attendance_report_path = os.path.join(LOG_DIR, f"attendance_report_{month_name}_{current_year}.xlsx")
    attendance_report.to_excel(attendance_report_path, index=False)
    print(f"Attendance report generated: {attendance_report_path}")


if __name__ == "__main__":
    main()
