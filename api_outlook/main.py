from flask import Flask, request, jsonify
from flask_cors import CORS
import os
import tempfile
import pythoncom
import win32com.client
from werkzeug.utils import secure_filename
import re
import json

app = Flask(__name__)
CORS(app)

# פונקציה לבדוק תקינות כתובת מייל
def is_valid_email(email):
    regex = r'^[^\s@]+@[^\s@]+\.[^\s@]+$'
    return re.match(regex, email) is not None

@app.route('/sendMail', methods=['POST'])
def send_mail():
    try:
        subject = request.form.get('subject', '')
        body = request.form.get('body', '')
        recipients_json = request.form.get('recipients', '[]')
        attachment = request.files.get('attachment', None)

        # המרת JSON לרשימה
        try:
            recipients = json.loads(recipients_json)
        except json.JSONDecodeError:
            return jsonify({"status": "error", "message": "קבלת רשימת נמענים לא תקינה"}), 400

        # בדיקה של תקינות כתובות מייל
        for recipient in recipients:
            if not is_valid_email(recipient):
                return jsonify({
                    "status": "error",
                    "message": f"כתובת מייל לא חוקית: {recipient}"
                }), 400

        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch('Outlook.Application')

            for recipient in recipients:
                mail = outlook.CreateItem(0)  # olMailItem
                mail.To = recipient
                mail.Subject = subject
                mail.Body = body

                # טיפול בקובץ מצורף
                if attachment:
                    filename = secure_filename(attachment.filename)
                    tmp_path = os.path.join(tempfile.gettempdir(), filename)
                    attachment.save(tmp_path)
                    mail.Attachments.Add(tmp_path)
                    # אפשר למחוק את הקובץ הזמני לאחר ההוספה:
                    # os.remove(tmp_path)

                mail.Display()  # פותח חלון טיוטה ב-Outlook

        finally:
            pythoncom.CoUninitialize()

        return jsonify({"status": "success"}), 200

    except Exception as e:
        print("Error:", e)
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == '__main__':
    app.run(port=7232, threaded=False)
