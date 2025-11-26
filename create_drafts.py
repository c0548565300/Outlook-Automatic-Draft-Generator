from flask import Flask, request, jsonify
from flask_cors import CORS
import os
import win32com.client as win32
import tempfile
import json
import pythoncom   


app = Flask(__name__)
CORS(app)  # מאפשר ל־JS לשלוח בקשות לשרת

@app.route('/send_email', methods=['POST'])
def send_email():
    pythoncom.CoInitialize()   # ← מוסיף את זה
    subject = request.form.get('subject')
    body = request.form.get('body')
    recipients = json.loads(request.form.get('recipients', '[]'))

    attachment = request.files.get('attachment')
    if not attachment:
        return jsonify({"status": "error", "message": "לא נבחר קובץ"}), 400

    # שמירה זמנית של הקובץ
    temp_dir = tempfile.gettempdir()
    attachment_path = os.path.join(temp_dir, attachment.filename)
    attachment.save(attachment_path)

    # יצירת חיבור ל-Outlook
    outlook = win32.Dispatch('outlook.application')

    for recipient in recipients:
        mail = outlook.CreateItem(0)
        mail.Subject = subject
        mail.Body = body
        mail.To = recipient.strip()
        mail.Attachments.Add(attachment_path)
        mail.Display()  # פותח טיוטה

    return jsonify({"status": "success"}), 200

if __name__ == "__main__":
    app.run(debug=True)
