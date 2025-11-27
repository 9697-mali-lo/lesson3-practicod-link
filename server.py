# import os
# import win32com.client as win32
# from flask import Flask, request, jsonify
# from flask_cors import CORS
# from werkzeug.utils import secure_filename


# # הוספה נדרשת לטיפול בשגיאת CoInitialize
# import pythoncom 

# # הגדרת השרת
# app = Flask(__name__)
# CORS(app)  # מאפשר לדפדפן לגשת לשרת המקומי ללא שגיאות אבטחה

# # יצירת תיקייה זמנית לקבצים אם לא קיימת
# UPLOAD_FOLDER = 'temp_uploads'
# if not os.path.exists(UPLOAD_FOLDER):
#     os.makedirs(UPLOAD_FOLDER)

# @app.route('/create-draft', methods=['POST'])
# def create_draft():
#     try:
#         # אתחול ה-COM עבור ה-Thread הנוכחי
#         pythoncom.CoInitialize()
#         # 1. קבלת הנתונים מהטופס
#         subject = request.form.get('subject')
#         body = request.form.get('body')
#         recipients_raw = request.form.get('recipients')
        
#         # טיפול בקובץ המצורף
#         if 'file' not in request.files:
#             return jsonify({"status": "error", "message": "No file attached"}), 400
            
#         file = request.files['file']
#         filename = secure_filename(file.filename)
#         # שמירת הקובץ באופן פיזי על הדיסק (Outlook חייב נתיב אמיתי)
#         # שימוש ב-abspath חשוב כדי ש-Outlook ימצא את הקובץ
#         file_path = os.path.abspath(os.path.join(UPLOAD_FOLDER, filename))
#         file.save(file_path)

#         # 2. עיבוד רשימת הנמענים (פיצול לפי פסיק)
#         recipients_list = [email.strip() for email in recipients_raw.split(',') if email.strip()]

#         # 3. פתיחת Outlook ויצירת הטיוטות
#         outlook = win32.Dispatch('outlook.application')

#         for email in recipients_list:
#             # יצירת אובייקט מייל חדש (0 מסמל MailItem)
#             mail = outlook.CreateItem(0)
            
#             mail.To = email
#             mail.Subject = subject
#             mail.Body = body
            
#             # הוספת הקובץ המצורף
#             mail.Attachments.Add(file_path)
            
#             # פקודה זו פותחת את החלון למשתמש (לא שולחת אוטומטית)
#             mail.Display()

#         return jsonify({"status": "success", "message": f"Opened {len(recipients_list)} drafts"}), 200

#     except Exception as e:
#         print(f"Error: {e}")
#         return jsonify({"status": "error", "message": str(e)}), 500

# if __name__ == '__main__':
#     print("--------------------------------------------------")
#     print("Local Outlook Bridge is Running!")
#     print("Keep this window open for the application to work.")
#     print("--------------------------------------------------")
#     app.run(port=5000)

    

import os
import win32com.client as win32
from flask import Flask, request, jsonify
from flask_cors import CORS
from werkzeug.utils import secure_filename


# הוספה נדרשת לטיפול בשגיאת CoInitialize
import pythoncom 

# הגדרת השרת
app = Flask(__name__)
CORS(app)  # מאפשר לדפדפן לגשת לשרת המקומי ללא שגיאות אבטחה

# יצירת תיקייה זמנית לקבצים אם לא קיימת
UPLOAD_FOLDER = 'temp_uploads'
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

@app.route('/create-draft', methods=['POST'])
def create_draft():
    try:
        # אתחול ה-COM עבור ה-Thread הנוכחי
        pythoncom.CoInitialize()
        # 1. קבלת הנתונים מהטופס
        subject = request.form.get('subject')
        body = request.form.get('body')
        recipients_raw = request.form.get('recipients')
        
        # טיפול בקובץ המצורף
        if 'file' not in request.files:
            return jsonify({"status": "error", "message": "No file attached"}), 400
            
        file = request.files['file']
        filename = secure_filename(file.filename)
        # שמירת הקובץ באופן פיזי על הדיסק (Outlook חייב נתיב אמיתי)
        # שימוש ב-abspath חשוב כדי ש-Outlook ימצא את הקובץ
        file_path = os.path.abspath(os.path.join(UPLOAD_FOLDER, filename))
        file.save(file_path)

        # 2. עיבוד רשימת הנמענים (פיצול לפי פסיק)
        recipients_list = [email.strip() for email in recipients_raw.split(',') if email.strip()]

        # 3. פתיחת Outlook ויצירת הטיוטות
        outlook = win32.Dispatch('outlook.application')

        for email in recipients_list:
            # יצירת אובייקט מייל חדש (0 מסמל MailItem)
            mail = outlook.CreateItem(0)
            
            mail.To = email
            mail.Subject = subject
            mail.Body = body
            
            # הוספת הקובץ המצורף
            mail.Attachments.Add(file_path)
            
            # פקודה זו פותחת את החלון למשתמש (לא שולחת אוטומטית)
            mail.Display()

        return jsonify({"status": "success", "message": f"Opened {len(recipients_list)} drafts"}), 200

    except Exception as e:
        print(f"Error: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == '__main__':
    print("--------------------------------------------------")
    print("Local Outlook Bridge is Running!")
    print("Keep this window open for the application to work.")
    print("--------------------------------------------------")
    app.run(port=5000)
