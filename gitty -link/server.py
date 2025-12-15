import os
import json
from flask import Flask, request, jsonify
from flask_cors import CORS, cross_origin
import win32com.client as win32
import pythoncom  # <--- ייבוא חדש וקריטי לפתרון שגיאת ה-COM

app = Flask(__name__)
CORS(app)


def create_outlook_draft(recipient, subject, body, attachment_path=None):
    """
    פונקציה ליצירת טיוטה ב-Outlook באמצעות אוטומציית COM.
    """
    try:
        # **תיקון קריטי לשגיאת CoInitialize:**
        # מאתחל את ה-COM עבור ה-thread הנוכחי לפני יצירת אובייקט Outlook.
        pythoncom.CoInitialize()

        # 1. יצירת אובייקט Outlook
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0)  # 0 מייצג פריט דואר

        # 2. הגדרת פרטי ההודעה
        mail.To = recipient
        mail.Subject = subject
        mail.HTMLBody = body
        mail.Save()

        # 3. צירוף קובץ (אם קיים)
        if attachment_path and os.path.exists(attachment_path):
            mail.Attachments.Add(attachment_path)
            print(f"--- הצלחה בצירוף קובץ: {attachment_path}")
        elif attachment_path:
            print(f"--- אזהרה: קובץ מצורף לא נמצא בנתיב: {attachment_path}. הטיוטה נוצרה ללא קובץ.")

        mail.Save()
        print(f"✅ נוצרה טיוטה בהצלחה עבור: {recipient}")
        return True

    except Exception as e:
        # לכידת שגיאות COM מפורטות לדיבוג
        print("----------------------------------------------------------------------")
        print(f"❌ שגיאה חמורה באוטומציית Outlook (COM Error): {e}")
        print("----------------------------------------------------------------------")
        return False
    finally:
        # חובה לנקות את ה-COM לאחר השימוש
        pythoncom.CoUninitialize()


@app.route('/create_drafts', methods=['POST'])
@cross_origin()
# שאר הפונקציה handle_draft_request נשארת כפי שהייתה
def handle_draft_request():
    try:
        data = request.json
        # ... (שאר קוד שליפת הנתונים נשאר זהה)
        recipients = data.get('recipients', '')
        subject = data.get('subject', '')
        body = data.get('body', '')
        attachment_path = data.get('attachment_path', '')

        if not recipients:
            return jsonify({'status': 'error', 'message': 'נמענים חסרים.'}), 400

        # קריאה לפונקציה ליצירת הטיוטה
        if create_outlook_draft(recipients, subject, body, attachment_path):
            return jsonify({
                'status': 'success',
                'message': f'נוצרו טיוטות בהצלחה עבור: {recipients}'
            })
        else:
            # אם הפונקציה נכשלה, נחזיר הודעת שגיאה מפורטת
            return jsonify({
                'status': 'error',
                'message': 'שגיאה פנימית בשרת בעת יצירת הטיוטה. בדוק את הטרמינל לפרטים.'
            }), 500

    except Exception as e:
        # אם יש כשל בטיפול בבקשה עצמה (למשל, JSON לא תקין)
        return jsonify({
            'status': 'error',
            'message': f'כשל כללי בשרת: {str(e)}'
        }), 500


if __name__ == '__main__':
    print("*** שרת גשר Outlook הופעל על פורט 5000 ***")
    print("מחכה לבקשות POST מהדפדפן...")
    app.run(debug=True)