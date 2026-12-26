# ميديا خطى — خطوات التشغيل

## 1) جوجل شيت
1. اعمل Google Sheet جديد (وخليه خاص، متعملوش Share).
2. Extensions ← Apps Script، امسح الموجود والصق محتوى `Code.gs` واحفظ.
3. اختار دالة `setup` ودوس Run ووافق على الصلاحيات.
4. من Execution log انسخ باسورد المدير (اليوزر `admin`).

## 2) نشر السكريبت
1. Deploy ← New deployment ← Web app.
2. Execute as: **Me** ، Who has access: **Anyone**.
3. انسخ الرابط اللي آخره `/exec`.

## 3) جيت هب
1. في `index.html` حط الرابط مكان `PUT_YOUR_APPS_SCRIPT_URL_HERE`.
2. ارفع `index.html` و `logo.png` على Repository.
3. Settings ← Pages ← Deploy from a branch ← main.

## ملاحظات
- أي تعديل في `Code.gs` بعد كده: Deploy ← Manage deployments ← Edit ← New version.
- الجلسة بتنتهي بعد 6 ساعات كحد أقصى وبتطلب دخول تاني.
- ما ترفعش أي باسورد على جيت هب.
