# AK International College of Hotel Management — Student Registration Portal

A cheerful, mobile-friendly student admission & registration website tailored for **AK International College of Hotel Management** and **Counselor Chetna Mam (+91 94608 25584)**, ready for zero-build hosting on **GitHub Pages**.

## Included Features

- **Mandatory Basic Fields Only (8 fields)**:
  - Student Name, Father's Name, Mother's Name
  - Student Contact & Father's Contact (2 numbers)
  - Age, Gender, Full Residential Address
- **Everything Else Optional**:
  - Course selection, Email, DOB, Category, 10th & 12th %, Aadhaar & Jan Aadhaar numbers, Blood Group, Chef Coat Size, Hostel/Transport preference, Bank Account note
  - **Optional Document Uploads**: 10th Marksheet, 12th Marksheet, 12th Migration Certificate, Jan Aadhaar Card, Aadhaar Card, Mool Niwas (Domicile), Jati Praman Patra (Caste), Income Certificate, Bank Passbook, and **4-Page Form / Undertaking** (up to 4 page photos or 1 PDF)
  - **Live Selfie Studio**: Webcam selfie capture + photo upload fallback
  - **Digital Signature Pad**: Touch/mouse canvas pad + signature upload fallback
- **10-Minute UPI QR Payment Gateway (`+919460825584`)**:
  - Generates a live scannable UPI QR code + mobile `upi://pay` deep link
  - Active 10-minute countdown timer; QR vanishes automatically when expired or completed
  - Supports UTR / screenshot recording + optional live Bank/Payment Gateway API URL for server-side verification
- **Bottom Admin & Counselor Backend Panel**:
  - PIN-protected access (configurable inside Admin → GitHub & Security)
  - View/filter submissions, inspect uploaded docs/selfie/signature, verify payments, export CSV/JSON, customize college branding/themes/courses, add custom fields dynamically, and configure Google Sheets cloud sync.

## Important Note on GitHub Pages (Static Hosting)

GitHub Pages serves static HTML/CSS/JS files with no server backend:
1. **Cloud Submissions**: Out of the box, submissions save locally in the browser (`IndexedDB`). To collect submissions from students across any phone/device into one place, open the **Admin Panel → Cloud Backend Sync** tab and paste a free **Google Apps Script Web App URL** (ready-to-copy script included inside the Admin Panel).
2. **Automatic Bank Confirmation**: A static page cannot directly call a bank to auto-verify UPI transfers. Without a backend gateway API, the QR section records the student's 12-digit UTR / screenshot so Counselor Chetna Mam can verify it against bank SMS/passbook (or you can connect a Razorpay/Cashfree/backend endpoint URL in **Admin Panel → Payment & QR**).

## Deploy to GitHub Pages

1. Push `index.html`, `styles.css`, `qr.js`, `app.js`, and `README.md` to a GitHub repository (`main` branch).
2. In GitHub, open **Settings → Pages**.
3. Set Source to **Deploy from a branch**, select `main` and `/ (root)`, and click **Save**.
4. Open your published `https://<username>.github.io/<repo-name>/` URL!
