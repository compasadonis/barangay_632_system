Barangay System - Final (single DB)
-----------------------------------
How to run:
1. (Optional) Create virtualenv and activate it.
2. Install: pip install -r requirements.txt
3. Run: python app.py
4. Open: http://127.0.0.1:5000
Existing database users and passwords are preserved during migration.
For a brand-new empty database only, the defaults are:
- captain / captain123 (admin)
- secretary / secretary123 (staff)

Revision security notes:
- New Staff accounts must change their temporary password on first login.
- Strong passwords require at least 8 characters, uppercase, lowercase, a number, and a special character.
- Backup & Recovery and Archive require the currently logged-in Administrator password.
- Delete actions archive records; archived records can be restored from System Settings > Archive Dashboard.
- Staff permissions are managed from System Settings > Account Settings.
- Complete certificate formatting and per-certificate content are managed from System Settings > Certificate Template.
- Barangay ID front/back formatting is managed from System Settings > Barangay ID Design.
- Barangay ID photos are optional and can be captured from the camera or uploaded (PNG/JPG/WEBP, up to 5 MB).
- Add Record household matching uses the resident's last name only. Address is displayed only to help distinguish multiple household matches and is not used as a search condition.
- Existing Resident Check and duplicate-document checking use the resident's name only, not the address.
- Add Record checks for an existing resident across all modules. Duplicate records of the same document type are blocked, while different document types reuse the same Resident profile.
- Required fields are enforced in both Add and Edit. Middle name, suffix, receipt number, Barangay ID photo, and phone number remain optional; non-voter proof is required only when applicable.

If the included Windows venv was moved from another folder and pip reports a launcher error:
1. Delete only the venv folder.
2. Run: py -m venv venv
3. Run: .\venv\Scripts\Activate.ps1
4. Run: python -m pip install -r requirements.txt
5. Run: python app.py
