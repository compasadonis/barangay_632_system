import io
import os
import shutil
import sqlite3
import tempfile
import unittest

import app as app_module
from config import Config
from models import (
    ActivityLog, BarangayID, BarangayIDTemplate, CertificateTemplate,
    Clearance, Household, Indigency, Resident, User,
)
from werkzeug.security import generate_password_hash


class RevisionIntegrationTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp_dir = tempfile.mkdtemp(prefix="barangay_revision_test_")
        cls.test_db = os.path.join(cls.temp_dir, "test.db")
        shutil.copy2(app_module.DB_PATH, cls.test_db)
        with sqlite3.connect(cls.test_db) as test_connection:
            test_connection.execute(
                "UPDATE user SET password=? WHERE username='captain'",
                (generate_password_hash("captain123"),),
            )
            test_connection.commit()

        app_module.DB_PATH = cls.test_db
        app_module.BACKUP_DIR = os.path.join(cls.temp_dir, "backups")
        app_module.TEMPLATE_DB = os.path.join(cls.temp_dir, "empty_template.db")
        app_module.ID_PHOTO_DIR = os.path.join(cls.temp_dir, "id_photos")
        os.makedirs(app_module.BACKUP_DIR, exist_ok=True)
        os.makedirs(app_module.ID_PHOTO_DIR, exist_ok=True)
        Config.SQLALCHEMY_DATABASE_URI = "sqlite:///" + cls.test_db

        cls.app = app_module.create_app()
        cls.app.config.update(TESTING=True)
        cls.client = cls.app.test_client()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.temp_dir, ignore_errors=True)

    def csrf(self):
        with self.client.session_transaction() as browser_session:
            return browser_session["_csrf_token"]

    def post(self, path, data=None, **kwargs):
        payload = dict(data or {})
        payload["_csrf_token"] = self.csrf()
        return self.client.post(path, data=payload, **kwargs)

    def login(self, username, password):
        self.client.get("/login")
        return self.post("/login", {"username": username, "password": password})

    def test_complete_revision_workflow(self):
        self.assertEqual(self.client.get("/clearance").status_code, 302)
        self.client.get("/login")
        self.assertEqual(
            self.client.post("/login", data={"username": "captain", "password": "captain123"}).status_code,
            400,
        )

        response = self.login("captain", "captain123")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(self.client.get("/clearance").status_code, 200)
        self.assertEqual(self.client.get("/account_settings").status_code, 200)
        self.assertEqual(self.client.get("/certificate_templates").status_code, 200)
        self.assertEqual(self.client.get("/activity_log").status_code, 200)

        response = self.post("/clearance", {
            "first_name": "Revision",
            "middle_name": "Audit",
            "last_name": "Tester",
            "gender": "Other",
            "address": "632 Test Street",
            "birthday": "2000-05-10",
            "birthplace": "Manila",
            "civil_status": "Single",
            "relationship_to_head": "Head",
            "date_issued": "2026-01-31",
            "purpose": "Testing",
        })
        self.assertEqual(response.status_code, 302)
        with self.app.app_context():
            clearance = Clearance.query.filter_by(first_name="Revision", last_name="Tester").one()
            clearance_id = clearance.id
            self.assertEqual(clearance.valid_until.isoformat(), "2026-07-31")
            self.assertEqual(clearance.status, "Valid")

        self.assertEqual(self.post(f"/clearance/receipt/{clearance_id}", {"receipt_number": ""}).status_code, 302)
        self.assertEqual(self.client.get(f"/certificate/clearance/{clearance_id}").status_code, 200)
        self.assertEqual(self.post(f"/clearance/delete/{clearance_id}").status_code, 302)
        with self.app.app_context():
            self.assertIsNotNone(Clearance.query.get(clearance_id).archived_at)

        self.assertIn(b"Administrator Password", self.client.get("/archive").data)
        self.assertEqual(self.post("/archive", {"verify_sensitive_access": "1", "admin_password": "captain123"}).status_code, 302)
        self.assertEqual(self.client.get("/archive").status_code, 200)
        self.assertEqual(self.post(f"/archive/restore/clearance/{clearance_id}").status_code, 302)
        with self.app.app_context():
            self.assertIsNone(Clearance.query.get(clearance_id).archived_at)

        response = self.post("/account/add", {
            "username": "revision_staff",
            "password": "TempPass1!",
            "role": "staff",
            "permissions": ["dashboard", "barangay_id"],
        })
        self.assertEqual(response.status_code, 302)
        self.client.get("/logout")
        response = self.login("revision_staff", "TempPass1!")
        self.assertIn("/change_password", response.headers["Location"])
        self.assertEqual(self.client.get("/barangay_id").status_code, 302)
        self.assertEqual(self.post("/change_password", {
            "current_password": "TempPass1!",
            "new_password": "NewSecure2@",
            "confirm_password": "NewSecure2@",
        }).status_code, 302)
        self.assertEqual(self.client.get("/barangay_id").status_code, 200)
        self.assertEqual(self.client.get("/clearance").status_code, 403)

        self.client.get("/logout")
        self.login("captain", "captain123")
        self.assertIn(b"Administrator Password", self.client.get("/backup_recovery").data)
        self.assertEqual(self.post("/backup_recovery", {
            "verify_sensitive_access": "1",
            "admin_password": "captain123",
        }).status_code, 302)
        self.assertEqual(self.client.get("/backup_recovery").status_code, 200)
        backup_response = self.post("/backup_database", {"admin_password": "captain123"})
        self.assertEqual(backup_response.status_code, 200)
        backup_bytes = backup_response.get_data()
        backup_response.close()
        restored_file = os.path.join(self.temp_dir, "downloaded.db")
        with open(restored_file, "wb") as output_file:
            output_file.write(backup_bytes)
        with sqlite3.connect(restored_file) as backup_connection:
            self.assertEqual(backup_connection.execute("PRAGMA integrity_check").fetchone()[0], "ok")

        restore_response = self.post(
            "/restore_database",
            {
                "admin_password": "captain123",
                "db_file": (io.BytesIO(backup_bytes), "verified_backup.db"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(restore_response.status_code, 302)

        with self.app.app_context():
            update_log = ActivityLog.query.filter_by(action="ARCHIVE", table_name="clearance").order_by(ActivityLog.id.desc()).first()
            self.assertIsNotNone(update_log)
            self.assertTrue(update_log.user_role)
            self.assertTrue(update_log.module)
            self.assertTrue(update_log.previous_values)
            self.assertTrue(update_log.new_values)
            self.assertTrue(update_log.changed_fields)
            staff = User.query.filter_by(username="revision_staff").one()
            self.assertFalse(staff.must_change_password)
            self.assertIsNotNone(ActivityLog.query.filter_by(action="RESTORE DATABASE").first())

    def test_id_photo_templates_and_household_matching(self):
        self.client.get("/logout")
        self.login("captain", "captain123")

        clearance_response = self.post("/clearance", {
            "first_name": "Maria",
            "last_name": "Matching",
            "address": "Household Match Avenue",
            "gender": "Female",
            "birthday": "1998-02-14",
            "birthplace": "Manila",
            "civil_status": "Single",
            "relationship_to_head": "Head",
            "date_issued": "2026-07-17",
            "purpose": "Template test",
        })
        self.assertEqual(clearance_response.status_code, 302)

        id_response = self.post(
            "/barangay_id",
            {
                "first_name": "Jose",
                "last_name": "Matching",
                "address": "Household Match Avenue",
                "gender": "Male",
                "registered_voter": "Yes",
                "birthday": "2001-03-05",
                "relationship_to_head": "Son",
                "date_issued": "2026-07-17",
                "purpose": "Resident identification",
                "photo_upload": (io.BytesIO(b"\x89PNG\r\n\x1a\noptional-photo"), "resident.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(id_response.status_code, 302)

        with self.app.app_context():
            clearance = Clearance.query.filter_by(first_name="Maria", last_name="Matching").one()
            barangay_id = BarangayID.query.filter_by(first_name="Jose", last_name="Matching").one()
            barangay_id_number = barangay_id.id
            clearance_number = clearance.id
            stored_photo = barangay_id.photo_path
            self.assertTrue(stored_photo.startswith("uploads/barangay_id/"))
            self.assertEqual(clearance.household_id, barangay_id.household_id)
            self.assertEqual(
                Household.query.filter_by(household_name="Matching", address="Household Match Avenue").count(),
                1,
            )
            self.assertEqual(Resident.query.filter_by(household_id=barangay_id.household_id).count(), 2)

        suggestions = self.client.get(
            "/api/household_suggestions?last_name=Matching"
        )
        self.assertEqual(suggestions.status_code, 200)
        self.assertEqual(len(suggestions.get_json()["matches"]), 1)
        self.assertEqual(len(suggestions.get_json()["matches"][0]["members"]), 2)

        id_print = self.client.get(f"/certificate/barangay_id/{barangay_id_number}")
        self.assertEqual(id_print.status_code, 200)
        self.assertIn(b"id-card front", id_print.data)
        self.assertIn(b"id-card back", id_print.data)
        self.assertIn(stored_photo.encode(), id_print.data)

        self.assertEqual(self.client.get("/barangay_id_templates").status_code, 200)
        id_template_response = self.post("/barangay_id_templates", {
            "name": "Custom Blue Resident ID",
            "header_line": "Republic of the Philippines",
            "city_line": "City of Manila",
            "barangay_line": "BARANGAY 632 TEST",
            "id_title": "OFFICIAL RESIDENT CARD",
            "back_heading": "RESIDENT IDENTIFICATION",
            "back_text": "This is the editable back design.",
            "emergency_text": "Barangay contact center",
            "footer_text": "Return to Barangay 632.",
            "captain_name": "Captain Template",
            "primary_color": "#123456",
            "secondary_color": "#234567",
            "accent_color": "#abcdef",
            "front_background": "#f4f7ff",
            "back_background": "#fffaf0",
            "font_family": "Georgia",
        })
        self.assertEqual(id_template_response.status_code, 302)
        self.assertIn(b"OFFICIAL RESIDENT CARD", self.client.get(f"/certificate/barangay_id/{barangay_id_number}").data)

        certificate_template_response = self.post("/certificate_templates", {
            "name": "Editable Complete Certificate",
            "header_text": "CUSTOM CERTIFICATE HEADER",
            "footer_text": "Custom footer",
            "captain_name": "Captain Template",
            "officials_text": "Official One",
            "watermark_text": "CUSTOM",
            "font_family": "Georgia",
            "font_size": "13",
            "line_spacing": "1.6",
            "margin_top": "18",
            "margin_right": "18",
            "margin_bottom": "18",
            "margin_left": "18",
            "document_layout": "landscape",
            "primary_color": "#123456",
            "accent_color": "#abcdef",
            "border_style": "solid",
            "clearance_title": "CUSTOM CLEARANCE TITLE",
            "clearance_body": "Certified resident: [RESIDENT_NAME].\n\nAddress: [ADDRESS].",
            "indigency_title": "CUSTOM INDIGENCY",
            "indigency_body": "Resident: [RESIDENT_NAME].",
            "good_moral_title": "CUSTOM GOOD MORAL",
            "good_moral_body": "Resident: [RESIDENT_NAME].",
            "first_job_title": "CUSTOM FIRST JOB",
            "first_job_body": "Resident: [RESIDENT_NAME].",
        })
        self.assertEqual(certificate_template_response.status_code, 302)
        certificate_print = self.client.get(f"/certificate/clearance/{clearance_number}")
        self.assertEqual(certificate_print.status_code, 200)
        self.assertIn(b"CUSTOM CLEARANCE TITLE", certificate_print.data)
        self.assertIn(b"Maria Matching", certificate_print.data)

        with self.app.app_context():
            self.assertEqual(BarangayIDTemplate.query.filter_by(is_active=True).one().id_title, "OFFICIAL RESIDENT CARD")
            template = CertificateTemplate.query.filter_by(is_active=True).one()
            self.assertEqual(template.document_layout, "landscape")
            self.assertEqual(template.clearance_title, "CUSTOM CLEARANCE TITLE")

        remove_response = self.post(f"/barangay_id/edit/{barangay_id_number}", {
            "first_name": "Jose",
            "last_name": "Matching",
            "address": "Household Match Avenue",
            "gender": "Male",
            "registered_voter": "Yes",
            "birthday": "2001-03-05",
            "relationship_to_head": "Son",
            "date_issued": "2026-07-17",
            "purpose": "Resident identification",
            "remove_photo": "1",
        })
        self.assertEqual(remove_response.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(BarangayID.query.get(barangay_id_number).photo_path)

        invalid_photo_response = self.post(
            "/barangay_id",
            {
                "first_name": "Invalid",
                "last_name": "Photo",
                "address": "Invalid Image Street",
                "gender": "Other",
                "registered_voter": "Yes",
                "birthday": "2002-04-06",
                "relationship_to_head": "Head",
                "date_issued": "2026-07-17",
                "purpose": "Resident identification",
                "photo_upload": (io.BytesIO(b"not-an-image"), "fake.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(invalid_photo_response.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(BarangayID.query.filter_by(first_name="Invalid", last_name="Photo").first())

    def test_required_fields_duplicate_blocking_and_resident_reuse(self):
        self.client.get("/logout")
        self.login("captain", "captain123")

        incomplete = self.post("/clearance", {
            "first_name": "Required",
            "last_name": "Check",
            "address": "Validation Avenue",
        })
        self.assertEqual(incomplete.status_code, 302)
        with self.app.app_context():
            self.assertIsNone(Clearance.query.filter_by(first_name="Required", last_name="Check").first())

        complete_clearance = {
            "first_name": "Unique",
            "middle_name": "Resident",
            "last_name": "DuplicateTest",
            "gender": "Female",
            "address": "Reuse Resident Street",
            "birthday": "1999-08-19",
            "birthplace": "Manila",
            "civil_status": "Single",
            "relationship_to_head": "Head",
            "date_issued": "2026-07-17",
            "purpose": "Duplicate prevention test",
        }
        self.assertEqual(self.post("/clearance", complete_clearance).status_code, 302)
        duplicate_clearance = dict(complete_clearance)
        duplicate_clearance["address"] = "A Completely Different Address"
        self.assertEqual(self.post("/clearance", duplicate_clearance).status_code, 302)

        with self.app.app_context():
            self.assertEqual(
                Clearance.query.filter_by(first_name="Unique", last_name="DuplicateTest").count(),
                1,
            )
            resident = Resident.query.filter_by(first_name="Unique", last_name="DuplicateTest").one()
            resident_id = resident.id
            clearance_id = Clearance.query.filter_by(first_name="Unique", last_name="DuplicateTest").one().id

        self.assertEqual(self.post(f"/clearance/edit/{clearance_id}", {
            "first_name": "Unique",
            "last_name": "DuplicateTest",
            "address": "Reuse Resident Street",
        }).status_code, 302)
        with self.app.app_context():
            self.assertEqual(Clearance.query.get(clearance_id).purpose, "Duplicate prevention test")

        resident_check = self.client.get(
            "/api/resident_check?rtype=clearance&first_name=Unique&middle_name=Resident"
            "&last_name=DuplicateTest&address=Another+Address&birthday=1999-08-19"
        ).get_json()
        self.assertEqual(resident_check["resident"]["id"], resident_id)
        self.assertEqual(resident_check["duplicate"]["label"], "Barangay Clearance")

        indigency_data = {
            "first_name": "Unique",
            "middle_name": "Resident",
            "last_name": "DuplicateTest",
            "gender": "Female",
            "address": "A Third Address",
            "relationship_to_head": "Head",
            "date_issued": "2026-07-17",
            "purpose": "Resident reuse test",
        }
        self.assertEqual(self.post("/indigency", indigency_data).status_code, 302)
        with self.app.app_context():
            indigency = Indigency.query.filter_by(first_name="Unique", last_name="DuplicateTest").one()
            self.assertEqual(indigency.resident_id, resident_id)
            self.assertEqual(
                Resident.query.filter_by(first_name="Unique", last_name="DuplicateTest").count(),
                1,
            )


if __name__ == "__main__":
    unittest.main()
