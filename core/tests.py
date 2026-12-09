from io import BytesIO
from datetime import datetime
import os
import tempfile
from types import SimpleNamespace

from allauth.core.exceptions import ImmediateHttpResponse
from django.contrib.messages.storage.fallback import FallbackStorage
from django.contrib.auth import get_user_model
from django.test import RequestFactory, TestCase
from django.test import override_settings
from django.core import mail
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from unittest.mock import Mock, patch
from django.contrib.sessions.middleware import SessionMiddleware
from django.urls import reverse
from django.utils import timezone
from openpyxl import Workbook, load_workbook

from .models import AttendanceRecord, EmailNotificationJob, LoginAccessRequest, Meeting, Membership, Notification, School, Session, Sport, StudentSport, Team, UserProfile, Venue
from .views import (
    _management_bulk_workbook,
    _simple_status_bulk_workbook,
    build_sessions_bulk_upload_workbook,
    import_schools_from_file,
    import_sessions_from_file,
    import_sports_from_file,
    import_students_from_file,
    import_teams_from_file,
    import_trainers_from_file,
    import_venues_from_file,
    read_bulk_upload_rows,
)
from .email_notifications import queue_notification_emails, send_notification_emails
from .adapters import ChristGoogleAccountAdapter


User = get_user_model()


class AdminStudentCreationTests(TestCase):
    def test_admin_can_add_student_with_or_without_active_teams(self):
        self.client.force_login(User.objects.create_superuser("student-admin"))
        sport = Sport.objects.create(name="Cricket")
        team = Team.objects.create(sport=sport, name="First Team", team_type=Team.TeamType.UNIVERSITY, gender=Team.TeamGender.MALE, is_active=False)

        for has_active_team in (False, True):
            with self.subTest(has_active_team=has_active_team):
                team.is_active = has_active_team
                team.save(update_fields=["is_active"])
                response = self.client.get(reverse("members"))
                self.assertContains(response, 'data-bs-target="#memberModal" data-mode="create"')
                if has_active_team:
                    self.assertContains(response, 'data-bs-target="#bulkUploadModal"')
                    self.assertEqual(list(response.context["teams"]), [team])
                else:
                    self.assertContains(response, "No active teams available.")
                    self.assertContains(response, 'data-bs-target="#bulkUploadModal"')
                    self.assertFalse(response.context["teams"])
                email = f"student-{has_active_team}@christuniversity.in".lower()
                response = self.client.post(reverse("members"), {
                    "action": "create", "student_name": "Test Student", "student_email": email,
                    "teams": [team.pk] if has_active_team else [], "sports": [sport.pk] if has_active_team else [],
                    "team_types": [team.team_type] if has_active_team else [], "is_active": "on",
                })
                self.assertRedirects(response, reverse("members"))
                student = User.objects.get(email=email)
                self.assertEqual(list(Membership.objects.filter(user=student).values_list("team_id", flat=True)), [team.pk] if has_active_team else [])


class AdminStudentEntryTests(TestCase):
    def setUp(self):
        self.client.force_login(User.objects.create_superuser("entry-admin"))

    def test_individual_and_bulk_save_sports_with_and_without_teams(self):
        cricket = Sport.objects.create(name="Cricket")
        chess = Sport.objects.create(name="Chess")
        Team.objects.create(sport=cricket, name="University", team_type=Team.TeamType.UNIVERSITY, gender=Team.TeamGender.MALE)
        url = reverse("members")
        self.assertQuerySetEqual(self.client.get(url).context["sports"], [chess, cricket])
        self.assertRedirects(self.client.post(url, {
            "action": "create", "student_name": "Manual Student", "student_email": "manual@christuniversity.in",
            "sports": [cricket.pk, chess.pk], "is_active": "on",
        }), url)
        workbook = _management_bulk_workbook("students")
        lookup = workbook["_Lookups"]
        self.assertTrue(any(cell.value == "Chess" for row in lookup for cell in row))
        sheet = workbook.active
        for index, sport in enumerate((cricket, chess), start=2):
            sheet.cell(index, 1, "Bulk Student")
            sheet.cell(index, 2, f"bulk{index}@christuniversity.in")
            sheet.cell(index, 7, sport.name)
        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        created, errors = import_students_from_file(output)
        self.assertEqual((created, errors), (2, []))
        self.assertEqual(StudentSport.objects.filter(is_active=True).count(), 4)
        self.assertFalse(Membership.objects.exists())

    def test_individual_rejects_team_from_another_sport_without_creating_account(self):
        cricket = Sport.objects.create(name="Cricket")
        chess = Sport.objects.create(name="Chess")
        team = Team.objects.create(sport=cricket, name="University", team_type=Team.TeamType.UNIVERSITY, gender=Team.TeamGender.MALE)
        response = self.client.post(reverse("members"), {
            "action": "create", "student_name": "Mismatch", "student_email": "mismatch@christuniversity.in",
            "sports": [chess.pk], "teams": [team.pk], "team_types": [team.team_type], "is_active": "on",
        }, follow=True)
        self.assertContains(response, "Each selected team must match a selected sport and team type.")
        self.assertFalse(User.objects.filter(email="mismatch@christuniversity.in").exists())

    def test_edit_trainer_exposes_saved_registration_number(self):
        trainer = User.objects.create_user("trainer", "trainer@christuniversity.in", first_name="Test Trainer")
        trainer.profile.role = UserProfile.Role.TRAINER
        trainer.profile.register_no = "REG-0007"
        trainer.profile.phone = "9876543210"
        trainer.profile.save()
        response = self.client.get(reverse("trainers"))
        self.assertContains(response, 'data-mode="edit"')
        self.assertContains(response, 'data-register-no="REG-0007"')
        self.assertContains(response, 'data-mobile="9876543210"')
        self.assertContains(response, 'name="register_no" data-field="register-no"')

    def test_student_and_trainer_create_reject_existing_email(self):
        account = User.objects.create_user("legacy-username", "registered@christuniversity.in", first_name="Original")
        for page, prefix, modal in (("members", "student", "memberModal"), ("trainers", "trainer", "trainerModal")):
            with self.subTest(page=page):
                response = self.client.post(reverse(page), {
                    "action": "create", f"{prefix}_name": "Attempted Change",
                    f"{prefix}_email": " REGISTERED@CHRISTUNIVERSITY.IN ",
                }, follow=True)
                self.assertEqual(response.context["retry_modal"]["id"], modal)
                self.assertContains(response, "This email ID already registered. Please use a different email ID.")
                self.assertNotContains(response, "saved successfully")
                account.refresh_from_db()
                self.assertEqual(account.first_name, "Original")
                self.assertEqual(account.profile.role, UserProfile.Role.MEMBER)
                self.assertEqual(User.objects.filter(email__iexact=account.email).count(), 1)

    def test_admin_can_create_without_teams_and_bulk_upload_without_assignment(self):
        url = reverse("members")
        response = self.client.get(url)
        self.assertContains(response, 'data-bs-target="#memberModal"')
        self.assertContains(response, 'data-bs-target="#bulkUploadModal"')
        self.assertContains(response, 'id="bulkUploadModal"')
        self.assertContains(response, "No active teams available.")
        self.assertRedirects(self.client.post(url, {
            "action": "create", "student_name": "Manual Student",
            "student_email": "manual@christuniversity.in", "is_active": "on",
        }), url)
        workbook = Workbook()
        workbook.active.append(["Student Name", "Student Email"])
        workbook.active.append(["Bulk Student", "bulk@christuniversity.in"])
        output = BytesIO()
        workbook.save(output)
        self.assertRedirects(self.client.post(url, {
            "action": "bulk_upload", "bulk_file": SimpleUploadedFile("students.xlsx", output.getvalue()),
        }), url)
        self.assertEqual(User.objects.filter(email__in=["manual@christuniversity.in", "bulk@christuniversity.in"]).count(), 2)
        self.assertFalse(Membership.objects.exists())

    def test_admin_can_assign_active_team_and_counts_exclude_inactive_inventory(self):
        sport = Sport.objects.create(name="Cricket")
        team = Team.objects.create(sport=sport, name="Active Team", team_type=Team.TeamType.UNIVERSITY, gender=Team.TeamGender.MALE)
        School.objects.create(name="Inactive School", is_active=False)
        url = reverse("members")
        self.assertContains(self.client.get(url), team.name)
        self.assertRedirects(self.client.post(url, {
            "action": "create", "student_name": "Team Student",
            "student_email": "team@christuniversity.in", "teams": [team.pk], "sports": [sport.pk],
            "team_types": [team.team_type], "is_active": "on",
        }), url)
        self.assertTrue(Membership.objects.filter(team=team, user__email="team@christuniversity.in").exists())
        sport.is_active = False
        sport.save(update_fields=["is_active"])
        stats = self.client.get(reverse("dashboard")).context["admin_stats"]
        self.assertEqual((stats["sports"], stats["teams"], stats["students"]), (0, 0, 1))
        self.assertEqual(self.client.get(reverse("schools")).context["active_school_count"], 0)


class SportStudentRosterTests(TestCase):
    def test_admin_roster_includes_both_registration_paths_without_duplicates(self):
        sport = Sport.objects.create(name="Cricket")
        other_sport = Sport.objects.create(name="Tennis")
        team = Team.objects.create(sport=sport, name="University", gender=Team.TeamGender.MALE, team_type=Team.TeamType.UNIVERSITY)
        assigned = User.objects.create_user("assigned")
        direct = User.objects.create_user("direct")
        unrelated = User.objects.create_user("unrelated")
        Membership.objects.create(user=assigned, team=team)
        StudentSport.objects.create(user=assigned, sport=sport)
        StudentSport.objects.create(user=direct, sport=sport)
        StudentSport.objects.create(user=unrelated, sport=other_sport)
        url = reverse("sport_students", args=[sport.pk])
        self.client.force_login(unrelated)
        self.assertRedirects(self.client.get(url), reverse("dashboard"))
        self.client.force_login(User.objects.create_superuser("sport-admin"))
        self.assertContains(self.client.get(reverse("sports")), url)
        response = self.client.get(url)
        self.assertQuerySetEqual(response.context["students"], [assigned, direct])
        self.assertContains(response, "Not assigned")


class TeamLeaderEligibilityTests(TestCase):
    def test_direct_registration_and_team_membership_supply_eligible_options(self):
        from .forms import TeamForm

        sport = Sport.objects.create(name="Cricket")
        assigned_team = Team.objects.create(sport=sport, name="Existing", gender=Team.TeamGender.MALE, team_type=Team.TeamType.UNIVERSITY)
        assigned = User.objects.create_user("assigned")
        Membership.objects.create(user=assigned, team=assigned_team)
        registered = User.objects.create_user("registered")
        registered.profile.gender = "Male"
        registered.profile.save(update_fields=["gender"])
        StudentSport.objects.create(user=registered, sport=sport)
        self.client.force_login(User.objects.create_superuser("team-admin"))
        page = self.client.get(reverse("teams"))
        for student in (assigned, registered):
            self.assertContains(page, f'value="{student.pk}" data-sport-genders="{sport.pk}:MALE"', count=2)

        data = {"sport": sport.pk, "gender": Team.TeamGender.MALE, "team_type": Team.TeamType.UNIVERSITY, "name": "New", "captain": registered.pk}
        form = TeamForm(data)
        self.assertTrue(form.is_valid(), form.errors)
        self.assertIn("captain", TeamForm({**data, "gender": Team.TeamGender.FEMALE}).errors)
        form.save()
        self.assertIn("captain", TeamForm({**data, "name": "Another"}).errors)


class CatalogNameTests(TestCase):
    def test_invalid_bulk_row_reopens_upload_modal(self):
        self.client.force_login(User.objects.create_superuser("upload-admin"))
        response = self.client.post(reverse("sports"), {
            "action": "bulk_upload",
            "bulk_file": self.upload([["Sport Name", "Status"], ["Cricket", "Invalid status"]]),
        }, follow=True)
        state = response.context["retry_modal"]
        self.assertEqual(state["id"], "bulkUploadModal")
        self.assertIn("Row 2:", state["errors"]["__all__"][0])
        self.assertFalse(Sport.objects.exists())

    def test_duplicate_sport_reopens_modal_with_submitted_values(self):
        self.client.force_login(User.objects.create_superuser("catalog-admin"))
        Sport.objects.create(name="Cricket")
        response = self.client.post(reverse("sports"), {
            "action": "create", "name": " cricket ", "description": "Keep this text", "is_active": "on",
        })
        self.assertContains(response, 'id="invalid-modal-data"')
        self.assertEqual(response.context["invalid_modal"]["id"], "sportModal")
        self.assertEqual(response.context["invalid_modal"]["values"]["description"], ["Keep this text"])
        self.assertContains(response, "A sport with this name already exists.")
        self.assertEqual(Sport.objects.count(), 1)

    def upload(self, rows):
        workbook = Workbook()
        for row in rows:
            workbook.active.append(row)
        output = BytesIO()
        workbook.save(output)
        return SimpleUploadedFile("catalog.xlsx", output.getvalue())

    def test_sport_import_reuses_case_variants_and_keeps_first_display_name(self):
        sport = Sport.objects.create(name="Cricket")
        count, errors = import_sports_from_file(self.upload([
            ["Sport Name"], [" cricket "], ["CRICKET"], ["Football"], ["fooTBall"], ["FOOTball"],
        ]))
        self.assertEqual((count, errors), (5, []))
        self.assertEqual(set(Sport.objects.values_list("pk", "name")), {(sport.pk, "Cricket"), (Sport.objects.get(name="Football").pk, "Football")})

    def test_team_import_and_manual_forms_reject_duplicate_names_in_scope(self):
        from .forms import SportForm, TeamForm

        sport = Sport.objects.create(name="Cricket")
        count, errors = import_teams_from_file(self.upload([
            ["Sport", "Team Name", "Team Type", "Gender"],
            ["Cricket", "cHrisT Cricket Team", "University", "Male"],
            [" CRICKET ", " christ cricket TEAM ", "University", "Male"],
            ["cricket", "christ cricket TEAM", "University", "Female"],
        ]))
        self.assertEqual((count, errors), (3, []))
        self.assertEqual(Team.objects.count(), 2)
        self.assertEqual(Team.objects.get(gender=Team.TeamGender.MALE).name, "cHrisT Cricket Team")
        self.assertIn("name", SportForm({"name": " CRICKET "}).errors)
        self.assertIn("name", TeamForm({
            "sport": sport.pk, "name": "CHRIST CRICKET TEAM", "team_type": Team.TeamType.UNIVERSITY,
            "gender": Team.TeamGender.MALE,
        }).errors)


class UserManagementTests(TestCase):
    def setUp(self):
        self.admin = User.objects.create_superuser("root", "root@christuniversity.in")
        self.student = User.objects.create_user("student", "student@christuniversity.in")
        self.url = reverse("user_management")

    def test_superuser_with_default_member_profile_is_not_a_student(self):
        sport = Sport.objects.create(name="Cricket")
        team = Team.objects.create(sport=sport, name="First Team", team_type=Team.TeamType.UNIVERSITY, gender=Team.TeamGender.MALE)
        Membership.objects.create(user=self.admin, team=team)
        self.client.force_login(self.admin)
        self.assertEqual(self.client.get(reverse("dashboard")).context["admin_stats"]["students"], 1)
        response = self.client.get(reverse("members"))
        self.assertEqual([row["user"] for row in response.context["student_rows"]], [self.student])
        self.assertContains(self.client.get(reverse("settings")), self.url)
        self.assertContains(self.client.get(self.url), "Super Admin")

    def test_regular_user_cannot_open_or_update_user_management(self):
        self.client.force_login(self.student)
        self.assertNotContains(self.client.get(reverse("settings")), self.url)
        self.assertRedirects(self.client.get(self.url), reverse("dashboard"))
        self.assertRedirects(self.client.post(self.url, {
            "user_id": self.student.pk, "action": "role", "role": UserProfile.Role.TRAINER,
        }), reverse("dashboard"))
        self.student.profile.refresh_from_db()
        self.assertEqual(self.student.profile.role, UserProfile.Role.MEMBER)

    def test_user_management_is_read_only_for_admin(self):
        self.client.force_login(self.admin)
        self.assertEqual(self.client.post(self.url, {"user_id": self.student.pk, "action": "delete"}).status_code, 405)
        self.student.refresh_from_db()
        self.assertTrue(self.student.is_active)


class LoginApprovalWorkflowTests(TestCase):
    def setUp(self):
        self.factory = RequestFactory()
        self.adapter = ChristGoogleAccountAdapter()
        self.admin = User.objects.create_user(
            username="workflow-admin@christuniversity.in",
            email="workflow-admin@christuniversity.in",
            password="pass",
            is_superuser=True,
            is_staff=True,
        )
        self.admin.profile.role = UserProfile.Role.SUPER_ADMIN
        self.admin.profile.save(update_fields=["role", "updated_at"])

    def adapter_request(self):
        request = self.factory.get("/accounts/google/login/callback/")
        SessionMiddleware(lambda current_request: None).process_request(request)
        request.session.save()
        request._messages = FallbackStorage(request)
        return request

    def social_login(self, email, full_name="Returning Student"):
        first_name, _, last_name = full_name.partition(" ")
        sociallogin = SimpleNamespace(
            user=SimpleNamespace(email=email, first_name=first_name, last_name=last_name),
            account=SimpleNamespace(extra_data={"email": email, "name": full_name}),
            email_addresses=[],
            is_existing=False,
            connect=Mock(),
        )
        return sociallogin

    def signup_payload(self, school, sports, **overrides):
        payload = {
            "student_name": "Signup Student",
            "email": "signup.student@msds.christuniversity.in",
            "mobile_number": "9876543210",
            "register_no": "REG-SIGNUP-1",
            "school": school.pk,
            "department": "Data Science",
            "gender": "Female",
            "sports": [sport.pk for sport in sports],
        }
        payload.update(overrides)
        return payload

    def test_login_page_defaults_to_google_and_includes_signup_tab(self):
        response = self.client.get(reverse("login"))

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Google Login")
        self.assertContains(response, "Signup Request")
        self.assertContains(response, "First-time student?")
        self.assertEqual(response.context["active_login_tab"], "google")

    def test_signup_request_stores_details_and_does_not_create_user(self):
        school = School.objects.create(name="School of Sciences")
        cricket = Sport.objects.create(name="Cricket")
        football = Sport.objects.create(name="Football")

        response = self.client.post(reverse("student_signup_request"), self.signup_payload(school, [cricket, football]))

        self.assertRedirects(response, reverse("login"))
        access_request = LoginAccessRequest.objects.get(email="signup.student@msds.christuniversity.in")
        self.assertEqual(access_request.status, LoginAccessRequest.Status.PENDING)
        self.assertEqual(access_request.full_name, "Signup Student")
        self.assertEqual(access_request.phone, "9876543210")
        self.assertEqual(access_request.register_no, "REG-SIGNUP-1")
        self.assertEqual(access_request.school, school)
        self.assertEqual(access_request.department, "Data Science")
        self.assertEqual(access_request.gender, "Female")
        self.assertSetEqual(set(access_request.sports.all()), {cricket, football})
        self.assertFalse(User.objects.filter(email=access_request.email).exists())

        with self.assertRaises(ImmediateHttpResponse):
            self.adapter.is_open_for_signup(self.adapter_request(), self.social_login(access_request.email, access_request.full_name))

    @override_settings(EMAIL_NOTIFICATIONS_ENABLED=True)
    def test_signup_notifies_admin_once_with_request_link(self):
        school = School.objects.create(name="Science")
        sport = Sport.objects.create(name="Cricket")
        User.objects.create_user("ordinary", "ordinary@christuniversity.in")
        payload = self.signup_payload(school, [sport])
        self.client.post(reverse("student_signup_request"), payload)
        self.client.post(reverse("student_signup_request"), payload)
        access_request = LoginAccessRequest.objects.get(email=payload["email"])
        target = f"{reverse('members')}?login_request={access_request.pk}#loginRequestsTable"
        notice = Notification.objects.get()
        self.assertEqual(notice.user, self.admin)
        self.assertEqual(notice.target_url, target)
        self.assertIn(payload["student_name"], notice.message)
        job = EmailNotificationJob.objects.get()
        self.assertEqual(job.recipient_user_ids, [self.admin.pk])
        self.assertEqual(job.notification_type, "student_signup_request")
        self.assertTrue(job.context["action_url"].endswith(target))
        self.assertIn(["Sports", "Cricket"], job.context["details"])
        self.client.force_login(self.admin)
        self.assertContains(self.client.get(target.split("#")[0]), f'data-login-request-id="{access_request.pk}"')

    def test_new_google_user_is_redirected_to_prefilled_signup_without_request_creation(self):
        email = "new.google@law.christuniversity.in"
        adapter_request = self.adapter_request()

        with self.assertRaises(ImmediateHttpResponse) as raised:
            self.adapter.is_open_for_signup(adapter_request, self.social_login(email, "New Google"))

        self.assertEqual(raised.exception.response.url, f'{reverse("login")}?tab=signup')
        self.assertEqual(adapter_request.session["google_signup_email"], email)
        self.assertEqual(adapter_request.session["google_signup_name"], "New Google")
        self.assertFalse(LoginAccessRequest.objects.filter(email=email).exists())
        self.assertFalse(User.objects.filter(email=email).exists())

    def test_duplicate_and_invalid_signup_requests_are_rejected(self):
        school = School.objects.create(name="School of Law")
        sport = Sport.objects.create(name="Basketball")
        payload = self.signup_payload(school, [sport])
        self.client.post(reverse("student_signup_request"), payload)

        duplicate_response = self.client.post(reverse("student_signup_request"), payload)
        invalid_response = self.client.post(reverse("student_signup_request"), self.signup_payload(
            school,
            [sport],
            email="student@gmail.com",
            register_no="REG-OTHER",
            mobile_number="123",
        ))

        self.assertEqual(duplicate_response.status_code, 200)
        self.assertContains(duplicate_response, "Your signup request has already been submitted and is awaiting Admin approval.")
        self.assertEqual(invalid_response.status_code, 200)
        self.assertContains(invalid_response, "Please sign in with your Christ University Google account.")
        self.assertContains(invalid_response, "Mobile number must be exactly 10 digits.")
        self.assertEqual(LoginAccessRequest.objects.count(), 1)

    def test_legacy_incomplete_request_can_be_completed_without_duplicate(self):
        school = School.objects.create(name="School of Social Sciences")
        sport = Sport.objects.create(name="Tennis")
        email = "legacy.pending@christuniversity.in"
        existing_request = LoginAccessRequest.objects.create(email=email, full_name="Legacy Pending")

        response = self.client.post(reverse("student_signup_request"), self.signup_payload(
            school,
            [sport],
            email=email,
            register_no="REG-LEGACY-1",
        ))

        self.assertRedirects(response, reverse("login"))
        self.assertEqual(LoginAccessRequest.objects.filter(email=email).count(), 1)
        existing_request.refresh_from_db()
        self.assertTrue(existing_request.has_complete_student_details)
        self.assertEqual(existing_request.register_no, "REG-LEGACY-1")

    def test_approved_student_cannot_submit_another_signup_request(self):
        school = School.objects.create(name="School of Business")
        sport = Sport.objects.create(name="Badminton")
        email = "approved.student@christuniversity.in"
        User.objects.create_user(username=email, email=email)

        response = self.client.post(reverse("student_signup_request"), self.signup_payload(
            school,
            [sport],
            email=email,
            register_no="REG-APPROVED-1",
        ))

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "An account already exists for this email. Please continue with Google login.")
        self.assertFalse(LoginAccessRequest.objects.filter(email=email).exists())

    def test_registration_number_duplicate_is_rejected_for_signup(self):
        school = School.objects.create(name="School of Commerce")
        sport = Sport.objects.create(name="Volleyball")
        existing = User.objects.create_user(username="existing@christuniversity.in", email="existing@christuniversity.in")
        existing.profile.register_no = "REG-USED"
        existing.profile.save(update_fields=["register_no", "updated_at"])

        response = self.client.post(reverse("student_signup_request"), self.signup_payload(school, [sport], register_no="reg-used"))

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "This registration number already exists")
        self.assertFalse(LoginAccessRequest.objects.exists())

    def test_signup_request_shows_field_errors_and_never_reports_success_when_invalid(self):
        school = School.objects.create(name="School of Validation")
        sport = Sport.objects.create(name="Validation Sport")

        missing_response = self.client.post(reverse("student_signup_request"), {})
        invalid_response = self.client.post(reverse("student_signup_request"), self.signup_payload(
            school,
            [sport],
            email="not-an-email",
            mobile_number="12ab",
        ))

        self.assertEqual(missing_response.status_code, 200)
        self.assertContains(missing_response, "Please correct the highlighted fields below.")
        self.assertContains(missing_response, "Student name is required.")
        self.assertContains(missing_response, "Email is required.")
        self.assertContains(missing_response, "Mobile number is required.")
        self.assertContains(missing_response, "Registration number is required.")
        self.assertContains(missing_response, "Select a school.")
        self.assertContains(missing_response, "Department is required.")
        self.assertContains(missing_response, "Select a gender.")
        self.assertContains(missing_response, "Select at least one sport.")
        self.assertContains(missing_response, "is-invalid")
        self.assertNotContains(missing_response, "has been submitted and is pending Admin approval")
        self.assertEqual(invalid_response.status_code, 200)
        self.assertContains(invalid_response, "Enter a valid email address.")
        self.assertContains(invalid_response, "Mobile number must be exactly 10 digits.")
        self.assertFalse(LoginAccessRequest.objects.exists())

    def test_admin_can_review_and_approve_full_signup_request(self):
        school = School.objects.create(name="School of Engineering")
        cricket = Sport.objects.create(name="Cricket")
        hockey = Sport.objects.create(name="Hockey")
        payload = self.signup_payload(school, [cricket, hockey])
        self.client.post(reverse("student_signup_request"), payload)
        access_request = LoginAccessRequest.objects.get(email=payload["email"])
        self.client.force_login(self.admin)

        details_response = self.client.get(reverse("members"))
        self.assertContains(details_response, "View Details")
        self.assertContains(details_response, "REG-SIGNUP-1")
        self.assertContains(details_response, "School of Engineering")
        self.assertContains(details_response, "Cricket, Hockey")

        approval_response = self.client.post(reverse("members"), {"action": "approve_request", "request_id": access_request.pk})

        self.assertRedirects(approval_response, reverse("members"))
        access_request.refresh_from_db()
        student = User.objects.get(email=payload["email"])
        self.assertEqual(access_request.status, LoginAccessRequest.Status.APPROVED)
        self.assertEqual(student.get_full_name(), "Signup Student")
        self.assertEqual(student.profile.role, UserProfile.Role.MEMBER)
        self.assertEqual(student.profile.phone, "9876543210")
        self.assertEqual(student.profile.register_no, "REG-SIGNUP-1")
        self.assertEqual(student.profile.school, school)
        self.assertEqual(student.profile.department, "Data Science")
        self.assertEqual(student.profile.gender, "Female")
        self.assertSetEqual(set(StudentSport.objects.filter(user=student, is_active=True).values_list("sport_id", flat=True)), {cricket.pk, hockey.pk})
        self.assertFalse(Membership.objects.filter(user=student).exists())

        sociallogin = self.social_login(student.email, student.get_full_name())
        self.adapter.pre_social_login(self.adapter_request(), sociallogin)
        sociallogin.connect.assert_called_once()
        self.assertEqual(sociallogin.user, student)

    def test_soft_deleted_user_remains_blocked_by_google_login(self):
        email = "inactive.workflow@christuniversity.in"
        student = User.objects.create_user(username=email, email=email)
        student.is_active = False
        student.save(update_fields=["is_active"])
        student.profile.account_status = UserProfile.AccountStatus.DEACTIVATED
        student.profile.save(update_fields=["account_status", "updated_at"])
        LoginAccessRequest.objects.create(email=email, status=LoginAccessRequest.Status.APPROVED)

        with self.assertRaises(ImmediateHttpResponse):
            self.adapter.pre_social_login(self.adapter_request(), self.social_login(email))

        self.assertFalse(User.objects.get(pk=student.pk).is_active)
        self.assertEqual(LoginAccessRequest.objects.get(email=email).status, LoginAccessRequest.Status.APPROVED)

    def test_permanently_deleted_user_requires_new_approval_before_login(self):
        email = "deleted.workflow@law.christuniversity.in"
        student = User.objects.create_user(username=email, email=email, first_name="Deleted", last_name="Student")
        student.profile.role = UserProfile.Role.MEMBER
        student.profile.account_status = UserProfile.AccountStatus.DELETED
        student.profile.save(update_fields=["role", "account_status", "updated_at"])
        access_request = LoginAccessRequest.objects.create(
            email=email,
            full_name="Deleted Student",
            status=LoginAccessRequest.Status.APPROVED,
            reviewed_by=self.admin,
            reviewed_at=timezone.now(),
        )
        self.client.force_login(self.admin)

        self.client.post(reverse("permanent_delete_user", args=[student.pk]))

        self.assertFalse(User.objects.filter(email=email).exists())
        with self.assertRaises(ImmediateHttpResponse):
            self.adapter.is_open_for_signup(self.adapter_request(), self.social_login(email, "Deleted Student"))

        access_request.refresh_from_db()
        self.assertEqual(access_request.status, LoginAccessRequest.Status.PENDING)
        self.assertIsNone(access_request.reviewed_by)
        self.assertIsNone(access_request.reviewed_at)
        self.assertEqual(LoginAccessRequest.objects.filter(email=email).count(), 1)
        self.assertFalse(User.objects.filter(email=email).exists())

        school = School.objects.create(name="School of Reapplication")
        sport = Sport.objects.create(name="Table Tennis")
        self.client.logout()
        signup_response = self.client.post(reverse("student_signup_request"), self.signup_payload(
            school,
            [sport],
            student_name="Deleted Student",
            email=email,
            register_no="REG-REAPPLY-1",
        ))
        self.assertRedirects(signup_response, reverse("login"))
        access_request.refresh_from_db()
        self.assertTrue(access_request.has_complete_student_details)

        self.client.force_login(self.admin)
        response = self.client.post(reverse("members"), {
            "action": "approve_request",
            "request_id": access_request.pk,
        })
        self.assertRedirects(response, reverse("members"))
        access_request.refresh_from_db()
        recreated_user = User.objects.get(email=email)
        self.assertEqual(access_request.status, LoginAccessRequest.Status.APPROVED)
        self.assertEqual(recreated_user.profile.role, UserProfile.Role.MEMBER)
        self.assertEqual(User.objects.filter(email=email).count(), 1)

        sociallogin = self.social_login(email, "Deleted Student")
        self.adapter.pre_social_login(self.adapter_request(), sociallogin)
        sociallogin.connect.assert_called_once()
        self.assertEqual(sociallogin.user, recreated_user)


class StudentListExportTests(TestCase):
    def setUp(self):
        self.admin = User.objects.create_user(
            username="export-admin@christuniversity.in",
            email="export-admin@christuniversity.in",
            password="pass",
            is_staff=True,
            is_superuser=True,
        )
        self.admin.profile.role = UserProfile.Role.SUPER_ADMIN
        self.admin.profile.save(update_fields=["role", "updated_at"])
        self.school = School.objects.create(name="School of Export")
        self.first = self.make_student("First Student", "first.export@christuniversity.in", "EXP-001")
        self.second = self.make_student("Second Student", "second.export@christuniversity.in", "EXP-002")

    def make_student(self, name, email, register_no):
        first_name, _, last_name = name.partition(" ")
        user = User.objects.create_user(username=email, email=email, first_name=first_name, last_name=last_name)
        user.profile.role = UserProfile.Role.MEMBER
        user.profile.school = self.school
        user.profile.department = "Sports Science"
        user.profile.phone = "9876543210"
        user.profile.register_no = register_no
        user.profile.save()
        return user

    def test_student_list_has_download_dropdown_and_export_row_ids(self):
        self.client.force_login(self.admin)

        response = self.client.get(reverse("members"))

        self.assertContains(response, "Download")
        self.assertContains(response, "Excel (.xlsx)")
        self.assertContains(response, "PDF (.pdf)")
        self.assertContains(response, f'data-student-id="{self.first.pk}"')
        self.assertContains(response, 'id="studentExportForm"')

    def test_excel_exports_only_requested_filtered_students_without_actions(self):
        self.client.force_login(self.admin)

        response = self.client.post(reverse("export_students"), {
            "format": "excel",
            "student_ids": f"{self.second.pk}",
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response["Content-Type"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        workbook = load_workbook(BytesIO(response.content), data_only=True)
        sheet = workbook["Students"]
        self.assertEqual([cell.value for cell in sheet[1]], ["Student", "Email", "Mobile", "Reg No", "School", "Department", "Team", "Status"])
        self.assertEqual(sheet.max_row, 2)
        self.assertEqual(sheet.cell(2, 1).value, "Second Student")
        self.assertEqual(sheet.cell(2, 2).value, self.second.email)
        self.assertNotIn("Actions", [cell.value for cell in sheet[1]])
        self.assertNotIn(self.first.email, [sheet.cell(row, 2).value for row in range(2, sheet.max_row + 1)])

    def test_pdf_export_returns_only_table_document(self):
        self.client.force_login(self.admin)

        response = self.client.post(reverse("export_students"), {
            "format": "pdf",
            "student_ids": f"{self.first.pk},{self.second.pk}",
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response["Content-Type"], "application/pdf")
        self.assertTrue(response.content.startswith(b"%PDF"))
        self.assertIn('filename="student-list.pdf"', response["Content-Disposition"])

    def test_non_admin_cannot_export_student_list(self):
        self.client.force_login(self.first)

        response = self.client.post(reverse("export_students"), {"format": "excel", "student_ids": str(self.first.pk)})

        self.assertEqual(response.status_code, 302)
        self.assertFalse(response["Location"].endswith(reverse("export_students")))


@override_settings(
    EMAIL_NOTIFICATIONS_ENABLED=True,
    EMAIL_BACKEND="django.core.mail.backends.locmem.EmailBackend",
    DEFAULT_FROM_EMAIL="sports.lavasa@christuniversity.in",
)
class EmailNotificationTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(
            username="mail-recipient@christuniversity.in",
            email="mail-recipient@christuniversity.in",
            first_name="Mail",
            last_name="Recipient",
        )

    def test_sends_one_html_email_for_duplicate_recipient(self):
        send_notification_emails(
            [self.user, self.user],
            "meeting_scheduled",
            {"title": "New meeting scheduled", "message": "A meeting was scheduled.", "details": [("Venue", "Seminar Hall")]},
        )

        self.assertEqual(len(mail.outbox), 1)
        self.assertEqual(mail.outbox[0].to, [self.user.email])
        self.assertIn("Meeting Scheduled", mail.outbox[0].subject)
        self.assertTrue(mail.outbox[0].alternatives)
        html = mail.outbox[0].alternatives[0].content
        self.assertIn("Dear Mail Recipient", html)
        self.assertIn("Seminar Hall", html)
        self.assertNotIn("{{", html)
        self.assertNotIn("}}", html)

    @patch("core.email_notifications.get_connection")
    def test_queue_does_not_open_smtp_connection(self, mocked_get_connection):
        queue_notification_emails(
            [self.user, self.user],
            "practice_scheduled",
            {"title": "Practice", "message": "Practice scheduled."},
        )

        mocked_get_connection.assert_not_called()
        job = EmailNotificationJob.objects.get()
        self.assertEqual(job.recipient_user_ids, [self.user.pk])

    def test_worker_delivers_queued_email(self):
        job = queue_notification_emails(
            [self.user],
            "practice_scheduled",
            {"title": "Practice", "message": "Practice scheduled."},
        )

        call_command("run_email_worker", once=True, verbosity=0)

        job.refresh_from_db()
        self.assertEqual(job.status, EmailNotificationJob.Status.SENT)
        self.assertEqual(len(mail.outbox), 1)

    @patch("core.email_notifications.EmailMultiAlternatives.send", side_effect=RuntimeError("SMTP unavailable"))
    def test_delivery_failure_does_not_escape(self, mocked_send):
        send_notification_emails(
            [self.user],
            "feedback_received",
            {"title": "New feedback", "message": "Feedback received."},
        )
        mocked_send.assert_called_once()

    @patch("core.email_notifications.get_connection")
    def test_batch_authentication_failure_is_attempted_only_once(self, mocked_get_connection):
        second_user = User.objects.create_user(
            username="second-recipient@christuniversity.in",
            email="second-recipient@christuniversity.in",
        )
        connection = mocked_get_connection.return_value
        connection.open.side_effect = RuntimeError("Authentication rejected")

        send_notification_emails(
            [self.user, second_user],
            "practice_scheduled",
            {"title": "Practice", "message": "Practice scheduled."},
        )

        connection.open.assert_called_once_with()


class TrainerStudentPermissionTests(TestCase):
    def setUp(self):
        self.trainer = self.make_user("trainer@christuniversity.in", UserProfile.Role.TRAINER)
        self.other_trainer = self.make_user("other-trainer@christuniversity.in", UserProfile.Role.TRAINER)
        self.assigned_student = self.make_user("assigned@christuniversity.in", UserProfile.Role.MEMBER)
        self.other_student = self.make_user("other@christuniversity.in", UserProfile.Role.MEMBER)
        self.sport = Sport.objects.create(name="Cricket")
        self.other_sport = Sport.objects.create(name="Football")
        self.assigned_team = Team.objects.create(
            sport=self.sport,
            name="University Team",
            team_type=Team.TeamType.UNIVERSITY,
            gender=Team.TeamGender.MALE,
            coordinator=self.trainer,
        )
        self.other_team = Team.objects.create(
            sport=self.other_sport,
            name="Reserve Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.other_trainer,
        )
        self.venue = Venue.objects.create(name="Ground A", location="Sports block")
        self.assigned_membership = Membership.objects.create(user=self.assigned_student, team=self.assigned_team)
        self.other_membership = Membership.objects.create(user=self.other_student, team=self.other_team)

    def make_user(self, email, role):
        user = User.objects.create_user(username=email, email=email, password="pass")
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = role
        profile.save(update_fields=["role", "updated_at"])
        return user

    def test_trainer_practice_download_is_scoped_and_upload_rechecks_assignments(self):
        self.client.force_login(self.trainer)
        url = reverse("bulk_upload_sample", args=["sessions"])
        self.assertContains(self.client.get(reverse("sessions")), url)
        response = self.client.get(url)
        self.assertIn("sessions_bulk_upload_sample.xlsx", response["Content-Disposition"])
        workbook = load_workbook(BytesIO(response.content))
        sheet = workbook["Practice Sessions"]
        self.assertEqual([cell.value for cell in sheet[1]], [cell.value for cell in build_sessions_bulk_upload_workbook().active[1]])
        lookup_values = {cell.value for row in workbook["_Lookups"].iter_rows() for cell in row}
        self.assertIn(self.sport.name, lookup_values)
        self.assertIn(self.assigned_team.name, lookup_values)
        self.assertNotIn(self.other_sport.name, lookup_values)
        self.assertNotIn(self.other_team.name, lookup_values)

        row = [cell.value for cell in sheet[2]]
        row[:4] = [self.other_sport.name, self.other_team.get_team_type_display(), self.other_team.name, self.other_team.get_gender_display()]
        sheet.append(row)
        output = BytesIO()
        workbook.save(output)
        result = self.client.post(reverse("sessions"), {
            "action": "bulk_upload",
            "bulk_file": SimpleUploadedFile("practice.xlsx", output.getvalue()),
        }, follow=True)
        self.assertContains(result, "You cannot schedule for this team.")
        self.assertTrue(Session.objects.filter(team=self.assigned_team).exists())
        self.assertFalse(Session.objects.filter(team=self.other_team).exists())

    def test_trainer_sees_only_students_from_assigned_teams(self):
        self.client.force_login(self.trainer)

        response = self.client.get(reverse("members"))

        self.assertContains(response, self.assigned_student.email)
        self.assertNotContains(response, self.other_student.email)

    def test_admin_can_bulk_approve_only_selected_pending_login_requests(self):
        admin = self.make_user("approval-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        first = LoginAccessRequest.objects.create(email="first.request@christuniversity.in", full_name="First Request")
        second = LoginAccessRequest.objects.create(email="second.request@law.christuniversity.in", full_name="Second Request")
        rejected = LoginAccessRequest.objects.create(
            email="rejected.request@christuniversity.in",
            full_name="Rejected Request",
            status=LoginAccessRequest.Status.REJECTED,
        )
        self.client.force_login(admin)

        response = self.client.post(reverse("members"), {
            "action": "bulk_approve_requests",
            "selected_request_ids": [str(first.pk), str(first.pk), str(second.pk), str(rejected.pk)],
        }, follow=True)

        first.refresh_from_db()
        second.refresh_from_db()
        rejected.refresh_from_db()
        self.assertEqual(first.status, LoginAccessRequest.Status.APPROVED)
        self.assertEqual(second.status, LoginAccessRequest.Status.APPROVED)
        self.assertEqual(rejected.status, LoginAccessRequest.Status.REJECTED)
        self.assertEqual(first.reviewed_by, admin)
        self.assertTrue(User.objects.filter(email=first.email, profile__role=UserProfile.Role.MEMBER).exists())
        self.assertTrue(User.objects.filter(email=second.email, profile__role=UserProfile.Role.MEMBER).exists())
        self.assertEqual(User.objects.filter(email=first.email).count(), 1)
        self.assertContains(response, "2 login request(s) approved successfully.")
        self.assertContains(response, "1 request(s) could not be approved.")
        self.assertEqual(list(response.context["login_requests"].values_list("pk", flat=True)), [rejected.pk])

    def test_bulk_login_approval_reports_invalid_email_without_blocking_valid_request(self):
        admin = self.make_user("partial-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        valid = LoginAccessRequest.objects.create(email="valid.request@christuniversity.in", full_name="Valid Request")
        invalid = LoginAccessRequest.objects.create(email="invalid.request@gmail.com", full_name="Invalid Request")
        self.client.force_login(admin)

        response = self.client.post(reverse("members"), {
            "action": "bulk_approve_requests",
            "selected_request_ids": [valid.pk, invalid.pk],
        }, follow=True)

        valid.refresh_from_db()
        invalid.refresh_from_db()
        self.assertEqual(valid.status, LoginAccessRequest.Status.APPROVED)
        self.assertEqual(invalid.status, LoginAccessRequest.Status.PENDING)
        self.assertFalse(User.objects.filter(email=invalid.email).exists())
        self.assertContains(response, "1 login request(s) approved successfully.")
        self.assertContains(response, "1 request(s) could not be approved.")

    def test_trainer_cannot_bulk_approve_login_requests(self):
        access_request = LoginAccessRequest.objects.create(email="blocked.request@christuniversity.in")
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("members"), {
            "action": "bulk_approve_requests",
            "selected_request_ids": [access_request.pk],
        }, follow=True)

        access_request.refresh_from_db()
        self.assertEqual(access_request.status, LoginAccessRequest.Status.PENDING)
        self.assertContains(response, "You cannot manage login requests.")

    def test_login_requests_page_has_bulk_selection_controls_for_pending_requests(self):
        admin = self.make_user("controls-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        pending = LoginAccessRequest.objects.create(email="controls.request@christuniversity.in")
        LoginAccessRequest.objects.create(email="controls.rejected@christuniversity.in", status=LoginAccessRequest.Status.REJECTED)
        self.client.force_login(admin)

        response = self.client.get(reverse("members"))

        self.assertContains(response, 'id="selectAllLoginRequests"')
        self.assertContains(response, 'id="approveSelectedRequestsButton"')
        self.assertContains(response, f'value="{pending.pk}" form="bulkApprovalForm"')
        self.assertContains(response, "1 Pending")

    def test_trainer_can_add_student_only_to_assigned_team(self):
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("members"), {
            "action": "create",
            "student_name": "New Player",
            "student_email": "new.player@christuniversity.in",
            "gender": "Female",
            "sport": self.assigned_team.sport_id,
            "team_type": self.assigned_team.team_type,
            "team": self.assigned_team.pk,
            "is_active": "on",
        })

        self.assertRedirects(response, reverse("members"))
        self.assertTrue(Membership.objects.filter(user__email="new.player@christuniversity.in", team=self.assigned_team).exists())
        self.assertEqual(User.objects.get(email="new.player@christuniversity.in").profile.gender, "Female")

    def test_trainer_cannot_add_student_to_other_team(self):
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("members"), {
            "action": "create",
            "student_name": "Blocked Player",
            "student_email": "blocked.player@christuniversity.in",
            "team": self.other_team.pk,
            "is_active": "on",
        })

        self.assertRedirects(response, reverse("members"))
        self.assertFalse(Membership.objects.filter(user__email="blocked.player@christuniversity.in", team=self.other_team).exists())

    def test_trainer_can_deactivate_and_delete_assigned_membership(self):
        self.client.force_login(self.trainer)

        self.client.post(reverse("members"), {
            "action": "deactivate",
            "membership_id": self.assigned_membership.pk,
        })
        self.assigned_membership.refresh_from_db()
        self.assertFalse(self.assigned_membership.is_active)

        self.client.post(reverse("members"), {
            "action": "delete",
            "membership_id": self.assigned_membership.pk,
        })
        self.assertFalse(Membership.objects.filter(pk=self.assigned_membership.pk).exists())

    def test_trainer_cannot_modify_other_team_membership(self):
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("members"), {
            "action": "deactivate",
            "membership_id": self.other_membership.pk,
        })

        self.assertRedirects(response, reverse("members"))
        self.other_membership.refresh_from_db()
        self.assertTrue(self.other_membership.is_active)

    def test_trainer_student_detail_is_restricted_to_assigned_team_records(self):
        session = Session.objects.create(
            team=self.assigned_team,
            title="Practice session",
            start_at=timezone.now(),
            end_at=timezone.now(),
            venue="Ground A",
            scheduled_by=self.trainer,
        )
        other_session = Session.objects.create(
            team=self.other_team,
            title="Other practice",
            start_at=timezone.now(),
            end_at=timezone.now(),
            venue="Ground B",
            scheduled_by=self.other_trainer,
        )
        AttendanceRecord.objects.create(session=session, member=self.assigned_student, status=AttendanceRecord.Status.PRESENT, marked_by=self.trainer)
        AttendanceRecord.objects.create(session=other_session, member=self.assigned_student, status=AttendanceRecord.Status.ABSENT, marked_by=self.other_trainer)
        Membership.objects.create(user=self.assigned_student, team=self.other_team)
        self.client.force_login(self.trainer)

        response = self.client.get(reverse("member_detail", args=[self.assigned_student.pk]))

        self.assertContains(response, "Practice session")
        self.assertContains(response, "100.0%")
        self.assertNotContains(response, "Other practice")

    def test_attendance_detail_provides_all_records_to_printable_table(self):
        session = Session.objects.create(
            team=self.assigned_team, title="Print Practice", start_at=timezone.now(),
            end_at=timezone.now(), venue="Ground A", scheduled_by=self.trainer,
        )
        for index in range(13):
            member = User.objects.create_user(f"print-student-{index}")
            AttendanceRecord.objects.create(
                session=session, member=member, marked_by=self.trainer,
                status=AttendanceRecord.Status.PRESENT if index < 12 else AttendanceRecord.Status.ABSENT,
            )
        self.client.force_login(self.trainer)
        response = self.client.get(reverse("attendance_detail", args=[session.pk]))
        self.assertContains(response, "data-print-filtered-rows")
        self.assertEqual(len(response.context["records"]), 13)
        self.assertContains(response, "print-student-12")

        excel_url = reverse("attendance_detail_export", args=[session.pk, "excel"])
        full_export = self.client.get(excel_url)
        rows = list(load_workbook(BytesIO(full_export.content)).active.values)
        self.assertIn(("Member", "Status", "Marked By", "Remarks", "Reason"), rows)
        self.assertEqual(sum(str(row[0]).startswith("print-student-") for row in rows), 13)
        present_ids = session.attendance_records.filter(status=AttendanceRecord.Status.PRESENT).values_list("pk", flat=True)
        selected = {"record_ids": ",".join(map(str, present_ids))}
        filtered_export = self.client.post(excel_url, selected)
        filtered_rows = list(load_workbook(BytesIO(filtered_export.content)).active.values)
        self.assertEqual(sum(str(row[0]).startswith("print-student-") for row in filtered_rows), 12)
        self.assertNotIn("print-student-12", [row[0] for row in filtered_rows])
        pdf = self.client.post(reverse("attendance_detail_export", args=[session.pk, "pdf"]), selected)
        self.assertEqual(pdf["Content-Type"], "application/pdf")
        self.assertTrue(pdf.content.startswith(b"%PDF-"))

    def test_attendance_reason_only_edit_persists_and_prefills(self):
        admin = User.objects.create_superuser("attendance-admin")
        session = Session.objects.create(
            team=self.assigned_team, title="Reason Practice", start_at=timezone.now(),
            end_at=timezone.now(), venue="Ground A", scheduled_by=self.trainer,
        )
        record = AttendanceRecord.objects.create(
            session=session, member=self.assigned_student, marked_by=self.trainer,
            status=AttendanceRecord.Status.PRESENT,
        )
        self.client.force_login(admin)
        url = reverse("edit_attendance", args=[record.pk])
        detail_url = reverse("attendance_detail", args=[session.pk])
        response = self.client.post(url, {
            "status": record.status, "remarks": "Unchanged status", "reason": "Verified with the trainer",
        }, follow=True)
        self.assertRedirects(response, detail_url)
        self.assertEqual(record.edit_logs.get().reason, "Verified with the trainer")
        self.assertContains(self.client.get(detail_url), "Verified with the trainer")
        self.assertEqual(self.client.get(url).context["form"]["reason"].value(), "Verified with the trainer")

    def test_trainer_can_submit_attendance_for_assigned_team_session(self):
        session = Session.objects.create(
            team=self.assigned_team,
            title="Attendance Practice",
            start_at=timezone.now(),
            end_at=timezone.now(),
            venue="Ground A",
            scheduled_by=self.trainer,
        )
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("take_attendance", args=[session.pk]), {
            f"status_{self.assigned_student.pk}": AttendanceRecord.Status.PRESENT,
            f"remarks_{self.assigned_student.pk}": "On time",
        })

        self.assertRedirects(response, reverse("attendance_detail", args=[session.pk]))
        session.refresh_from_db()
        self.assertTrue(session.attendance_submitted)
        self.assertEqual(session.submitted_by, self.trainer)
        record = AttendanceRecord.objects.get(session=session, member=self.assigned_student)
        self.assertEqual(record.status, AttendanceRecord.Status.PRESENT)
        self.assertEqual(record.remarks, "On time")
        self.assertEqual(record.session.team, self.assigned_team)
        self.assertEqual(record.session.team.sport, self.sport)

    def make_session(self, title, team, start_date, end_date=None, status=Session.Status.SCHEDULED):
        end_date = end_date or start_date
        return Session.objects.create(
            team=team,
            title=title,
            start_at=timezone.make_aware(datetime.combine(start_date, datetime.min.time().replace(hour=6))),
            end_at=timezone.make_aware(datetime.combine(end_date, datetime.min.time().replace(hour=8))),
            venue=self.venue.name,
            scheduled_by=team.coordinator,
            status=status,
        )

    def test_practice_session_filters_work_independently_and_together(self):
        from datetime import date

        early = self.make_session("Early Cricket", self.assigned_team, date(2026, 1, 5), date(2026, 1, 6))
        late = self.make_session("Late Cricket", self.assigned_team, date(2026, 1, 10), date(2026, 1, 12))
        football = self.make_session("Football Practice", self.other_team, date(2026, 1, 10), date(2026, 1, 10))
        admin = self.make_user("admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        self.client.force_login(admin)

        response = self.client.get(reverse("sessions"), {"sport": self.sport.pk})
        self.assertEqual({item.pk for item in response.context["sessions"]}, {early.pk, late.pk})

        response = self.client.get(reverse("sessions"), {"team": self.other_team.pk})
        self.assertEqual([item.pk for item in response.context["sessions"]], [football.pk])

        response = self.client.get(reverse("sessions"), {"start_date": "2026-01-10"})
        self.assertEqual({item.pk for item in response.context["sessions"]}, {late.pk, football.pk})

        response = self.client.get(reverse("sessions"), {"end_date": "2026-01-06"})
        self.assertEqual([item.pk for item in response.context["sessions"]], [early.pk])

        response = self.client.get(reverse("sessions"), {
            "sport": self.sport.pk,
            "team": self.assigned_team.pk,
            "start_date": "2026-01-05",
            "end_date": "2026-01-06",
        })
        self.assertEqual([item.pk for item in response.context["sessions"]], [early.pk])
        self.assertEqual(response.context["form"]["sport"].value(), str(self.sport.pk))
        self.assertEqual(response.context["form"]["team"].value(), str(self.assigned_team.pk))
        self.assertEqual(response.context["form"]["start_date"].value(), "2026-01-05")
        self.assertEqual(response.context["form"]["end_date"].value(), "2026-01-06")

    def test_cancelled_session_can_be_moved_to_deleted_sessions_and_viewed(self):
        from datetime import date

        session = self.make_session("Cancelled Practice", self.assigned_team, date(2026, 2, 1), status=Session.Status.CANCELLED)
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("sessions"), {"action": "archive", "session_id": session.pk})

        self.assertRedirects(response, reverse("sessions"))
        self.assertFalse(Session.objects.filter(pk=session.pk).exists())
        deleted = Session.all_objects.get(pk=session.pk)
        self.assertTrue(deleted.is_deleted)
        self.assertEqual(deleted.deleted_by, self.trainer)
        self.assertIsNotNone(deleted.deleted_at)

        response = self.client.get(reverse("deleted_sessions"))
        self.assertContains(response, "Cancelled Practice")
        self.assertContains(response, "Deleted Session Details")
        self.assertContains(response, self.assigned_team.name)

    def test_deleted_session_can_be_permanently_deleted_by_assigned_trainer(self):
        from datetime import date

        session = self.make_session("Recycle Practice", self.assigned_team, date(2026, 2, 4), status=Session.Status.CANCELLED)
        session.is_deleted = True
        session.save(update_fields=["is_deleted"])
        self.client.force_login(self.trainer)

        response = self.client.post(reverse("permanent_delete_session", args=[session.pk]))

        self.assertRedirects(response, reverse("deleted_sessions"))
        self.assertFalse(Session.all_objects.filter(pk=session.pk).exists())

    def test_trainer_cannot_permanently_delete_other_teams_session(self):
        from datetime import date

        session = self.make_session("Other Recycle Practice", self.other_team, date(2026, 2, 5), status=Session.Status.CANCELLED)
        session.is_deleted = True
        session.save(update_fields=["is_deleted"])
        self.client.force_login(self.trainer)

        self.client.post(reverse("permanent_delete_session", args=[session.pk]))

        self.assertTrue(Session.all_objects.filter(pk=session.pk).exists())

    def test_non_cancelled_session_cannot_be_moved_to_deleted_sessions(self):
        from datetime import date

        session = self.make_session("Active Practice", self.assigned_team, date(2026, 2, 2))
        self.client.force_login(self.trainer)

        self.client.post(reverse("sessions"), {"action": "archive", "session_id": session.pk})

        self.assertTrue(Session.objects.filter(pk=session.pk).exists())
        self.assertFalse(Session.all_objects.get(pk=session.pk).is_deleted)

    def test_completed_session_cannot_be_cancelled_and_has_no_cancel_action(self):
        from datetime import date

        session = self.make_session("Completed Practice", self.assigned_team, date(2026, 2, 3))
        session.attendance_submitted = True
        session.save(update_fields=["attendance_submitted"])
        self.client.force_login(self.trainer)

        response = self.client.get(reverse("sessions"))
        self.assertNotContains(response, "Cancel Session")

        self.client.post(reverse("sessions"), {"action": "cancel", "session_id": session.pk})
        session.refresh_from_db()
        self.assertEqual(session.status, Session.Status.SCHEDULED)

    def test_cancelled_meeting_can_be_moved_to_deleted_meetings_and_viewed(self):
        from datetime import date, time

        admin = self.make_user("meeting-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        meeting = Meeting.objects.create(
            title="Cancelled Selection Meeting",
            meeting_date=date(2026, 3, 1),
            start_time=time(10, 0),
            end_time=time(11, 0),
            venue=self.venue.name,
            agenda="Team selection",
            scheduled_by=admin,
            status=Meeting.Status.CANCELLED,
        )
        meeting.teams.add(self.assigned_team)
        self.client.force_login(admin)

        response = self.client.post(reverse("meetings"), {"action": "archive", "meeting_id": meeting.pk})

        self.assertRedirects(response, reverse("meetings"))
        self.assertFalse(Meeting.objects.filter(pk=meeting.pk).exists())
        deleted = Meeting.all_objects.get(pk=meeting.pk)
        self.assertTrue(deleted.is_deleted)
        self.assertEqual(deleted.deleted_by, admin)
        response = self.client.get(reverse("deleted_meetings"))
        self.assertContains(response, meeting.title)
        self.assertContains(response, "Deleted Meeting Details")

    def test_deleted_meeting_can_be_permanently_deleted(self):
        from datetime import date, time

        admin = self.make_user("delete-meeting-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        meeting = Meeting.all_objects.create(
            title="Recycle Meeting",
            meeting_date=date(2026, 3, 2),
            start_time=time(10, 0),
            end_time=time(11, 0),
            venue=self.venue.name,
            scheduled_by=admin,
            status=Meeting.Status.CANCELLED,
            is_deleted=True,
        )
        self.client.force_login(admin)

        response = self.client.post(reverse("permanent_delete_meeting", args=[meeting.pk]))

        self.assertRedirects(response, reverse("deleted_meetings"))
        self.assertFalse(Meeting.all_objects.filter(pk=meeting.pk).exists())

    def test_meeting_cancellation_requires_non_whitespace_note(self):
        from datetime import date, time

        admin = self.make_user("cancel-meeting-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        meeting = Meeting.objects.create(
            title="Upcoming Meeting",
            meeting_date=date(2026, 4, 1),
            start_time=time(10, 0),
            end_time=time(11, 0),
            venue=self.venue.name,
            scheduled_by=admin,
        )
        self.client.force_login(admin)

        for note in ("", "   "):
            response = self.client.post(reverse("meetings"), {"action": "cancel", "meeting_id": meeting.pk, "ending_note": note})
            self.assertRedirects(response, reverse("meetings"))
            meeting.refresh_from_db()
            self.assertEqual(meeting.status, Meeting.Status.SCHEDULED)

        self.client.post(reverse("meetings"), {"action": "cancel", "meeting_id": meeting.pk, "ending_note": "Venue unavailable"})
        meeting.refresh_from_db()
        self.assertEqual(meeting.status, Meeting.Status.CANCELLED)
        self.assertEqual(meeting.ending_note, "Venue unavailable")

    def test_practice_cancellation_requires_non_whitespace_note(self):
        from datetime import date

        session = self.make_session("Note Required Practice", self.assigned_team, date(2026, 4, 2))
        self.client.force_login(self.trainer)

        for note in ("", "   "):
            response = self.client.post(reverse("sessions"), {"action": "cancel", "session_id": session.pk, "cancellation_note": note})
            self.assertRedirects(response, reverse("sessions"))
            session.refresh_from_db()
            self.assertEqual(session.status, Session.Status.SCHEDULED)

        self.client.post(reverse("sessions"), {"action": "cancel", "session_id": session.pk, "cancellation_note": "Ground unavailable"})
        session.refresh_from_db()
        self.assertEqual(session.status, Session.Status.CANCELLED)
        self.assertEqual(session.cancellation_note, "Ground unavailable")

    def test_meeting_list_defaults_to_one_hundred_rows(self):
        admin = self.make_user("meeting-table-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        self.client.force_login(admin)

        response = self.client.get(reverse("meetings"))

        self.assertContains(response, 'data-default-page-size="100"')

    def test_practice_session_pagination_preserves_filters_and_rows_per_page(self):
        from datetime import date, timedelta

        admin = self.make_user("session-page-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        start = date(2026, 5, 1)
        for index in range(12):
            self.make_session(f"Paged Practice {index + 1}", self.assigned_team, start + timedelta(days=index))
        self.client.force_login(admin)

        response = self.client.get(reverse("sessions"), {
            "sport": self.sport.pk,
            "team": self.assigned_team.pk,
            "rows_per_page": 10,
            "page": 2,
        })

        self.assertEqual(response.context["session_page"].number, 2)
        self.assertEqual(response.context["session_page"].paginator.count, 12)
        self.assertEqual(len(response.context["sessions"]), 2)
        self.assertContains(response, f"sport={self.sport.pk}")
        self.assertContains(response, f"team={self.assigned_team.pk}")
        self.assertContains(response, "rows_per_page=10")

    def test_practice_session_pagination_defaults_to_one_hundred_and_shows_single_page_footer(self):
        from datetime import date, timedelta

        admin = self.make_user("session-footer-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        start = date(2026, 6, 1)
        for index in range(6):
            self.make_session(f"Footer Practice {index + 1}", self.assigned_team, start + timedelta(days=index))
        self.client.force_login(admin)

        response = self.client.get(reverse("sessions"), {"sport": self.sport.pk})

        self.assertEqual(response.context["rows_per_page"], 100)
        self.assertEqual(response.context["session_page"].paginator.per_page, 100)
        self.assertContains(response, "Showing 1-6 of 6")
        self.assertContains(response, ">Previous</a>", html=False)
        self.assertContains(response, ">1</a>", html=False)
        self.assertContains(response, ">Next</a>", html=False)

    def test_profile_photo_upload_is_saved_and_rendered(self):
        image_bytes = (
            b"GIF87a\x01\x00\x01\x00\x80\x01\x00\x00\x00\x00ccc,\x00\x00\x00\x00"
            b"\x01\x00\x01\x00\x00\x02\x02D\x01\x00;"
        )
        photo = SimpleUploadedFile("profile.gif", image_bytes, content_type="image/gif")
        self.client.force_login(self.assigned_student)

        with tempfile.TemporaryDirectory() as media_root, self.settings(MEDIA_ROOT=media_root):
            response = self.client.post(reverse("my_profile"), {
                "first_name": "Assigned",
                "last_name": "Player",
                "gender": "Male",
                "profile_image": photo,
            })
            self.assertRedirects(response, reverse("my_profile"))
            self.assigned_student.profile.refresh_from_db()
            self.assertTrue(self.assigned_student.profile.profile_image.name.startswith("profile_images/"))
            self.assertTrue(os.path.exists(self.assigned_student.profile.profile_image.path))

            response = self.client.get(reverse("my_profile"))
            self.assertContains(response, f'/media/{self.assigned_student.profile.profile_image.name}')

    def test_requested_management_tables_default_to_one_hundred_rows(self):
        admin = self.make_user("table-admin@christuniversity.in", UserProfile.Role.SUPER_ADMIN)
        self.client.force_login(admin)
        for url_name in ("sports", "teams", "members", "trainers"):
            response = self.client.get(reverse(url_name))
            self.assertContains(response, 'data-default-page-size="100"')

    def test_student_bulk_upload_supports_gender_sport_and_team_type(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Student Name", "Student Email", "Mobile Number", "Reg No", "Department", "Class", "Gender", "Sport", "Team Type", "Team", "Status"])
        sheet.append(["Bulk Player", "bulk.player@christuniversity.in", "9876543210", "B001", "MSDS", "I MSc", "Male", "Cricket", "University", "University Team", "Active"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_students_from_file(uploaded, self.trainer)

        self.assertEqual(created, 1)
        self.assertEqual(errors, [])
        student = User.objects.get(email="bulk.player@christuniversity.in")
        self.assertEqual(student.profile.gender, "Male")
        self.assertTrue(Membership.objects.filter(user=student, team=self.assigned_team, is_active=True).exists())

    def test_management_bulk_templates_have_dynamic_dropdowns_and_requested_columns(self):
        school = self.assigned_student.profile.school
        if school is None:
            from .models import School
            school = School.objects.create(name="School of Sciences")

        team_book = _management_bulk_workbook("teams")
        team_sheet = team_book["Sports Teams"]
        self.assertEqual([team_sheet.cell(1, column).value for column in range(1, 9)], [
            "Sport", "Team Name", "Team Type", "Gender", "Captain Email", "Vice Captain Email", "Trainer", "Status",
        ])
        self.assertEqual(len(team_sheet.data_validations.dataValidation), 5)
        self.assertEqual(team_book["_Lookups"].sheet_state, "hidden")

        student_book = _management_bulk_workbook("students")
        student_sheet = student_book["Students"]
        self.assertEqual([student_sheet.cell(1, column).value for column in range(1, 12)], [
            "Student Name", "Student Email", "Mobile Number", "Reg No", "School", "Department",
            "Sport", "Team Type", "Gender", "Team", "Status",
        ])
        student_formulas = [validation.formula1 for validation in student_sheet.data_validations.dataValidation]
        self.assertIn("=MgmtSchoolsList", student_formulas)
        self.assertIn("=MgmtGendersList", student_formulas)
        self.assertIn("=INDIRECT($L2)", student_formulas)
        self.assertIn("=INDIRECT($M2)", student_formulas)
        self.assertIn('$G2&"|"&$H2&"|"&$I2', student_sheet["M2"].value)

        trainer_book = _management_bulk_workbook("trainers")
        trainer_sheet = trainer_book["Trainers"]
        self.assertEqual([trainer_sheet.cell(1, column).value for column in range(1, 10)], [
            "Trainer Name", "Trainer Email", "Mobile Number", "Reg No", "Sport", "Team Type", "Gender", "Team", "Status",
        ])
        self.assertIn('$E2&"|"&$F2&"|"&$G2', trainer_sheet["K2"].value)
        self.assertIn("=MgmtStatusesList", [validation.formula1 for validation in trainer_sheet.data_validations.dataValidation])

    def test_all_applicable_bulk_templates_have_active_inactive_status_dropdown(self):
        for kind in ("sports", "venues", "schools"):
            workbook = _simple_status_bulk_workbook(kind)
            sheet = workbook["Sample"]
            self.assertIn("Status", [cell.value for cell in sheet[1]])
            self.assertEqual(
                [validation.formula1 for validation in sheet.data_validations.dataValidation],
                ["=SimpleStatusesList"],
            )
            lookup_values = [workbook["_Lookups"].cell(row, 1).value for row in (2, 3)]
            self.assertEqual(lookup_values, ["Active", "Inactive"])

        for kind in ("teams", "students", "trainers"):
            workbook = _management_bulk_workbook(kind)
            sheet = workbook[{"teams": "Sports Teams", "students": "Students", "trainers": "Trainers"}[kind]]
            self.assertIn("Status", [cell.value for cell in sheet[1]])
            self.assertIn("=MgmtStatusesList", [validation.formula1 for validation in sheet.data_validations.dataValidation])

    def test_bulk_imports_reject_nonstandard_status_values(self):
        cases = (
            (import_sports_from_file, ["Sport Name", "Description", "Status"], ["Status Sport", "", "Deactivated"]),
            (import_venues_from_file, ["Venue Name", "Location", "Status"], ["Status Venue", "", "Yes"]),
            (import_schools_from_file, ["School Name", "Description", "Status"], ["Status School", "", "Disabled"]),
        )
        for importer, headers, values in cases:
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(headers)
            sheet.append(values)
            uploaded = BytesIO()
            workbook.save(uploaded)
            uploaded.seek(0)
            created, errors = importer(uploaded)
            self.assertEqual(created, 0)
            self.assertEqual(errors, ["Row 2: Status must be Active or Inactive."])

    def test_inactive_status_is_saved_for_sport_and_trainer(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport Name", "Description", "Status"])
        sheet.append(["Inactive Sport", "", "Inactive"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)
        created, errors = import_sports_from_file(uploaded)
        self.assertEqual((created, errors), (1, []))
        self.assertFalse(Sport.objects.get(name="Inactive Sport").is_active)

        trainer_book = Workbook()
        trainer_sheet = trainer_book.active
        trainer_sheet.append(["Trainer Name", "Trainer Email", "Mobile Number", "Reg No", "Status"])
        trainer_sheet.append(["Inactive Coach", "inactive.coach@christuniversity.in", "", "IC01", "Inactive"])
        trainer_upload = BytesIO()
        trainer_book.save(trainer_upload)
        trainer_upload.seek(0)
        created, errors = import_trainers_from_file(trainer_upload)
        self.assertEqual((created, errors), (1, []))
        trainer = User.objects.get(email="inactive.coach@christuniversity.in")
        self.assertFalse(trainer.is_active)
        self.assertEqual(trainer.profile.account_status, UserProfile.AccountStatus.DEACTIVATED)

    def test_team_bulk_upload_validates_dropdown_values_and_assigns_trainer(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport", "Team Name", "Team Type", "Gender", "Captain Email", "Vice Captain Email", "Trainer", "Status"])
        sheet.append(["Cricket", "New Team", "Reserve", "Female", "", "", f"{self.trainer.email}", "Active"])
        sheet.append(["Unknown Sport", "Bad Team", "University", "Male", "", "", "", "Active"])
        sheet.append(["Cricket", "Bad Type", "Invalid", "Male", "", "", "", "Active"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_teams_from_file(uploaded)

        self.assertEqual(created, 1)
        self.assertEqual(len(errors), 2)
        self.assertEqual(Team.objects.get(name="New Team").coordinator, self.trainer)
        self.assertIn("Unknown Sport", errors[0])
        self.assertIn("Team Type", errors[1])

    def test_student_team_dropdown_combination_is_enforced(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Student Name", "Student Email", "Mobile Number", "Reg No", "School", "Department", "Sport", "Team Type", "Team", "Gender", "Status"])
        sheet.append(["Valid Student", "valid.bulk@christuniversity.in", "", "V001", "", "MSDS", "Cricket", "University", "University Team", "Male", "Active"])
        sheet.append(["Invalid Student", "invalid.bulk@christuniversity.in", "", "V002", "", "MSDS", "Cricket", "University", "University Team", "Female", "Active"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_students_from_file(uploaded, self.trainer)

        self.assertEqual(created, 1)
        self.assertEqual(len(errors), 1)
        self.assertTrue(Membership.objects.filter(user__email="valid.bulk@christuniversity.in", team=self.assigned_team).exists())
        self.assertFalse(User.objects.filter(email="invalid.bulk@christuniversity.in").exists())
        self.assertIn("No active Team matched", errors[0])

    def test_trainer_bulk_upload_supports_exact_team_hierarchy_and_multiple_rows(self):
        second_team = Team.objects.create(
            sport=self.other_sport,
            name="Second Team",
            team_type=Team.TeamType.RECREATIONAL,
            gender=Team.TeamGender.FEMALE,
        )
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Trainer Name", "Trainer Email", "Mobile Number", "Reg No", "Sport", "Team Type", "Team", "Gender"])
        sheet.append(["Bulk Coach", "bulk.coach@christuniversity.in", "9876543212", "TC01", "Cricket", "University", "University Team", "Male"])
        sheet.append(["Bulk Coach", "bulk.coach@christuniversity.in", "9876543212", "TC01", "Football", "Recreational", "Second Team", "Female"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_trainers_from_file(uploaded)

        self.assertEqual(created, 2)
        self.assertEqual(errors, [])
        trainer = User.objects.get(email="bulk.coach@christuniversity.in")
        self.assigned_team.refresh_from_db()
        second_team.refresh_from_db()
        self.assertEqual(self.assigned_team.coordinator, trainer)
        self.assertEqual(second_team.coordinator, trainer)

    @patch("core.views.create_notifications")
    def test_session_bulk_upload_matches_all_four_team_fields(self, mocked_notifications):
        target_team = Team.objects.create(
            sport=self.sport,
            name="Shared Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.trainer,
        )
        Team.objects.create(
            sport=self.sport,
            name="Shared Team",
            team_type=Team.TeamType.UNIVERSITY,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.trainer,
        )
        Team.objects.create(
            sport=self.sport,
            name="Shared Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.MALE,
            coordinator=self.trainer,
        )
        Team.objects.create(
            sport=self.other_sport,
            name="Shared Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.trainer,
        )
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport", "Team Name", "Team Type", "Gender", "Title", "Start Date", "End Date", "From Time", "To Time", "Schedule", "Full Day", "Venue", "Other Venue", "Notes"])
        sheet.append(["Cricket", "Shared Team", "Reserve", "Female", "Exact Team Practice", "2026-11-01", "2026-11-01", "06:30", "08:30", "Morning", "No", "Ground A", "", "Drills"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_sessions_from_file(uploaded, self.trainer)

        self.assertEqual(created, 1)
        self.assertEqual(errors, [])
        self.assertEqual(Session.objects.get(title="Exact Team Practice").team, target_team)
        mocked_notifications.assert_called_once()

    def test_session_bulk_upload_reports_missing_and_invalid_team_details(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport", "Team Name", "Team Type", "Gender", "Title", "Start Date", "End Date", "From Time", "To Time", "Schedule", "Full Day", "Venue", "Other Venue", "Notes"])
        sheet.append(["Cricket", "", "University", "Male", "Missing Team", "2026-11-01", "2026-11-01", "06:30", "08:30", "Morning", "No", "Ground A", "", ""])
        sheet.append(["Cricket", "University Team", "Invalid Type", "Male", "Invalid Type", "2026-11-01", "2026-11-01", "06:30", "08:30", "Morning", "No", "Ground A", "", ""])
        sheet.append(["Cricket", "University Team", "University", "Unknown", "Invalid Gender", "2026-11-01", "2026-11-01", "06:30", "08:30", "Morning", "No", "Ground A", "", ""])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_sessions_from_file(uploaded, self.trainer)

        self.assertEqual(created, 0)
        self.assertEqual(len(errors), 3)
        self.assertIn("Team Name required", errors[0])
        self.assertIn("Team Type 'Invalid Type' is invalid", errors[1])
        self.assertIn("Gender 'Unknown' is invalid", errors[2])

    def test_session_template_has_dynamic_dependent_dropdowns_and_date_format(self):
        Team.objects.create(
            sport=self.sport,
            name="Shared Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.trainer,
        )

        workbook = build_sessions_bulk_upload_workbook()
        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        reloaded = load_workbook(output, data_only=False)
        sheet = reloaded["Practice Sessions"]

        self.assertEqual(reloaded["_Lookups"].sheet_state, "hidden")
        self.assertEqual([sheet.cell(1, index).value for index in range(1, 5)], ["Sport", "Team Type", "Team Name", "Gender"])
        self.assertEqual(sheet["F2"].number_format, "DD/MM/YYYY")
        self.assertEqual(sheet["G2"].number_format, "DD/MM/YYYY")
        self.assertIn("VLOOKUP($A2", sheet["O2"].value)
        formulas = [validation.formula1 for validation in sheet.data_validations.dataValidation]
        self.assertIn("=SportsList", formulas)
        self.assertIn("=SchedulesList", formulas)
        self.assertIn("=VenuesList", formulas)
        self.assertIn("=INDIRECT($O2)", formulas)
        self.assertIn("=INDIRECT($P2)", formulas)
        self.assertIn("=INDIRECT($Q2)", formulas)

        output.seek(0)
        parsed_rows = read_bulk_upload_rows(output)
        self.assertEqual(len(parsed_rows), 1)
        self.assertNotIn("teamtyperange", parsed_rows[0])

    @patch("core.views.create_notifications")
    def test_session_bulk_upload_ignores_blank_formula_rows_and_keeps_excel_row_numbers(self, mocked_notifications):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([
            "Sport", "Team Type", "Team Name", "Gender", "Title", "Start Date", "End Date",
            "From Time", "To Time", "Schedule", "Full Day", "Venue", "Other Venue", "Notes",
            "_TeamTypeRange", "_TeamRange", "_GenderRange",
        ])
        valid = ["Cricket", "University", "University Team", "Male", "Practice", "01/11/2026", "01/11/2026", "06:30", "08:30", "Morning", "No", "Ground A", "", ""]
        sheet.append([*valid, "DependentList1", "DependentList2", "DependentList3"])
        sheet.append([None] * 14 + ["EmptyList", "EmptyList", "EmptyList"])
        sheet.append([*valid, "DependentList1", "DependentList2", "DependentList3"])
        sheet.append(["Cricket"] + [None] * 13 + ["DependentList1", "EmptyList", "EmptyList"])
        for _ in range(496):
            sheet.append([None] * 14 + ["EmptyList", "EmptyList", "EmptyList"])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_sessions_from_file(uploaded, self.trainer)

        self.assertEqual(created, 2)
        self.assertEqual(len(errors), 1)
        self.assertTrue(errors[0].startswith("Row 5:"))
        self.assertIn("Team Name", errors[0])
        self.assertEqual(mocked_notifications.call_count, 2)

    @patch("core.views.create_notifications")
    def test_session_bulk_upload_accepts_excel_dates_and_ddmmyyyy_rows(self, mocked_notifications):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport", "Team Type", "Team Name", "Gender", "Title", "Start Date", "End Date", "From Time", "To Time", "Schedule", "Full Day", "Venue", "Other Venue", "Notes"])
        sheet.append(["Cricket", "University", "University Team", "Male", "Excel Date", timezone.localdate(), timezone.localdate(), "06:30", "08:30", "Morning", "No", "Ground A", "", ""])
        sheet.append(["Cricket", "University", "University Team", "Male", "Text Date", "02/11/2026", "03/11/2026", "06:30", "08:30", "Evening", "No", "Ground A", "", ""])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_sessions_from_file(uploaded, self.trainer)

        self.assertEqual(created, 2)
        self.assertEqual(errors, [])
        self.assertEqual(Session.objects.get(title="Text Date").schedule_slot, Session.ScheduleSlot.EVENING)
        self.assertEqual(mocked_notifications.call_count, 2)

    def test_session_bulk_upload_rejects_stale_schedule_venue_and_team(self):
        stale_team = Team.objects.create(
            sport=self.sport,
            name="Old Team",
            team_type=Team.TeamType.RESERVE,
            gender=Team.TeamGender.FEMALE,
            coordinator=self.trainer,
            is_active=False,
        )
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Sport", "Team Type", "Team Name", "Gender", "Title", "Start Date", "End Date", "From Time", "To Time", "Schedule", "Full Day", "Venue", "Other Venue", "Notes"])
        sheet.append(["Cricket", "Reserve", stale_team.name, "Female", "Stale Team", "01/11/2026", "01/11/2026", "06:30", "08:30", "Morning", "No", "Ground A", "", ""])
        sheet.append(["Cricket", "University", "University Team", "Male", "Bad Schedule", "01/11/2026", "01/11/2026", "06:30", "08:30", "Night", "No", "Ground A", "", ""])
        sheet.append(["Cricket", "University", "University Team", "Male", "Stale Venue", "01/11/2026", "01/11/2026", "06:30", "08:30", "Morning", "No", "Deleted Ground", "", ""])
        uploaded = BytesIO()
        workbook.save(uploaded)
        uploaded.seek(0)

        created, errors = import_sessions_from_file(uploaded, self.trainer)

        self.assertEqual(created, 0)
        self.assertEqual(len(errors), 3)
        self.assertIn("No team matched", errors[0])
        self.assertIn("Schedule 'Night' is invalid", errors[1])
        self.assertIn("Venue 'Deleted Ground' was not found or is inactive", errors[2])
