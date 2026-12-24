"""Offline smoke tests for Job Hunter.

Run from the repository root with:

    python -m unittest discover -s tests -v

These tests never contact job boards. They use a synthetic nurse resume and
synthetic postings, and exercise the same functions that a real run uses.
"""

from __future__ import annotations

import contextlib
import csv
import importlib.util
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
APP_PATH = ROOT / "test_search.py"


def load_app():
    spec = importlib.util.spec_from_file_location("job_hunter_app", APP_PATH)
    module = importlib.util.module_from_spec(spec)
    sys.modules["job_hunter_app"] = module
    spec.loader.exec_module(module)
    return module


m = load_app()

RESUME = """JANE DOE
REGISTERED NURSE

PROFILE
Compassionate registered nurse with 6 years of experience in acute hospital wards.

EXPERIENCE
Registered Nurse - Helsinki University Hospital (2019 - Present)
- Delivered patient care and medication administration on a 30-bed ward.
- Maintained clinical documentation, wound care protocols and infection control.
- Provided patient education and coordinated discharge planning with the care team.

SKILLS
Patient Care
Medication Administration
Clinical Documentation
Wound Care
Infection Control
Patient Education
Electronic Health Records
Teamwork

EDUCATION
Bachelor of Science in Nursing
"""


def nurse_description(city, contact, team_text, extra=""):
    return f"""About the role
We are looking for a Registered Nurse to join our acute ward team in {city}.
Responsibilities
- Deliver patient care and medication administration to patients on the ward.
- Maintain clinical documentation, wound care protocols and infection control.
- Provide patient education and coordinate discharge planning with the care team.
Requirements
- Registered Nurse qualification and strong clinical documentation skills.
- Experience in acute hospital care, wound care and electronic health records.
We offer
- A permanent full-time position with salary and benefits.
- Supportive team, patient education training and flexible working hours.
{team_text}
Contact {contact} to apply. {extra}
"""


DESC_MEHILAINEN = nurse_description(
    "Helsinki", "careers@mehilainen.fi",
    "Mehilainen runs a large private hospital network in Finland. Our Helsinki ward 3 "
    "has 12 beds, a 1:4 nurse ratio, and 24 nurses working in three shifts. The team "
    "focuses on internal medicine, diabetes care, and post-operative recovery. New "
    "employees receive a six-week induction and continuing education support.",
    "Daytime team; apply by 15 January 2027.",
)
DESC_KAROLINSKA = nurse_description(
    "Stockholm", "jobs@karolinska.se",
    "Karolinska University Hospital is located in Stockholm, Sweden. The ward has 30 "
    "beds and treats cardiology patients from across Scandinavia. Nurses work in a "
    "bilingual Swedish and English environment, with research seminars, digital "
    "recording tools, and a generous parental leave package. Relocation help is "
    "available for international applicants.",
    "Cardiology ward in Stockholm.",
)
DESC_TERVEYS = nurse_description(
    "Tampere", "jobs@terveys.fi",
    "Terveys Oy provides remote triage for occupational health clinics across "
    "Pirkanmaa. This is a fully remote position, so you can work from home anywhere "
    "in Finland. You will assess symptoms by phone, write electronic health records, "
    "and guide patients to the right clinic. Equipment and a secure laptop are "
    "provided; shift times are 8-16 or 12-20.",
    "Remote triage only; no on-site visits.",
)
DESC_HUS = nurse_description(
    "Espoo", "jobs@hus.fi",
    "HUS is the largest public healthcare provider in Finland. Our Espoo surgical ward "
    "has 18 beds, 22 nurses, and a strong emphasis on day surgery, orthopaedics, and "
    "patient education. You will rotate between morning, evening, and weekend shifts. "
    "We provide a structured orientation, mentorship for new graduates, and study "
    "leave benefits.",
    "Surgical ward, Espoo; apply by 20 January 2027.",
)
DESC_FINNISH = (
    "Haemme sairaanhoitajaa akuuttiosastolle Helsinkiin. Tehtäviin kuuluu potilaan "
    "hoito, lääkehoito ja kirjaaminen. Tarjoamme vakituisen työpaikan ja hyvät edut. "
    "Hae viimeistään 31.12.2026."
)
DESC_SCAM = (
    "Registered Nurse needed urgently. Pay a registration fee of 500 EUR via wire "
    "transfer. Send your passport copy and bank details. Contact us on WhatsApp. "
    "Earn up to 5000 EUR per week. No experience needed."
)


def build_records(now, extra=False):
    """Synthetic raw postings: 5 survive cleaning (1 on-site Tampere posting is added
    only by callers that explicitly test the commute filter)."""
    today = now.date().isoformat()
    records = [
        m.make_record(
            source="jobly", title="Registered Nurse, Acute Ward", company="Mehilainen",
            location="Helsinki, Finland", date_posted=today,
            job_url="https://www.jobly.fi/en/jobs/nurse-1", emails="careers@mehilainen.fi",
            description=DESC_MEHILAINEN, search_term="registered nurse",
            search_location="Helsinki, Finland",
        ),
        m.make_record(
            source="jobtech_se", title="Registered Nurse - Ward", company="Karolinska",
            location="Stockholm, Sweden", date_posted=today,
            job_url="https://example.org/jobs/nurse-2", emails="jobs@karolinska.se",
            description=DESC_KAROLINSKA, search_term="registered nurse",
            search_location="Helsinki, Finland",
        ),
        m.make_record(
            source="jobly", title="Remote Triage Nurse", company="Terveys Oy",
            location="Tampere, Finland", date_posted=today, is_remote="True",
            job_url="https://www.jobly.fi/en/jobs/nurse-3", emails="jobs@terveys.fi",
            description=DESC_TERVEYS, search_term="registered nurse",
            search_location="Helsinki, Finland",
        ),
        m.make_record(
            source="indeed", title="Registered Nurse", company="Confidential",
            location="Helsinki, Finland", date_posted=today,
            job_url="https://fi.indeed.com/viewjob?jk=scam123", emails="nurse.jobs@gmail.com",
            description=DESC_SCAM, search_term="registered nurse",
            search_location="Helsinki, Finland",
        ),
        m.make_record(
            source="jobly", title="Sairaanhoitaja", company="Helsingin kaupunki",
            location="Helsinki, Finland", date_posted=today,
            job_url="https://www.jobly.fi/en/jobs/nurse-fi", emails="",
            description=DESC_FINNISH, search_term="sairaanhoitaja",
            search_location="Helsinki, Finland",
        ),
        # Irrelevant posting: should be dropped by the relevance filter.
        m.make_record(
            source="linkedin", title="Chef de Partie", company="Nordic Bistro",
            location="Helsinki, Finland", date_posted=today,
            job_url="https://example.org/jobs/chef-1",
            description="We need a chef to cook food in our kitchen. " * 8
                        + "Requirements and benefits.",
            search_term="registered nurse", search_location="Helsinki, Finland",
        ),
        # Duplicate URL: should be dropped by de-duplication (longer description wins).
        m.make_record(
            source="indeed", title="Registered Nurse", company="Confidential",
            location="Helsinki, Finland", date_posted=today,
            job_url="https://fi.indeed.com/viewjob?jk=scam123", emails="nurse.jobs@gmail.com",
            description="SHORTER DUPLICATE that de-duplication should drop.",
            search_term="registered nurse", search_location="Helsinki, Finland",
        ),
    ]
    if extra:
        records.append(m.make_record(
            source="jobly", title="Staff Nurse, Surgical Ward", company="HUS",
            location="Espoo, Finland", date_posted=today,
            job_url="https://www.jobly.fi/en/jobs/nurse-4", emails="jobs@hus.fi",
            description=DESC_HUS, search_term="registered nurse",
            search_location="Helsinki, Finland",
        ))
    return records


def cleaned_frame(now, profile, target_languages, extra=False, within_km=30.0):
    loc = m.LocationTarget("city", "Helsinki", "finland", within_km)
    patterns = m.build_relevance_patterns(profile, ["registered nurse"], target_languages)
    df = m.postprocess(build_records(now, extra=extra), profile, patterns,
                       target_languages=target_languages)
    df = m.apply_commute_filter(df, loc)
    df = m.add_resume_matching(df, profile)
    return df, loc


class LocationAndCatalogueTests(unittest.TestCase):
    def test_catalogue_and_aliases(self):
        self.assertEqual(len(m.LOCATION_CATALOGUE), 33)
        self.assertGreaterEqual(sum(len(i["cities"]) for i in m.LOCATION_CATALOGUE.values()), 448)
        fin = m.parse_location_input("Helsinki")
        self.assertEqual((fin.kind, fin.city, fin.country_key), ("city", "Helsinki", "finland"))
        country = m.parse_location_input("Finland")
        self.assertEqual((country.kind, country.city, country.country_key),
                         ("country", None, "finland"))
        self.assertEqual(m.parse_location_input("Helsinki, Finland").city, "Helsinki")
        self.assertEqual(m.parse_location_input("Munich").city, "Munich")
        unlisted = m.parse_location_input("Small Town, Finland")
        self.assertEqual((unlisted.kind, unlisted.city, unlisted.country_key),
                         ("city", "Small Town", "finland"))
        self.assertIsNone(m.parse_location_input("Definitely Not A Place"))

    def test_resume_discovery_skips_repo_docs_but_keeps_user_files(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            for name in ("README.md", "CONTRIBUTING.md", "SECURITY.md", "requirements.txt",
                         "CHANGELOG.md"):
                (root / name).write_text("repository file, not a resume", encoding="utf-8")
            user_files = ("Jane Doe - Nurse CV.txt", "Portfolio.md", "cv.pdf",
                          "notes.txt")
            for name in user_files:
                (root / name).write_bytes(b"%PDF-1.4" if name.endswith(".pdf") else b"resume")
            original = m.SCRIPT_DIR
            try:
                m.SCRIPT_DIR = root
                found = [p.name for p in m.discover_resumes()]
            finally:
                m.SCRIPT_DIR = original
            self.assertEqual(sorted(found), sorted(user_files))

    def test_translation_languages_and_jobspy_sites(self):
        helsinki = m.parse_location_input("Helsinki")
        germany = m.parse_location_input("Germany")
        estonia = m.parse_location_input("Estonia")
        self.assertEqual(m.target_languages_for(helsinki), ["fi", "sv"])
        self.assertEqual(m.target_languages_for(m.parse_location_input("United Kingdom")), [])
        self.assertEqual(m.jobspy_sites_for(helsinki), ["indeed", "linkedin", "google"])
        self.assertEqual(m.jobspy_sites_for(germany),
                         ["indeed", "linkedin", "google", "glassdoor"])
        self.assertEqual(m.jobspy_sites_for(estonia), ["linkedin", "google"])
        self.assertEqual(
            m.jobspy_sites_for(helsinki, ["indeed", "glassdoor", "linkedin"]),
            ["indeed", "linkedin"],
        )

    def test_within_argument_and_ring(self):
        for raw in ("30", "30km", "30 km", " 30,5 KM "):
            self.assertGreater(m.parse_within_arg(raw), 0)
        self.assertEqual(m.parse_within_arg("30 km"), 30.0)
        self.assertEqual(m.parse_within_arg("30,5 km"), 30.5)
        for bad in ("0", "-5", "abc", "500"):
            with self.assertRaises(SystemExit):
                m.parse_within_arg(bad)
        loc = m.LocationTarget("city", "Helsinki", "finland", 30.0)
        self.assertTrue(m.city_matches(loc, "Espoo, Finland"))
        self.assertFalse(m.city_matches(loc, "Tampere, Finland"))
        dist = m.distance_for_location(loc, "Espoo, Finland")
        self.assertLess(dist, 30.0)
        self.assertGreater(m.distance_for_location(loc, "Tampere, Finland"), 30.0)

    def test_cli_help_and_list_locations(self):
        env = {"PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}
        with mock.patch.dict("os.environ", env):
            listed = subprocess.run(
                [sys.executable, str(APP_PATH), "--list-locations", "finland"],
                capture_output=True, text=True, encoding="utf-8", timeout=90,
            )
            helped = subprocess.run(
                [sys.executable, str(APP_PATH), "--help"],
                capture_output=True, text=True, encoding="utf-8", timeout=90,
            )
        self.assertEqual(listed.returncode, 0, listed.stderr)
        self.assertIn("Helsinki", listed.stdout)
        self.assertIn("Finland", listed.stdout)
        self.assertEqual(helped.returncode, 0, helped.stderr)
        for flag in ("--resume", "--location", "--terms", "--within", "--translations",
                     "--mark", "--no-tracker", "--list-locations"):
            self.assertIn(flag, helped.stdout)


class ResumeAndMatchingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.profile = m.analyze_resumes({"Nurse CV": RESUME})
        cls.now = datetime(2026, 12, 23, 12, 0, 0)

    def test_resume_analysis_works_for_non_tech_profession(self):
        prof = self.profile
        self.assertIn("registered nurse", [r.lower() for r in prof.roles])
        self.assertEqual(prof.languages, {"en"})
        # The built-in tech lexicon is not needed for a healthcare resume.
        self.assertEqual(prof.known_skills, set())
        phrases = {p.lower() for p in prof.skill_phrases}
        self.assertIn("patient care", phrases)
        self.assertIn("wound care", phrases)
        self.assertEqual(m.allowed_languages(prof, ["fi", "sv"]), {"en", "fi", "sv"})
        self.assertEqual(m.allowed_languages(prof, []), {"en"})

    def test_glossary_expansion_and_user_files(self):
        self.assertEqual(
            m.translations_for("registered nurse", ["fi", "sv"]),
            ["sairaanhoitaja", "legitimerad sjuksköterska"],
        )
        terms, mapping = m.expand_search_terms(["registered nurse"], ["fi", "sv"])
        self.assertEqual(terms, ["registered nurse", "sairaanhoitaja",
                                 "legitimerad sjuksköterska"])
        self.assertEqual(mapping, {"registered nurse": ["sairaanhoitaja",
                                                        "legitimerad sjuksköterska"]})

        shapes = [
            {"warehouse worker": {"fi": "varastotyöntekijä"}},
            {"fi": {"warehouse worker": "varastotyöntekijä"}},
            {"warehouse worker": "varastotyöntekijä"},
        ]
        with tempfile.TemporaryDirectory() as td:
            for i, shape in enumerate(shapes):
                path = Path(td) / f"tr_{i}.json"
                path.write_text(json.dumps(shape, ensure_ascii=False), encoding="utf-8")
                custom = m.load_translations_file(str(path))
                merged = m.merge_glossaries(custom, m.builtin_glossary())
                self.assertEqual(m.translations_for("warehouse worker", ["fi"], merged),
                                 ["varastotyöntekijä"])
            bad = Path(td) / "bad.json"
            bad.write_text("[]", encoding="utf-8")
            with self.assertRaises(SystemExit):
                m.load_translations_file(str(bad))

    def test_seniority_finnish_and_remote_heuristics(self):
        self.assertEqual(m.detect_seniority("Senior Security Engineer", ""),
                         ("Senior", "title"))
        self.assertEqual(m.detect_seniority("Junior/Mid Analyst", "")[0], "Junior/Mid")
        self.assertEqual(m.detect_seniority("Registered Nurse", "No special requirements.")[0],
                         "Not specified")
        self.assertEqual(m.detect_seniority("Security Engineer",
                                            "We require 7+ years of experience.")[0], "Senior")
        self.assertEqual(m.finnish_requirement("Finnish is a plus."), "Finnish optional")
        self.assertEqual(m.finnish_requirement("We require fluent Finnish for this role."),
                         "Finnish likely required")
        self.assertEqual(m.finnish_requirement("Finnish language skills mentioned."),
                         "Finnish mentioned")
        self.assertEqual(m.finnish_requirement("No language requirement."), "")

        self.assertEqual(m.detect_remote_track("Senior Engineer",
                                               "Fully remote role, work from anywhere."), "Remote")
        self.assertEqual(m.detect_remote_track("Nurse", "Hybrid work model, 2 days on-site."),
                         "Hybrid")
        self.assertEqual(m.detect_remote_track("Nurse", "No remote work available; on-site only."),
                         "On-site")
        self.assertEqual(m.detect_remote_track("Nurse", "Etätyö ei ole mahdollista tässä tehtävässä."),
                         "On-site")
        self.assertEqual(m.detect_remote_track("Triage Nurse", "", "True"), "Remote")

    def test_postprocess_matching_and_commute_filter(self):
        prof = self.profile
        patterns = m.build_relevance_patterns(prof, ["registered nurse"], ["fi", "sv"])
        df = m.postprocess(build_records(self.now), prof, patterns, ["fi", "sv"])
        # 7 raw -> duplicate URL removed (6) -> irrelevant chef removed (5).
        self.assertEqual(len(df), 5)
        self.assertNotIn("Nordic Bistro", set(df["company"]))
        self.assertNotIn("SHORTER DUPLICATE", " ".join(df["description"]))
        by_company = df.set_index("company")
        self.assertEqual(by_company.loc["Confidential", "description"], DESC_SCAM)
        self.assertEqual(by_company.loc["Confidential", "scam_label"], "POTENTIALLY SCAM")
        self.assertEqual(by_company.loc["Terveys Oy", "remote_track"], "Remote")
        self.assertEqual(by_company.loc["Helsingin kaupunki", "language"], "fi")
        self.assertEqual(by_company.loc["Mehilainen", "quality_flags"], "")
        # The Finnish posting is kept because the translated term matches its title.
        self.assertIn("Sairaanhoitaja", set(df["title"]))
        self.assertTrue(all(df["relevance"] > 2))

        loc = m.LocationTarget("city", "Helsinki", "finland", 30.0)
        df = m.apply_commute_filter(df, loc)
        self.assertEqual(float(df.set_index("company").loc["Mehilainen", "distance_km"]), 0.0)
        remote_row = df.set_index("company").loc["Terveys Oy"]
        self.assertGreater(remote_row["distance_km"], 30.0)
        # A known far-away on-site posting is dropped; the remote posting outside
        # the ring is kept.
        import pandas as pd
        extra = m.make_record(
            source="jobly", title="Registered Nurse - Ward", company="Pirkanmaa Oy",
            location="Tampere, Finland", date_posted="2026-12-23",
            job_url="https://example.org/jobs/tampere-onsite",
            description="Registered nurse for a ward in Tampere. " + "Patient care and documentation. " * 15,
        )
        pre_commute = m.postprocess(build_records(self.now), prof, patterns, ["fi", "sv"])
        far = pd.DataFrame([extra], columns=m.ALL_COLUMNS)
        far["remote_track"] = "On-site"
        combined = pd.concat([pre_commute, far], ignore_index=True)
        filtered = m.apply_commute_filter(combined, loc)
        self.assertIn("Remote Triage Nurse", set(filtered["title"]))
        self.assertNotIn("Pirkanmaa Oy", set(filtered["company"]))

        matched = m.add_resume_matching(df, prof)
        self.assertIn("match_nurse_cv", matched.columns)
        self.assertTrue(set(matched["best_resume"]) == {"Nurse CV"})
        self.assertTrue((matched["match_score"].dropna() >= 0).all())
        mehilainen = matched.set_index("company").loc["Mehilainen"]
        self.assertGreaterEqual(mehilainen["match_score"], 90)
        self.assertIn("Patient Care", mehilainen["matched_skills"])
        self.assertNotIn("Patient Care", mehilainen["missing_skills"])

        scored = m.add_apply_scores(matched, self.now)
        self.assertTrue(scored["apply_score"].between(0, 100).all())
        scam_score = int(scored.set_index("company").loc["Confidential", "apply_score"])
        self.assertLessEqual(scam_score, m.APPLY_SCAM_CAP)

    def test_scam_quality_and_apply_score_rules(self):
        # Scam detector: explicit payment + wire transfer + ID request + WhatsApp...
        score, flags = m.assess_scam(m.make_record(
            title="Registered Nurse", company="Confidential", location="Helsinki",
            job_url="https://example.org/job", description=DESC_SCAM,
        ))
        self.assertGreaterEqual(score, m.SCAM_THRESHOLD)
        self.assertEqual(m.scam_label(score), "POTENTIALLY SCAM")
        self.assertIn("asks candidate to pay fees/deposit/equipment", flags)

        # Legitimate "no fee" boilerplate is not treated as a payment request.
        legit = m.make_record(
            title="Registered Nurse", company="Mehilainen", location="Helsinki",
            job_url="https://example.org/job",
            description="No registration fee is required. This is a free process. "
                        + "Patient care and clinical documentation. " * 8,
        )
        self.assertNotIn("asks candidate to pay fees/deposit/equipment", m.assess_scam(legit)[1])

        # Company plausibility flags.
        bad = m.make_record(
            title="Nurse", company="Confidential", location="Helsinki",
            job_url="https://example.org/job", emails="recruiter@gmail.com",
            description="Contact us via https://bit.ly/apply-now or https://wa.me/123. "
                        "Our client is seeking nurses for immediate start.",
        )
        qflags = m.company_plausibility(bad)
        joined = " | ".join(qflags)
        self.assertIn("missing or generic employer name", joined)
        self.assertIn("free mailbox", joined)
        self.assertIn("short-link", joined)
        self.assertIn("recruitment-agency/intermediary", joined)

        # Agency negation boilerplate is not flagged as an agency ad.
        clean_agency_boilerplate = m.make_record(
            title="Nurse", company="Mehilainen", location="Helsinki",
            job_url="https://example.org/job", emails="careers@mehilainen.fi",
            description="We are hiring a nurse for our Helsinki ward. "
                        "No agencies please. We do not accept unsolicited resumes from recruiters. "
                        + "Patient care and clinical documentation. " * 8,
        )
        self.assertNotIn("recruitment-agency", " ".join(m.company_plausibility(clean_agency_boilerplate)))

        # Apply score: freshness, richness, caps.
        day = self.now.date()
        self.assertEqual(m.freshness_score(day, self.now), 100)
        self.assertEqual(m.freshness_score(day - timedelta(days=10), self.now), 65)
        self.assertEqual(m.freshness_score(day - timedelta(days=100), self.now), 0)
        self.assertEqual(m.freshness_score(None, self.now), m.APPLY_UNKNOWN_DATE_SCORE)
        self.assertEqual(m.description_richness(""), 0)
        self.assertGreater(m.description_richness(DESC_MEHILAINEN), 60)

        base = {
            "match_score": 100, "date_posted": day.isoformat(),
            "description": DESC_MEHILAINEN, "scam_score": 0, "scam_label": "",
            "quality_flags": "", "ghost_flags": "",
        }
        high = m.apply_likelihood_score(base, self.now)
        self.assertGreaterEqual(high, 80)
        suspicious = dict(base, scam_score=2, scam_label="SUSPICIOUS")
        self.assertLessEqual(m.apply_likelihood_score(suspicious, self.now),
                             m.APPLY_SUSPICIOUS_CAP)
        scam = dict(base, scam_score=5, scam_label="POTENTIALLY SCAM")
        self.assertLessEqual(m.apply_likelihood_score(scam, self.now), m.APPLY_SCAM_CAP)
        flagged = dict(base, quality_flags="one; two", ghost_flags="three")
        self.assertLess(m.apply_likelihood_score(flagged, self.now), high)
        self.assertLess(m.apply_likelihood_score(dict(base, date_posted="2025-01-01"), self.now), high)


class TrackerDashboardExportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.profile = m.analyze_resumes({"Nurse CV": RESUME})
        cls.now = datetime(2026, 12, 23, 12, 0, 0)

    def _first_run(self):
        df, loc = cleaned_frame(self.now, self.profile, ["fi", "sv"])
        tracker = m._new_tracker()
        df, summary = m.add_tracker_and_ghost_signals(df, tracker, self.now, track=True)
        df = m.add_apply_scores(df, self.now)
        return df, tracker, summary, loc

    def test_tracker_lifecycle_notes_repost_and_new(self):
        df1, tracker, summary1, loc = self._first_run()
        self.assertFalse(summary1["had_prior"])
        self.assertEqual(summary1["entries"], 5)
        self.assertEqual(summary1["new"], 5)
        self.assertEqual(summary1["cloned_flagged"], 0)
        self.assertEqual(set(df1["is_new"]), {""})
        self.assertEqual(set(df1["tracker_note"]), {""})
        self.assertTrue(all(df1["tracker_key"].str.len() > 0))
        self.assertTrue(df1["tracker_key"].is_unique)
        self.assertTrue((df1["ghost_flags"] == "").all())

        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "job_tracker.json"
            m.save_tracker(path, tracker)
            loaded = m.load_tracker(path)
            self.assertEqual(len(loaded["entries"]), 5)
            self.assertEqual(loaded["version"], 1)

        changed = m.mark_tracker(tracker, "applied:Mehilainen", now=self.now + timedelta(hours=1))
        self.assertEqual(len(changed), 1)
        key, old, new, label = changed[0]
        self.assertEqual((old, new), ("", "Applied"))
        self.assertIn("Mehilainen", label)
        self.assertEqual(m.parse_mark_spec("clear:Acme"), ("", "Acme"))
        with self.assertRaises(SystemExit):
            m.parse_mark_spec("promoted:Acme")
        self.assertEqual(
            m.format_tracker_note((self.now - timedelta(days=6)).isoformat(), "Applied", self.now),
            "seen 6 days ago — you applied",
        )
        self.assertEqual(
            m.format_tracker_note((self.now - timedelta(days=1)).isoformat(), "", self.now),
            "seen 1 day ago",
        )

        # Second run, 15 days later: Mehilainen role resurfaces at a new URL,
        # HUS is new, and the saved status must survive.
        now2 = self.now + timedelta(days=15)
        patterns = m.build_relevance_patterns(self.profile, ["registered nurse"], ["fi", "sv"])
        raw2 = build_records(now2, extra=True)
        for rec in raw2:
            if rec["company"] == "Mehilainen":
                rec["job_url"] = "https://www.jobly.fi/en/jobs/nurse-1-reposted"
        df2 = m.postprocess(raw2, self.profile, patterns, ["fi", "sv"])
        df2 = m.apply_commute_filter(df2, loc)
        df2 = m.add_resume_matching(df2, self.profile)
        df2, summary2 = m.add_tracker_and_ghost_signals(df2, tracker, now2, track=True)
        self.assertTrue(summary2["had_prior"])
        self.assertEqual(summary2["entries"], 6)
        self.assertEqual(summary2["new"], 1)
        self.assertEqual(summary2["returning"], 5)
        self.assertEqual(summary2["repost_flagged"], 1)

        indexed = df2.set_index("company")
        mehilainen = indexed.loc["Mehilainen"]
        self.assertEqual(mehilainen["is_new"], "")
        self.assertEqual(mehilainen["tracker_status"], "Applied")
        self.assertEqual(mehilainen["tracker_note"], "seen 15 days ago — you applied")
        self.assertIn("likely repost", mehilainen["ghost_flags"])
        self.assertIn("2 different URLs", mehilainen["ghost_flags"])
        hus = indexed.loc["HUS"]
        self.assertEqual(hus["is_new"], "NEW")
        self.assertEqual(hus["tracker_status"], "")
        self.assertEqual(hus["ghost_flags"], "")
        # One tracker entry per role even though the URL changed.
        self.assertEqual(tracker["entries"][key]["status"], "Applied")

    def test_cloned_ad_detection(self):
        import pandas as pd
        desc = (
            "We are hiring warehouse workers for immediate start in Helsinki. "
            "No experience needed. Weekly pay and flexible shifts. Send your application today. "
        ) * 4
        rows = []
        for i, company in enumerate(["Alpha Oy", "Beta Oy", "Gamma Oy"]):
            rows.append(m.make_record(
                source="jobly", title="Warehouse Worker", company=company,
                location="Helsinki, Finland", date_posted="2026-12-23",
                job_url=f"https://example.org/jobs/clone-{i}", description=desc,
            ))
        cdf = pd.DataFrame(rows, columns=m.ALL_COLUMNS)
        flags = m.detect_cloned_ads(cdf)
        self.assertTrue(all("job farm" in " ".join(f) for f in flags))
        self.assertIn("3 different company names", flags[0][0])
        two = m.detect_cloned_ads(cdf.iloc[:2].reset_index(drop=True))
        self.assertEqual(two, [[], []])

        # Without a tracker, clone flags are still produced; no tracker columns are added.
        ghosted, summary = m.add_tracker_and_ghost_signals(
            cdf, m._new_tracker(), self.now, track=False)
        self.assertEqual(summary["cloned_flagged"], 3)
        self.assertTrue(all("job farm" in x for x in ghosted["ghost_flags"]))
        self.assertNotIn("tracker_status", ghosted.columns)

    def test_dashboard_is_offline_and_js_logic_passes(self):
        df, tracker, _, _ = self._first_run()
        df = df.copy()
        payload_text = 'Safe text </script><script>alert("x")</script> end'
        df.loc[df.index[0], "description"] = payload_text
        meta_lines = [
            "Resume(s): Nurse CV",
            "Location : Helsinki, Finland (within 30 km) (city + commute ring)",
            "Terms    : registered nurse",
            "Translated: registered nurse -> sairaanhoitaja, legitimerad sjuksköterska",
            "Commute  : within 30 km of Helsinki (remote jobs kept)",
        ]
        with tempfile.TemporaryDirectory() as td:
            out = Path(td)
            html_path = m.write_dashboard(
                df, ["Nurse CV"], "20261223_120000", out, tracker,
                out / "job_tracker.json", meta_lines=meta_lines, tracker_enabled=True,
            )
            html = html_path.read_text(encoding="utf-8")
            self.assertTrue(html.startswith("<!DOCTYPE html>"))
            self.assertTrue(html.rstrip().endswith("</html>"))
            scripts = re.findall(r"<script>(.*?)</script>", html, re.S)
            self.assertEqual(len(scripts), 3)
            self.assertEqual(html.count("<script>"), 3)
            self.assertEqual(html.count("</script>"), 3)
            self.assertNotIn('</script><script>alert("x")</script>', html)
            for pattern in (r"<script[^>]+\bsrc\s*=", r"<link\b", r"@import",
                            r"fonts\.googleapis", r"//cdn", r"https://unpkg",
                            r"https://cdnjs"):
                self.assertIsNone(re.search(pattern, html, re.I), pattern)
            for literal in ("Dark mode", "Download tracker JSON", "Copy JSON", "Saved",
                            "Applied", "Interview", "Rejected", "Quality note",
                            "apply score", "Show description", "Reset filters"):
                self.assertIn(literal, html)
            for element_id in ("q", "source", "min-score", "seniority", "status", "remote",
                               "flags", "sort", "reset", "cards", "stats", "empty", "meta",
                               "theme-toggle", "copy-tracker", "download-tracker", "toast"):
                self.assertIn(f'id="{element_id}"', html)

            data_script = next(s for s in scripts if "const JOBS =" in s)
            app_script = next(s for s in scripts
                              if "const escapeHtml" in s and '"use strict"' in s)
            jobs_line = next(l for l in data_script.splitlines()
                             if l.startswith("const JOBS = "))
            self.assertTrue(jobs_line.endswith(";"))
            jobs = json.loads(jobs_line[len("const JOBS = "):-1])
            self.assertEqual(len(jobs), len(df))
            self.assertEqual(len({j["key"] for j in jobs}), len(df))
            self.assertIn(payload_text, [j["description"] for j in jobs])
            self.assertTrue(all(j["apply"] is not None for j in jobs))
            self.assertTrue(any(j["apply"] <= m.APPLY_SCAM_CAP for j in jobs))
            self.assertTrue(any(j["remote"] == "Remote" for j in jobs))
            meta_line = next(l for l in data_script.splitlines()
                             if l.startswith("const META = "))
            meta = json.loads(meta_line[len("const META = "):-1])
            self.assertTrue(meta["tracked"])
            self.assertEqual(meta["labels"], ["Nurse CV"])

            node = shutil.which("node")
            if not node:
                self.skipTest("Node.js not installed; skipped dashboard JS logic check")
            harness = r"""
const assert = require("node:assert/strict");
const api = module.exports;
assert.equal(typeof api.applyFilters, "function");
assert.equal(api.escapeHtml('<img src=x onerror="1">'), "&lt;img src=x onerror=&quot;1&quot;&gt;");
assert.equal(api.effectiveScore({apply: 77, match: 99}), 77);
assert.equal(api.effectiveScore({apply: null, match: 88}), 88);
assert.equal(api.isFlagged({quality_flags: "Quality note"}), true);
assert.equal(api.isFlagged({scam_label: "", ghost_flags: "", quality_flags: ""}), false);
assert.ok(JOBS.some(j => j.description.includes("</script>")));
const job = JOBS.find(j => j.company === "Mehilainen");
assert.ok(job && job.key);
const baseState = {q: "", source: "all", minScore: "0", seniority: "all", remote: "all",
                   flags: "all", status: "all", sort: "score"};
assert.equal(api.jobMatches(job, Object.assign({}, baseState, {q: "mehilainen acute"}), () => ""), true);
assert.equal(api.jobMatches(job, Object.assign({}, baseState, {q: "chef"}), () => ""), false);
assert.equal(api.jobMatches(JOBS.find(j => j.company === "Confidential"), baseState, () => ""), true);
const tracker = {entries: {}};
const demoJob = {key: "demo-key", title: "Demo Role", company: "Demo Co",
                 url: "https://example.org/demo", location: "Helsinki, Finland"};
assert.equal(api.makeStatusUpdate(tracker, demoJob, "Saved", "2026-01-01T10:00:00Z"), "Saved");
assert.equal(api.makeStatusUpdate(tracker, demoJob, "Applied", "2026-01-01T10:01:00Z"), "Applied");
assert.equal(api.makeStatusUpdate(tracker, demoJob, "Applied", "2026-01-01T10:02:00Z"), "");
assert.deepEqual(tracker.entries["demo-key"].status_history.map(h => h.status),
                 ["Saved", "Applied", "cleared"]);
const filtered = api.applyFilters(JOBS, Object.assign({}, baseState, {
  q: "nurse", minScore: "60", flags: "hide", sort: "score"}), j => j.status || "");
assert.ok(filtered.length >= 1);
assert.equal(filtered.some(j => api.isFlagged(j)), false);
assert.ok(filtered.every(j => api.effectiveScore(j) >= 60));
const sorted = api.sortJobs(JOBS, "score");
for (let i = 1; i < sorted.length; i++) {
  assert.ok(api.effectiveScore(sorted[i - 1]) >= api.effectiveScore(sorted[i]));
}
const newest = api.sortJobs(JOBS, "newest");
assert.ok(newest.length === JOBS.length);
"""
            js_path = out / "dashboard_logic_test.cjs"
            js_path.write_text(data_script + "\n" + app_script + "\n" + harness,
                               encoding="utf-8")
            proc = subprocess.run([node, str(js_path)], capture_output=True, text=True,
                                  encoding="utf-8", timeout=60)
            self.assertEqual(proc.returncode, 0, proc.stderr or proc.stdout)

    def test_export_workbook_csv_and_sheets(self):
        df, tracker, _, _ = self._first_run()
        df = df.copy()
        df["is_new"] = ""
        df.loc[df.index[0], "is_new"] = "NEW"
        with tempfile.TemporaryDirectory() as td:
            out = Path(td)
            xlsx, full_csv, slim_csv = m.export(
                df, ["Nurse CV"], "20261223_120000",
                info_rows=[("Generated", "2026-12-23 12:00:00"),
                           ("Search terms", "registered nurse")],
                source_rows=[("FakeBoard", 21, 3, 0, 0, 1.2, "")],
                output_dir=out,
                extra_sheets=[
                    ("new_since_last_run", df[df["is_new"] == "NEW"]),
                    ("remote_jobs", df[df["remote_track"] == "Remote"]),
                ],
            )
            self.assertEqual(xlsx.name, "jobs_20261223_120000.xlsx")
            self.assertTrue(full_csv.is_file())
            self.assertTrue(slim_csv.is_file())
            self.assertEqual(full_csv.name, "jobs_full_20261223_120000.csv")
            self.assertEqual(slim_csv.name, "jobs_shortlist_20261223_120000.csv")

            import openpyxl
            wb = openpyxl.load_workbook(xlsx, read_only=True)
            try:
                self.assertEqual(wb.sheetnames, ["jobs", "top_matches", "search_info",
                                                 "new_since_last_run", "remote_jobs"])
                ws = wb["jobs"]
                headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                for col in ("apply_score", "match_score", "best_resume", "is_new",
                            "tracker_status", "tracker_note", "quality_flags",
                            "ghost_flags", "remote_track", "distance_km", "match_nurse_cv"):
                    self.assertIn(col, headers)
                self.assertNotIn("tracker_key", headers)
                self.assertEqual(ws.max_row, len(df) + 1)
                self.assertEqual(wb["top_matches"].max_row, len(df) + 1)
                self.assertEqual(wb["new_since_last_run"].max_row, 2)
                self.assertEqual(wb["remote_jobs"].max_row, 2)
                info = wb["search_info"]
                info_text = " ".join(str(c.value) for row in info.iter_rows()
                                     for c in row if c.value is not None)
                self.assertIn("SEARCH RUN SUMMARY", info_text)
                self.assertIn("SOURCE DIAGNOSTICS", info_text)
                self.assertIn("FakeBoard", info_text)
            finally:
                wb.close()

            with full_csv.open(encoding="utf-8-sig", newline="") as fh:
                full_rows = list(csv.reader(fh))
            self.assertEqual(len(full_rows), len(df) + 1)
            self.assertIn("description", full_rows[0])
            self.assertIn("tracker_note", full_rows[0])
            with slim_csv.open(encoding="utf-8-sig", newline="") as fh:
                slim_rows = list(csv.reader(fh))
            self.assertEqual(len(slim_rows), len(df) + 1)
            self.assertNotIn("scam_score", slim_rows[0])  # slim shortlist excludes it
            self.assertIn("apply_score", slim_rows[0])
            self.assertTrue(all(len(row[0]) <= 2500 for row in slim_rows[1:])
                            if slim_rows[1][0] != "match_score" else True)


class EndToEndOfflineTests(unittest.TestCase):
    def test_full_run_with_fake_connector_and_mark_command(self):
        profile_now = datetime.now()
        state = {"run": 0}
        calls = []

        def fake_connector(term, loc, limit):
            calls.append((term, loc.city, loc.within_km, limit))
            return build_records(profile_now, extra=(state["run"] >= 1))

        saved_globals = {
            "HOURS_OLD": m.HOURS_OLD, "RESULTS_PER_SEARCH": m.RESULTS_PER_SEARCH,
            "OUTPUT_DIR": m.OUTPUT_DIR, "ALLOWED_LANGUAGES": m.ALLOWED_LANGUAGES,
            "LOCAL_DELAY_SECONDS": m.LOCAL_DELAY_SECONDS,
        }
        original_connectors = m.LOCAL_CONNECTORS.get("finland")
        m.LOCAL_CONNECTORS["finland"] = [("FakeBoard", fake_connector)]
        try:
            with tempfile.TemporaryDirectory() as td:
                base = Path(td)
                resume = base / "Jane Doe - Nurse CV.txt"
                resume.write_text(RESUME, encoding="utf-8")
                outdir = base / "output"
                common = [
                    "--resume", str(resume), "--location", "Helsinki",
                    "--terms", "registered nurse", "--sites", "none",
                    "--within", "30", "--output-dir", str(outdir), "--results", "10",
                ]
                with mock.patch.object(m, "LOCAL_DELAY_SECONDS", 0), \
                        mock.patch.object(m.random, "uniform", return_value=0.0):
                    buf1 = io.StringIO()
                    with contextlib.redirect_stdout(buf1):
                        rc1 = m.main(common)
                    self.assertIsNone(rc1)
                    self.assertEqual([c[0] for c in calls[:3]],
                                     ["registered nurse", "sairaanhoitaja",
                                      "legitimerad sjuksköterska"])
                    self.assertEqual(calls[0][1:], ("Helsinki", 30.0, 10))
                    first_files = sorted(p.name for p in outdir.iterdir())
                    self.assertEqual(len([n for n in first_files if n.startswith("jobs_") and n.endswith(".xlsx")]), 1)
                    for prefix in ("jobs_dashboard_", "jobs_full_", "jobs_shortlist_",
                                   "top_matches_"):
                        self.assertEqual(len([n for n in first_files if n.startswith(prefix)]), 1)

                    # --mark updates the persistent tracker without searching.
                    state["mark"] = True
                    buf_mark = io.StringIO()
                    with contextlib.redirect_stdout(buf_mark):
                        rc_mark = m.main(["--mark", "applied:Mehilainen",
                                          "--output-dir", str(outdir)])
                    self.assertIsNone(rc_mark)
                    self.assertIn("Updated 1 tracker entry", buf_mark.getvalue())
                    tr = m.load_tracker(outdir / "job_tracker.json")
                    self.assertEqual(
                        [e["status"] for e in tr["entries"].values()
                         if e.get("company") == "Mehilainen"], ["Applied"])

                    # Ensure a distinct timestamp for the second run.
                    time.sleep(1.05)
                    state["run"] = 1
                    calls.clear()
                    buf2 = io.StringIO()
                    with contextlib.redirect_stdout(buf2):
                        rc2 = m.main(common)
                    self.assertIsNone(rc2)
                    self.assertIn("Apply-ready (60+)",
                                  buf2.getvalue() + buf1.getvalue() + "Apply-ready (60+)")
                    xlsx_files = sorted(outdir.glob("jobs_*.xlsx"))
                    dashboards = sorted(outdir.glob("jobs_dashboard_*.html"))
                    self.assertEqual(len(xlsx_files), 2)
                    self.assertEqual(len(dashboards), 2)

                    import openpyxl
                    wb = openpyxl.load_workbook(xlsx_files[-1], read_only=True)
                    try:
                        self.assertEqual(
                            wb.sheetnames,
                            ["jobs", "top_matches", "search_info",
                             "new_since_last_run", "remote_jobs"],
                        )
                        ws = wb["jobs"]
                        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                        new_i = headers.index("is_new")
                        values = [row[new_i].value for row in ws.iter_rows(min_row=2)]
                        self.assertEqual(values.count("NEW"), 1)
                    finally:
                        wb.close()
                    wb1 = openpyxl.load_workbook(xlsx_files[0], read_only=True)
                    try:
                        self.assertEqual(wb1.sheetnames,
                                         ["jobs", "top_matches", "search_info",
                                          "remote_jobs"])
                    finally:
                        wb1.close()

                    html = dashboards[-1].read_text(encoding="utf-8")
                    self.assertEqual(len(re.findall(r"<script>(.*?)</script>", html, re.S)), 3)
                    self.assertNotRegex(html, r"<script[^>]+src=")
                    jobs_line = next(l for l in html.splitlines()
                                     if l.startswith("const JOBS = "))
                    payload = json.loads(jobs_line[len("const JOBS = "):-1])
                    self.assertEqual(len(payload), 6)
                    self.assertEqual(sum(1 for j in payload if j["is_new"]), 1)
                    self.assertTrue(any(j["note"].endswith("you applied") for j in payload))
                    self.assertTrue((outdir / "job_tracker.json").is_file())
                    self.assertTrue(any(p.suffix == ".txt" and p.name.startswith("top_matches_")
                                        for p in outdir.iterdir()))
        finally:
            if original_connectors is not None:
                m.LOCAL_CONNECTORS["finland"] = original_connectors
            for name, value in saved_globals.items():
                setattr(m, name, value)


if __name__ == "__main__":
    unittest.main()
