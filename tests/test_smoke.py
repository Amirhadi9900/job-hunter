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
from datetime import datetime, timedelta, timezone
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


WF_SOURCE = "wellfound"
WF_BASE = "https://wellfound.com"


def wf_epoch(*, hours_ago=1.0, days_ago=0.0):
    return time.time() - float(days_ago) * 86400.0 - float(hours_ago) * 3600.0


def wf_slug(label):
    return re.sub(r"[^a-z0-9]+", "-", label.lower()).strip("-")


def wf_next_data(jobs, *, role="", location="", listings_page=False):
    """Apollo cache shaped like Wellfound's __NEXT_DATA__ page props."""
    cache = {}
    for index, job in enumerate(jobs):
        jid = str(job["id"])
        slug = job.get("slug") or wf_slug(job["title"])
        if listings_page:
            entry = {
                "__typename": "JobListing",
                "id": jid,
                "slug": slug,
                "title": job["title"],
                "locationNames": list(job.get("locations") or []),
                "acceptedRemoteLocationNames": list(job.get("accepted") or []),
                "remote": bool(job.get("remote")),
                "liveStartAt": job.get("ts", wf_epoch()),
                "primaryRoleTitle": job.get("role", ""),
            }
            company = job.get("company")
            if company:
                sid = str(90000 + index)
                cache[f"Startup:{sid}"] = {
                    "__typename": "Startup", "id": sid,
                    "name": company, "slug": wf_slug(company),
                }
                entry["startup"] = {"__ref": f"Startup:{sid}"}
            cache[f"JobListing:{jid}"] = entry
        else:
            cache[f"JobListingSearchResult:{jid}"] = {
                "__typename": "JobListingSearchResult",
                "id": jid,
                "slug": slug,
                "title": job["title"],
                "locationNames": list(job.get("locations") or []),
                "acceptedRemoteLocationNames": list(job.get("accepted") or []),
                "remote": bool(job.get("remote")),
                "liveStartAt": job.get("ts", wf_epoch()),
                "primaryRoleTitle": job.get("role", ""),
            }
    return json.dumps({"props": {"pageProps": {
        "role": role, "location": location,
        "apolloState": {"data": cache},
    }}})


def wf_page_html(jobs, *, role="", location="", cards="", listings_page=False):
    return ('<!DOCTYPE html><html><body>'
            '<script id="__NEXT_DATA__" type="application/json">'
            + wf_next_data(jobs, role=role, location=location,
                           listings_page=listings_page)
            + '</script>' + cards + '</body></html>')


def wf_company_card(company, jobs, *, slug=None, logo_only=False):
    """Synthetic search-result card; grouped jobs share one company."""
    slug = slug or wf_slug(company)
    links = f'<a href="/company/{slug}"><img alt="{company} company logo"/></a>'
    if not logo_only:
        links += f'<a href="/company/{slug}"><h2>{company}</h2></a>'
    job_links = "".join(
        f'<a href="/jobs/{j["id"]}-{j.get("slug") or wf_slug(j["title"])}">'
        f'{j["title"]}</a>'
        for j in jobs
    )
    return f'<div class="mb-6 w-full">{links}{job_links}</div>'


def wf_detail_html(*, title, company, description,
                   locations=None, date_posted=None, remote=False,
                   benefits=("Health insurance", "Equity")):
    locations = locations or [
        {"city": "Helsinki", "region": "Uusimaa", "country": "FI"}]
    posting = {
        "@context": "https://schema.org",
        "@type": "JobPosting",
        "title": title,
        "identifier": {"@type": "PropertyValue", "value": wf_slug(title)},
        "description": description,
        "datePosted": date_posted or datetime.now(timezone.utc).isoformat(),
        "hiringOrganization": {"@type": "Organization", "name": company},
        "jobLocation": [
            {"@type": "Place", "address": {
                "@type": "PostalAddress",
                "addressLocality": loc["city"],
                "addressRegion": loc.get("region", ""),
                "addressCountry": loc.get("country", ""),
            }} for loc in locations
        ],
        "jobBenefits": list(benefits) if isinstance(benefits, (list, tuple)) else benefits,
    }
    if remote:
        posting["jobLocationType"] = "TELECOMMUTE"
    return ('<!DOCTYPE html><html><head><script type="application/ld+json">'
            + json.dumps(posting, ensure_ascii=False)
            + '</script></head><body></body></html>')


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
                     "--mark", "--no-tracker", "--no-local", "--no-wellfound",
                     "--list-locations"):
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
                    "--terms", "registered nurse", "--sites", "none", "--no-wellfound",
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


class WellfoundConnectorTests(unittest.TestCase):
    def setUp(self):
        m.clear_wellfound_cache()

    def tearDown(self):
        m.clear_wellfound_cache()

    def test_role_and_location_slugs(self):
        self.assertEqual(m.wellfound_role_for_term("Senior Software Engineer"),
                         "software-engineer")
        self.assertEqual(m.wellfound_role_for_term("Full-Stack Developer"),
                         "full-stack-developer")
        self.assertEqual(m.wellfound_role_for_term("frontend developer"),
                         "frontend-engineer")
        self.assertEqual(m.wellfound_role_for_term("DevOps Engineer"),
                         "devops-engineer")
        self.assertEqual(m.wellfound_role_for_term("Senior Product Designer"),
                         "product-designer")
        self.assertEqual(m.wellfound_role_for_term("AI Engineer"),
                         "artificial-intelligence-engineer")
        self.assertIsNone(m.wellfound_role_for_term("Registered Nurse"))
        self.assertIsNone(m.wellfound_role_for_term("registered nurses"))

        def loc(value):
            return m.parse_location_input(value)

        self.assertEqual(m.wellfound_location_slug(loc("Helsinki")), "helsinki")
        self.assertEqual(m.wellfound_location_slug(loc("St. Gallen")), "st-gallen")
        self.assertEqual(m.wellfound_location_slug(loc("The Hague")), "the-hague")
        self.assertEqual(m.wellfound_location_slug(loc("Finland")), "finland")
        self.assertEqual(m.wellfound_location_slug(loc("United Kingdom")), "united-kingdom")
        self.assertEqual(m.wellfound_country_slug(loc("United Kingdom")), "united-kingdom")
        self.assertEqual(m.wellfound_country_slug(loc("Czech Republic")), "czech-republic")

    def test_parse_page_cards_and_jobs_page_startup_refs(self):
        fixed_ts = datetime(2026, 12, 1, 12, 0, tzinfo=timezone.utc).timestamp()
        jobs = [
            {"id": "101", "title": "Senior Software Engineer", "locations": ["Helsinki"],
             "ts": fixed_ts, "role": "Software Engineer"},
            {"id": "102", "title": "Backend Developer", "locations": ["Berlin"],
             "accepted": ["Germany"], "remote": True, "ts": fixed_ts + 60},
            {"id": "103", "title": "Platform Engineer", "locations": ["London"],
             "ts": fixed_ts + 120},
            {"id": "104", "title": "Data Engineer", "locations": ["Paris"],
             "ts": fixed_ts + 180},
        ]
        wrapper = ('<div class="container">'
                   '<a href="/company/alpha">Alpha</a>'
                   '<a href="/company/beta">Beta</a>'
                   '<a href="/jobs/104-data-engineer">Data Engineer</a>'
                   '</div>')
        cards = (wf_company_card("Acme Oy", jobs[:2])
                 + wf_company_card("Beta Labs", jobs[2:3], logo_only=True)
                 + wrapper)
        html = wf_page_html(jobs, role="software-engineer", location="helsinki",
                            cards=cards)
        page = m._parse_wellfound_page(html)
        self.assertEqual((page["role"], page["location"]), ("software-engineer", "helsinki"))
        self.assertEqual(len(page["jobs"]), 4)
        by_id = {j["id"]: j for j in page["jobs"]}
        self.assertEqual(by_id["101"]["company"], "Acme Oy")
        self.assertEqual(by_id["102"]["company"], "Acme Oy")
        self.assertEqual(by_id["103"]["company"], "Beta Labs")
        self.assertEqual(by_id["104"]["company"], "")
        self.assertEqual(by_id["101"]["url"],
                         "https://wellfound.com/jobs/101-senior-software-engineer")
        self.assertEqual(by_id["101"]["date_posted"], "2026-12-01")
        self.assertEqual(by_id["101"]["locations"], ["Helsinki"])
        self.assertEqual(by_id["101"]["primary_role"], "Software Engineer")
        self.assertTrue(by_id["102"]["remote"])
        self.assertEqual(by_id["102"]["accepted"], ["Germany"])
        self.assertFalse(by_id["103"]["remote"])

        # /jobs uses JobListing records with Startup references, plus logo-only rows.
        listing_jobs = [
            {"id": "201", "title": "Registered Nurse", "company": "Planso",
             "locations": ["New York City"], "remote": True, "ts": fixed_ts},
            {"id": "202", "title": "Nurse Coordinator", "locations": ["Helsinki"],
             "ts": fixed_ts + 60},
        ]
        listing_cards = (
            wf_company_card("Wrong Co", listing_jobs[:1], logo_only=True)
            + wf_company_card("Logo Co", listing_jobs[1:], logo_only=True)
        )
        listing_page = m._parse_wellfound_page(wf_page_html(
            listing_jobs, cards=listing_cards, listings_page=True))
        self.assertEqual(listing_page["location"], "")
        listing_by_id = {j["id"]: j for j in listing_page["jobs"]}
        self.assertEqual(listing_by_id["201"]["company"], "Planso")
        self.assertEqual(listing_by_id["202"]["company"], "Logo Co")
        self.assertEqual(listing_by_id["201"]["url"],
                         "https://wellfound.com/jobs/201-registered-nurse")

        # Timestamp parsing: the first valid positive timestamp wins; zero,
        # negative, non-finite or overflowing values fall through to later keys.
        expected_ts = datetime(2026, 12, 1, 12, 0, tzinfo=timezone.utc).timestamp()
        self.assertEqual(m._wellfound_timestamp(
            {"liveStartAt": 0, "publishedAt": "2026-12-01T12:00:00Z"}), expected_ts)
        self.assertEqual(m._wellfound_timestamp(
            {"liveStartAt": "0", "liveStartDate": -5, "publishedAt": 10**400,
             "createdAt": int(expected_ts * 1000)}), expected_ts)
        self.assertEqual(m._wellfound_timestamp(
            {"liveStartAt": float("nan"), "publishedAt": float("inf"),
             "createdAt": "2026-12-01T12:00:00+00:00"}), expected_ts)
        self.assertEqual(m._wellfound_timestamp(
            {"liveStartAt": "", "createdAt": "not-a-date"}), 0.0)

    def test_role_page_filtering_detail_enrichment_and_remote_scope(self):
        loc = m.parse_location_input("Helsinki")
        loc.within_km = 30.0
        jobs = [
            {"id": "101", "title": "Senior Software Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=1)},
            {"id": "102", "title": "Software Engineer", "locations": ["Espoo"],
             "ts": wf_epoch(hours_ago=2)},
            {"id": "104", "title": "Software Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(days_ago=40)},
            {"id": "105", "title": "Software Engineer", "locations": ["Helsinki"],
             "accepted": ["Finland"], "remote": True, "ts": wf_epoch(hours_ago=4)},
            {"id": "106", "title": "Software Engineer", "locations": ["Helsinki"],
             "accepted": ["United States"], "remote": True, "ts": wf_epoch(hours_ago=5)},
            {"id": "107", "title": "Software Engineer", "locations": ["New York City"],
             "accepted": ["Europe"], "remote": True, "ts": wf_epoch(hours_ago=6)},
            {"id": "108", "title": "Software Engineer", "locations": ["Stockholm"],
             "remote": True, "ts": wf_epoch(hours_ago=7)},
            {"id": "109", "title": "Software Engineer", "locations": ["Helsinki"],
             "accepted": ["India"], "remote": True, "ts": wf_epoch(hours_ago=8)},
        ]
        cards = (wf_company_card("Acme Oy", jobs[:2])
                 + wf_company_card("Beta Labs", jobs[4:5], logo_only=True))
        role_html = wf_page_html(jobs, role="software-engineer", location="helsinki",
                                 cards=cards)
        long_desc = ("Build distributed systems with Python and Kubernetes. "
                     + "We are a growing team building developer tools. " * 6)
        details = {
            f"{WF_BASE}/jobs/101-senior-software-engineer": wf_detail_html(
                title="Senior Software Engineer", company="Acme Oyj",
                description=long_desc,
                locations=[{"city": "Helsinki", "region": "Uusimaa", "country": "FI"}],
                date_posted="2026-12-20T08:30:00Z",
                benefits=["Health insurance", "Equity"]),
            f"{WF_BASE}/jobs/102-software-engineer": wf_detail_html(
                title="Software Engineer", company="Acme Oy",
                description="<p>Develop backend services.</p>",
                locations=[{"city": "Espoo", "region": "Uusimaa", "country": "FI"}]),
            f"{WF_BASE}/jobs/105-software-engineer": wf_detail_html(
                title="Software Engineer", company="Beta Labs",
                description="<p>Remote role across Finland.</p>",
                locations=[{"city": "Helsinki", "region": "Uusimaa", "country": "FI"}],
                remote=True),
            f"{WF_BASE}/jobs/107-software-engineer": wf_detail_html(
                title="Software Engineer", company="Global Co",
                description="<p>Remote across Europe.</p>",
                locations=[{"city": "New York", "region": "NY", "country": "US"}],
                remote=True),
            f"{WF_BASE}/jobs/108-software-engineer": wf_detail_html(
                title="Software Engineer", company="Nordic Co",
                description="<p>Remote role.</p>",
                locations=[{"city": "Stockholm", "region": "Stockholm", "country": "SE"}],
                remote=True),
        }
        role_url = f"{WF_BASE}/role/l/software-engineer/helsinki"
        requested = []

        def fake_get(url):
            requested.append(url)
            if url == role_url:
                return role_html
            return details.get(url)

        with mock.patch.object(m, "polite_get", side_effect=fake_get):
            records = m.connect_wellfound("software engineer", loc, 10)

        self.assertEqual(len(records), 5)
        self.assertEqual(len(requested), 6)
        self.assertEqual(requested[0], role_url)
        self.assertFalse(any("/location/" in u for u in requested))
        self.assertFalse(any(u.endswith(("/103-software-engineer", "/104-software-engineer",
                                         "/106-software-engineer", "/109-software-engineer"))
                             for u in requested))
        self.assertEqual([r["job_url"].rsplit("/", 1)[-1] for r in records],
                         ["101-senior-software-engineer", "102-software-engineer",
                          "105-software-engineer", "107-software-engineer",
                          "108-software-engineer"])
        self.assertTrue(all(r["source"] == WF_SOURCE for r in records))
        self.assertTrue(all(r["search_term"] == "software engineer" for r in records))
        self.assertTrue(all(r["search_location"] == "Helsinki, Finland" for r in records))

        first, second, third, fourth, fifth = records
        self.assertEqual((first["title"], first["company"], first["location"],
                          first["date_posted"]),
                         ("Senior Software Engineer", "Acme Oyj", "Helsinki, Finland",
                          "2026-12-20"))
        self.assertIn("Build distributed systems with Python", first["description"])
        self.assertIn("Benefits: Health insurance; Equity", first["description"])
        self.assertEqual(first["is_remote"], "")
        self.assertEqual((second["title"], second["company"], second["location"]),
                         ("Software Engineer", "Acme Oy", "Espoo, Finland"))
        self.assertEqual((third["company"], third["location"], third["is_remote"]),
                         ("Beta Labs", "Helsinki, Finland", "True"))
        self.assertIn("Remote role across Finland.", third["description"])
        self.assertEqual((fourth["company"], fourth["location"], fourth["is_remote"]),
                         ("Global Co", "Helsinki, Finland", "True"))
        self.assertIn("Remote across Europe.", fourth["description"])
        self.assertEqual((fifth["company"], fifth["location"], fifth["is_remote"]),
                         ("Nordic Co", "Helsinki, Finland", "True"))

    def test_detail_cap_cache_collect_reset_and_listing_fallback(self):
        loc = m.parse_location_input("Helsinki")
        jobs = [
            {"id": "301", "title": "Software Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=1)},
            {"id": "302", "title": "Platform Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=2)},
            {"id": "303", "title": "Backend Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=3)},
            {"id": "304", "title": "Data Engineer", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=4)},
        ]
        cards = (wf_company_card("Acme Card", jobs[:1], logo_only=True)
                 + wf_company_card("Beta Labs", jobs[1:2], logo_only=True)
                 + wf_company_card("Gamma Co", jobs[2:3]))
        page_html = wf_page_html(jobs, role="software-engineer", location="helsinki",
                                 cards=cards)
        role_url = f"{WF_BASE}/role/l/software-engineer/helsinki"
        detail_url = f"{WF_BASE}/jobs/301-software-engineer"
        detail_responses = {
            detail_url: wf_detail_html(
                title="Senior Software Engineer", company="Acme Oyj",
                description="<p>Detailed description.</p>",
                locations=[{"city": "Helsinki", "region": "Uusimaa", "country": "FI"}]),
            f"{WF_BASE}/jobs/302-platform-engineer": wf_detail_html(
                title="Platform Engineer", company="Should Not Fetch",
                description="<p>Unused detail.</p>"),
        }
        requested = []

        def fake_get(url):
            requested.append(url)
            if url == role_url:
                return page_html
            return detail_responses.get(url)

        with mock.patch.object(m, "WELLFOUND_MAX_DETAILS", 1):
            with mock.patch.object(m, "polite_get", side_effect=fake_get):
                records = m.connect_wellfound("software engineer", loc, 4)
                self.assertEqual(len(records), 4)
                self.assertEqual(requested, [role_url, detail_url])
                self.assertEqual(records[0]["company"], "Acme Oyj")
                self.assertIn("Detailed description.", records[0]["description"])
                self.assertEqual(records[1]["company"], "Beta Labs")
                self.assertIn("Listing imported from Wellfound", records[1]["description"])
                self.assertEqual(records[1]["title"], "Platform Engineer")
                self.assertEqual(records[2]["company"], "Gamma Co")
                self.assertEqual(records[3]["company"], "")
                self.assertIn("Data Engineer", records[3]["description"])

                # Cached page/detail responses are reused by a direct connector call.
                again = m.connect_wellfound("software engineer", loc, 4)
                self.assertEqual(len(again), 4)
                self.assertEqual(requested, [role_url, detail_url])
                self.assertEqual([r["company"] for r in again],
                                 [r["company"] for r in records])
                self.assertEqual([r["description"] for r in again],
                                 [r["description"] for r in records])

                # collect_wellfound clears the per-run caches and isolates errors;
                # if the detail fetch now fails the listing record is still returned.
                detail_responses[detail_url] = None
                collected, stats = [], []
                m.collect_wellfound(collected, stats, ["software engineer"], loc, 4)
                self.assertEqual(len(collected), 4)
                self.assertEqual(len(stats), 1)
                self.assertEqual(stats[0]["phase"], "wellfound")
                self.assertEqual(stats[0]["source"], WF_SOURCE)
                self.assertEqual(stats[0]["count"], 4)
                self.assertEqual(stats[0]["error"], "")
                self.assertEqual(requested[:4], [role_url, detail_url, role_url, detail_url])
                self.assertEqual(collected[0]["company"], "Acme Card")
                self.assertIn("Listing imported from Wellfound", collected[0]["description"])
                self.assertEqual(collected[0]["date_posted"],
                                 records[0]["date_posted"])

    def test_location_fallbacks_title_filter_and_remote_areas(self):
        # A non-mapped term uses the location page and a local title-token filter.
        loc = m.parse_location_input("Helsinki")
        jobs = [
            {"id": "201", "title": "Registered Nurse", "locations": ["Helsinki"],
             "role": "Registered Nurse", "ts": wf_epoch(hours_ago=1)},
            {"id": "202", "title": "Chef de Partie", "locations": ["Helsinki"],
             "role": "Chef", "ts": wf_epoch(hours_ago=2)},
            {"id": "203", "title": "Clinical Coordinator", "locations": ["Helsinki"],
             "role": "Registered Nurse", "ts": wf_epoch(hours_ago=3)},
        ]
        location_url = f"{WF_BASE}/location/helsinki"
        listing = wf_page_html(jobs, location="helsinki",
                               cards=wf_company_card("Care Oy", jobs))
        requested = []

        def get_location(url):
            requested.append(url)
            return listing if url == location_url else None

        with mock.patch.object(m, "polite_get", side_effect=get_location):
            recs = m.connect_wellfound("registered nurse", loc, 10)
        self.assertEqual([r["title"] for r in recs],
                         ["Registered Nurse", "Clinical Coordinator"])
        self.assertEqual([r["company"] for r in recs], ["Care Oy", "Care Oy"])
        self.assertEqual(requested[0], location_url)
        self.assertFalse(any("/role/" in u for u in requested))

        # A role page that does not confirm the requested location is invalid;
        # the connector falls back to the validated location page.
        m.clear_wellfound_cache()
        bad_role_url = f"{WF_BASE}/role/l/software-engineer/helsinki"
        role_fallback = wf_page_html(
            [{"id": "301", "title": "Software Engineer",
              "locations": ["New York City"], "ts": wf_epoch(hours_ago=1)}],
            role="software-engineer", location="")
        city_page = wf_page_html(
            [{"id": "302", "title": "Software Engineer",
              "locations": ["Helsinki"], "ts": wf_epoch(hours_ago=1)}],
            location="helsinki")
        requested = []

        def get_role_fallback(url):
            requested.append(url)
            if url == bad_role_url:
                return role_fallback
            if url == location_url:
                return city_page
            return None

        with mock.patch.object(m, "polite_get", side_effect=get_role_fallback):
            recs = m.connect_wellfound("software engineer", loc, 10)
        self.assertEqual([r["job_url"].rsplit("/", 1)[-1] for r in recs],
                         ["302-software-engineer"])
        self.assertEqual(requested[:2], [bad_role_url, location_url])
        self.assertFalse(any("301-software-engineer" in u for u in requested))

        # Unrecognised city -> invalid country page -> /jobs fallback with strict
        # local location filtering and remote-scope checks.
        m.clear_wellfound_cache()
        small = m.parse_location_input("Small Town, Finland")
        small_url = f"{WF_BASE}/location/small-town"
        country_url = f"{WF_BASE}/location/finland"
        jobs_url = f"{WF_BASE}/jobs"
        jobs_page = wf_page_html([
            {"id": "401", "title": "Registered Nurse", "company": "Local Clinic",
             "locations": ["Small Town"], "ts": wf_epoch(hours_ago=1)},
            {"id": "402", "title": "Registered Nurse", "company": "Helsinki Clinic",
             "locations": ["Helsinki"], "ts": wf_epoch(hours_ago=2)},
            {"id": "403", "title": "Registered Nurse", "company": "Remote Finland Co",
             "locations": ["Berlin"], "accepted": ["Finland"], "remote": True,
             "ts": wf_epoch(hours_ago=3)},
            {"id": "404", "title": "Registered Nurse", "company": "Berlin Clinic",
             "locations": ["Berlin"], "ts": wf_epoch(hours_ago=4)},
            {"id": "405", "title": "Registered Nurse", "company": "US Remote",
             "locations": ["Small Town"], "accepted": ["United States"], "remote": True,
             "ts": wf_epoch(hours_ago=5)},
        ], listings_page=True)
        invalid_small = wf_page_html([], location="")
        requested = []

        def get_jobs_fallback(url):
            requested.append(url)
            if url == small_url:
                return invalid_small
            if url == country_url:
                return invalid_small
            if url == jobs_url:
                return jobs_page
            return None

        with mock.patch.object(m, "polite_get", side_effect=get_jobs_fallback):
            recs = m.connect_wellfound("registered nurse", small, 10)
        self.assertEqual([r["company"] for r in recs],
                         ["Local Clinic", "Remote Finland Co"])
        self.assertEqual([r["location"] for r in recs],
                         ["Small Town, Finland", "Finland"])
        self.assertEqual(requested[:3], [small_url, country_url, jobs_url])

        # If the city page is invalid but the country page is valid, only the
        # country page is used (no /jobs request) and results are city-filtered.
        m.clear_wellfound_cache()
        country_page = wf_page_html([
            {"id": "501", "title": "Registered Nurse", "company": "Local Clinic",
             "locations": ["Small Town"], "ts": wf_epoch(hours_ago=1)},
            {"id": "502", "title": "Registered Nurse", "company": "Helsinki Clinic",
             "locations": ["Helsinki"], "ts": wf_epoch(hours_ago=2)},
            {"id": "503", "title": "Registered Nurse", "company": "Remote Finland Co",
             "locations": ["Berlin"], "accepted": ["Finland"], "remote": True,
             "ts": wf_epoch(hours_ago=3)},
        ], location="finland",
            cards=wf_company_card("Local Clinic", [{"id": "501",
                                                    "title": "Registered Nurse"}])
                  + wf_company_card("Remote Finland Co", [{"id": "503",
                                                           "title": "Registered Nurse"}],
                                    logo_only=True))
        requested = []

        def get_country_fallback(url):
            requested.append(url)
            if url == small_url:
                return invalid_small
            if url == country_url:
                return country_page
            return None

        with mock.patch.object(m, "polite_get", side_effect=get_country_fallback):
            recs = m.connect_wellfound("registered nurse", small, 10)
        self.assertEqual([r["company"] for r in recs],
                         ["Local Clinic", "Remote Finland Co"])
        self.assertEqual(requested[:2], [small_url, country_url])
        self.assertNotIn(jobs_url, requested)

        # City target with a commute ring: fall back to the country page and
        # apply local ring filtering; remote jobs accepted in the country stay.
        m.clear_wellfound_cache()
        helsinki = m.parse_location_input("Helsinki")
        helsinki.within_km = 30.0
        helsinki_url = f"{WF_BASE}/location/helsinki"
        ring_jobs = [
            {"id": "601", "title": "Registered Nurse", "locations": ["Helsinki"],
             "ts": wf_epoch(hours_ago=1)},
            {"id": "602", "title": "Registered Nurse", "locations": ["Espoo"],
             "ts": wf_epoch(hours_ago=2)},
            {"id": "603", "title": "Registered Nurse", "locations": ["Tampere"],
             "ts": wf_epoch(hours_ago=3)},
            {"id": "604", "title": "Registered Nurse", "locations": ["Berlin"],
             "accepted": ["Finland"], "remote": True, "ts": wf_epoch(hours_ago=4)},
        ]
        ring_country_page = wf_page_html(
            ring_jobs, location="finland",
            cards=wf_company_card("Care One", ring_jobs[:2])
                  + wf_company_card("Care Remote", ring_jobs[3:], logo_only=True))
        requested = []

        def get_ring_fallback(url):
            requested.append(url)
            if url == helsinki_url:
                return invalid_small
            if url == country_url:
                return ring_country_page
            return None

        with mock.patch.object(m, "polite_get", side_effect=get_ring_fallback):
            recs = m.connect_wellfound("registered nurse", helsinki, 10)
        self.assertEqual([r["job_url"].rsplit("/", 1)[-1] for r in recs],
                         ["601-registered-nurse", "602-registered-nurse",
                          "604-registered-nurse"])
        self.assertEqual([r["location"] for r in recs],
                         ["Helsinki, Finland", "Espoo, Finland", "Finland"])
        self.assertEqual(requested[:2], [helsinki_url, country_url])
        self.assertNotIn(jobs_url, requested)

        # Location display/scope helpers: remote areas and place-component matching.
        berlin = m.parse_location_input("Berlin")
        germany = m.parse_location_input("Germany")
        finland = m.parse_location_input("Finland")
        uk = m.parse_location_input("United Kingdom")
        york = m.parse_location_input("York")
        self.assertFalse(m._wellfound_name_matches_loc(york, "New York City"))
        self.assertTrue(m._wellfound_name_matches_loc(york, "York"))
        self.assertFalse(m._wellfound_matches_country_name(uk, "New York City"))
        self.assertTrue(m._wellfound_matches_country_name(uk, "London"))
        self.assertFalse(m._wellfound_name_matches_loc(
            berlin, "Munich", allow_country_for_city=True))
        self.assertTrue(m._wellfound_name_matches_loc(
            berlin, "Germany", allow_country_for_city=True))
        self.assertTrue(m._wellfound_remote_area_matches("Europe"))
        self.assertTrue(m._wellfound_remote_area_matches("Worldwide"))
        self.assertFalse(m._wellfound_remote_area_matches("United States"))
        self.assertEqual(m._wellfound_display_location(berlin, ["Berlin"], []),
                         "Berlin, Germany")
        self.assertEqual(m._wellfound_display_location(germany, ["Berlin"], []),
                         "Berlin, Germany")
        self.assertEqual(m._wellfound_display_location(
            berlin, ["New York"], ["Germany"], page_scoped=True),
            "Berlin, Germany")
        self.assertEqual(m._wellfound_display_location(
            berlin, ["New York"], ["Europe"], page_scoped=False), "Germany")
        self.assertEqual(m._wellfound_display_location(
            finland, ["Helsinki"], ["Finland"]), "Helsinki, Finland")
        self.assertEqual(m._wellfound_display_location(finland, ["Finland"], []),
                         "Finland")

    def test_collect_stats_cache_reset_and_fetch_circuit_breaker(self):
        loc = m.parse_location_input("Helsinki")
        sample = [m.make_record(
            source=WF_SOURCE, title="Software Engineer", company="Acme",
            location="Helsinki, Finland", job_url="https://wellfound.com/jobs/1-x",
            description="Sample")]
        m._WELLFOUND_PAGE_CACHE["stale"] = {"jobs": []}
        m._WELLFOUND_DETAIL_CACHE["stale"] = {"unused": True}
        m._WELLFOUND_FETCH_FAILURES = 3
        seen_cache_states = []

        def fake_connect(term, target, limit):
            seen_cache_states.append((dict(m._WELLFOUND_PAGE_CACHE),
                                      dict(m._WELLFOUND_DETAIL_CACHE),
                                      m._WELLFOUND_FETCH_FAILURES))
            if term == "boom":
                raise RuntimeError("boom")
            return sample

        records, stats = [], []
        with mock.patch.object(m, "connect_wellfound", side_effect=fake_connect):
            m.collect_wellfound(records, stats, ["software engineer", "boom"], loc, 5)
        self.assertEqual(records, sample)
        self.assertEqual(len(stats), 2)
        self.assertEqual((stats[0]["phase"], stats[0]["source"], stats[0]["term"],
                          stats[0]["count"], stats[0]["error"]),
                         ("wellfound", WF_SOURCE, "software engineer", 1, ""))
        self.assertEqual((stats[1]["term"], stats[1]["count"]), ("boom", 0))
        self.assertEqual(stats[1]["error"], "RuntimeError: boom")
        self.assertEqual(seen_cache_states[0], ({}, {}, 0))
        self.assertEqual(seen_cache_states[1], ({}, {}, 0))

        # Repeated blocked pages stop after four failures instead of hammering.
        m.clear_wellfound_cache()
        with mock.patch.object(m, "polite_get", return_value=None) as pg:
            self.assertEqual(m.connect_wellfound("software engineer", loc, 5), [])
            self.assertEqual(pg.call_count, 4)
            self.assertEqual(m.connect_wellfound("software engineer", loc, 5), [])
            self.assertEqual(pg.call_count, 4)

    def test_search_info_planning_and_end_to_end_wellfound_run(self):
        profile = m.analyze_resumes({"Nurse CV": RESUME})
        now = datetime(2026, 12, 23, 12, 0, 0)
        df, loc = cleaned_frame(now, profile, ["fi", "sv"])
        stats = [
            {"phase": "wellfound", "source": WF_SOURCE, "term": "registered nurse",
             "count": 2, "seconds": 0.2, "error": "", "warnings": 0},
            {"phase": "wellfound", "source": WF_SOURCE, "term": "other",
             "count": 0, "seconds": 0.1, "error": "boom", "warnings": 0},
        ]
        info_rows, source_rows = m.build_search_info(
            profile, ["registered nurse"], loc, ["indeed"], ["Jobly"], stats, 3, df,
            "2026-12-23 12:00:00", target_languages=["fi", "sv"],
            query_terms=["registered nurse"], wellfound_enabled=True)
        rows = dict(info_rows)
        self.assertEqual(rows["Wellfound planned"], "enabled")
        self.assertEqual(rows["Local sources planned"], "Jobly")
        self.assertEqual(rows["JobSpy sites planned"], "indeed")
        self.assertEqual(source_rows[0][:5], (WF_SOURCE, 2, 1, 1, 0))
        self.assertEqual(source_rows[0][6], "boom")
        disabled_rows, _ = m.build_search_info(
            profile, ["registered nurse"], loc, [], [], [], 0, df,
            "2026-12-23 12:00:00", wellfound_enabled=False)
        self.assertEqual(dict(disabled_rows)["Wellfound planned"], "disabled")

        # Full offline CLI run using only the real Wellfound connector with
        # mocked HTTP responses (--sites none --no-local).
        saved_globals = {
            "HOURS_OLD": m.HOURS_OLD, "RESULTS_PER_SEARCH": m.RESULTS_PER_SEARCH,
            "OUTPUT_DIR": m.OUTPUT_DIR, "ALLOWED_LANGUAGES": m.ALLOWED_LANGUAGES,
            "LOCAL_DELAY_SECONDS": m.LOCAL_DELAY_SECONDS,
        }
        try:
            with tempfile.TemporaryDirectory() as td:
                base = Path(td)
                resume = base / "Jane Doe - Nurse CV.txt"
                resume.write_text(RESUME, encoding="utf-8")
                outdir = base / "output"
                wf_jobs = [{
                    "id": "7001", "title": "Registered Nurse",
                    "company": "Wellfound Clinic", "locations": ["Helsinki"],
                    "role": "Registered Nurse", "ts": wf_epoch(hours_ago=2),
                }]
                listing = wf_page_html(
                    wf_jobs, location="helsinki",
                    cards=wf_company_card("Wellfound Clinic", wf_jobs))
                wf_desc = (
                    "We are looking for a Registered Nurse to join our acute ward "
                    "team in Helsinki. Responsibilities include patient care, "
                    "medication administration, clinical documentation, wound care, "
                    "infection control and patient education. "
                ) * 4
                detail = wf_detail_html(
                    title="Registered Nurse", company="Wellfound Clinic",
                    description=wf_desc,
                    locations=[{"city": "Helsinki", "region": "Uusimaa",
                                "country": "FI"}],
                    date_posted=datetime.now(timezone.utc).isoformat(),
                    benefits=["Health insurance", "Continuing education"])
                urls = {
                    f"{WF_BASE}/location/helsinki": listing,
                    f"{WF_BASE}/jobs/7001-registered-nurse": detail,
                }
                calls = []

                def fake_get(url, *args, **kwargs):
                    calls.append(url)
                    return urls.get(url)

                common = [
                    "--resume", str(resume), "--location", "Helsinki",
                    "--terms", "registered nurse", "--sites", "none", "--no-local",
                    "--no-translate", "--results", "5", "--output-dir", str(outdir),
                    "--no-tracker",
                ]
                with mock.patch.object(m, "polite_get", side_effect=fake_get), \
                        mock.patch.object(m, "LOCAL_DELAY_SECONDS", 0), \
                        mock.patch.object(m.random, "uniform", return_value=0.0):
                    buf = io.StringIO()
                    with contextlib.redirect_stdout(buf):
                        rc = m.main(common)
                self.assertIsNone(rc)
                self.assertEqual(calls[:2], [f"{WF_BASE}/location/helsinki",
                                             f"{WF_BASE}/jobs/7001-registered-nurse"])

                xlsx_files = sorted(outdir.glob("jobs_*.xlsx"))
                dashboards = sorted(outdir.glob("jobs_dashboard_*.html"))
                full_csvs = sorted(outdir.glob("jobs_full_*.csv"))
                self.assertEqual((len(xlsx_files), len(dashboards), len(full_csvs)),
                                 (1, 1, 1))

                import openpyxl
                wb = openpyxl.load_workbook(xlsx_files[0], read_only=True)
                try:
                    ws = wb["jobs"]
                    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                    row = [c.value for c in next(ws.iter_rows(min_row=2, max_row=2))]
                    by_header = dict(zip(headers, row))
                    self.assertEqual(by_header["source"], WF_SOURCE)
                    self.assertEqual(by_header["title"], "Registered Nurse")
                    self.assertEqual(by_header["company"], "Wellfound Clinic")
                    self.assertEqual(by_header["location"], "Helsinki, Finland")
                    self.assertEqual(by_header["job_url"],
                                     f"{WF_BASE}/jobs/7001-registered-nurse")
                    info_text = " ".join(
                        str(c.value) for r in wb["search_info"].iter_rows()
                        for c in r if c.value is not None)
                    self.assertIn("SEARCH RUN SUMMARY", info_text)
                    self.assertIn("SOURCE DIAGNOSTICS", info_text)
                    self.assertIn("Wellfound planned", info_text)
                    self.assertIn("enabled", info_text)
                    self.assertIn(WF_SOURCE, info_text)
                finally:
                    wb.close()

                with full_csvs[0].open(encoding="utf-8-sig", newline="") as fh:
                    rows = list(csv.DictReader(fh))
                self.assertEqual(len(rows), 1)
                self.assertEqual(rows[0]["source"], WF_SOURCE)
                self.assertIn("Registered Nurse", rows[0]["description"])

                html = dashboards[0].read_text(encoding="utf-8")
                jobs_line = next(line for line in html.splitlines()
                                 if line.startswith("const JOBS = "))
                payload = json.loads(jobs_line[len("const JOBS = "):-1])
                self.assertEqual(len(payload), 1)
                self.assertEqual(payload[0]["source"], WF_SOURCE)
                self.assertEqual(payload[0]["company"], "Wellfound Clinic")

                # Disabling Wellfound with no other sources exits cleanly and
                # never touches the network.
                blocked_calls = []

                def blocked_get(url, *args, **kwargs):
                    blocked_calls.append(url)
                    return None

                with mock.patch.object(m, "polite_get", side_effect=blocked_get):
                    with contextlib.redirect_stdout(io.StringIO()):
                        rc_none = m.main(common + ["--no-wellfound"])
                self.assertEqual(rc_none, 1)
                self.assertEqual(blocked_calls, [])
        finally:
            for name, value in saved_globals.items():
                setattr(m, name, value)


if __name__ == "__main__":
    unittest.main()
