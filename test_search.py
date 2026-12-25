"""
Job Hunter - resume-driven, multi-source job search with CV matching.

Pipeline:
  1. Resume   : find CV(s) in this folder (PDF/TXT/MD); if none exist, ask the
                user to put one there. If there are several, let the user pick.
  2. Analyse  : read the resume(s), infer target job titles, key skills, focus
                keywords and seniority wording. Works for any profession.
  3. Confirm  : propose the search terms; user presses Enter or edits them.
  4. Location : ask for a city or a country (catalogue of major European
                cities, including the UK/England and Switzerland; 'list' shows
                everything). City -> that city only. Country -> nationwide.
  5. Search   : multi-source collection - Indeed, LinkedIn, Google Jobs and
                Glassdoor via JobSpy (where available for the country) plus
                pluggable local job boards and Wellfound's startup job pages:
                  Finland      : Jobly
                  Sweden       : Arbetsformedlingen (JobTech public API)
                  Norway       : NAV Arbeidsplassen (public API)
                  Switzerland  : jobs.ch
                  Global       : Wellfound (wellfound.com role/location pages)
  6. Clean    : normalise, de-duplicate, language + relevance filters, scam
                detector, Finnish requirement, seniority level.
  7. Match    : score every job against the resume(s): TF-IDF wording
                similarity + skill coverage (auto-extracted resume skills,
                plus an optional built-in skill lexicon for tech terms).
  8. Export   : formatted Excel workbook (jobs / top_matches / search_info),
                full CSV, shortlist CSV, text report, terminal summary.

Resumes are read locally and are never uploaded anywhere by this script.
Stop any time with Ctrl+C - whatever was collected so far is still processed.
"""
from __future__ import annotations

import argparse
import csv
import difflib
import json
import logging
import math
import random
import re
import time
import unicodedata
import zlib
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from html import unescape as html_unescape
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urljoin, urlparse
from urllib.robotparser import RobotFileParser

import numpy as np
import pandas as pd
import requests
from bs4 import BeautifulSoup
from jobspy import scrape_jobs
from langdetect import DetectorFactory, LangDetectException, detect
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader
from sklearn.feature_extraction.text import ENGLISH_STOP_WORDS, TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

DetectorFactory.seed = 0  # deterministic language detection

# =============================================================================
# CONFIGURATION
# =============================================================================

# --- search volume / politeness ---
HOURS_OLD = 720              # only jobs posted in the last N hours (720 = 30 days)
RESULTS_PER_SEARCH = 40      # results requested per term per source
DELAY_SECONDS = 4            # pause between JobSpy searches
MAX_RETRIES = 2              # attempts per JobSpy site/query
RETRY_BACKOFF_SECONDS = 6    # multiplied by attempt number between retries
LOCAL_DELAY_SECONDS = 1.5    # pause between local source calls
REQUEST_TIMEOUT = 20
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

# --- sources ---
# JobSpy sites to try. Each is filtered by what is actually supported in the
# chosen country (Indeed/Glassdoor availability depends on the country).
ENABLED_JOBSPY_SITES = ["indeed", "linkedin", "google", "glassdoor"]
LINKEDIN_FETCH_DESCRIPTION = True   # needed for good matching; may hit 429s
SITE_DISABLE_AFTER = 2              # disable a site after N consecutive failed queries
JOBSCH_MAX_DETAILS = 15             # max jobs.ch detail pages fetched per term
WELLFOUND_MAX_DETAILS = 10          # max Wellfound detail pages fetched per term

# --- filters ---
# None = automatically allow the resume language(s) plus English.
# Set e.g. {"en"} to force English-only output, or set() to keep every language.
ALLOWED_LANGUAGES = None
DEFAULT_ALLOWED_LANGUAGES = ALLOWED_LANGUAGES   # remembers the config default between main() calls
KEEP_UNKNOWN_LANGUAGE = True    # keep postings too short to detect (language="unknown")
DROP_IRRELEVANT = True          # drop jobs with zero keyword matches to the profile

# --- output / tuning ---
MAX_INFERRED_TERMS = 6       # how many inferred target titles are proposed
TOP_N_TERMINAL = 25          # how many best jobs to print in the terminal
TOP_N_EXCEL_SHEET = 50       # how many rows go into the "top_matches" Excel sheet
SCAM_THRESHOLD = 4           # score >= this -> "POTENTIALLY SCAM"
SUSPICIOUS_THRESHOLD = 2     # score >= this -> "SUSPICIOUS"

# --- tracker / dashboard / ghost-job detection ---
TRACKER_FILENAME = "job_tracker.json"   # persistent tracker inside the output folder
GHOST_REPOST_MIN_AGE_DAYS = 14   # same role/company/city with a new URL after N days
GHOST_STANDING_MIN_AGE_DAYS = 30 # unchanged ad still listed after N days (seen >= N days)
GHOST_REPOST_MIN_SEEN_DAYS = 3   # distinct days seen before a standing ad is flagged
CLONE_MIN_COMPANIES = 3          # same ad under N+ company names -> job farm
CLONE_MIN_DESC_CHARS = 200
CLONE_SIMILARITY = 0.78          # MinHash-estimated Jaccard for near-duplicates
CLONE_NUM_PERM = 48
CLONE_BANDS = 8

# --- multilingual search / commute ring / remote track ---
TRANSLATE_SEARCH_TERMS = True     # auto-translate confirmed terms via SEARCH_GLOSSARY
MAX_TRANSLATIONS_PER_TERM = 2     # translations per term (one per local language first)
MAX_TRANSLATED_TERMS = 6          # total extra translated query terms per run
MAX_TRANSLATION_KM = 200.0        # sanity cap for --within KM

# --- quality signals / "worth your time" apply score ---
# Blend of resume match, freshness, description richness and trust
# (scam-free + company plausibility + ghost signals). Weights sum to 1.0.
APPLY_WEIGHTS = {"match": 0.50, "fresh": 0.20, "rich": 0.15, "trust": 0.15}
APPLY_UNKNOWN_DATE_SCORE = 55   # neutral freshness when date_posted is missing
APPLY_TRUST_SCAM_STEP = 12      # trust points removed per scam_score point
APPLY_TRUST_QUALITY_STEP = 10   # trust points removed per quality flag
APPLY_TRUST_GHOST_STEP = 15     # trust points removed per ghost-job flag
APPLY_SCAM_CAP = 25             # hard cap for POTENTIALLY SCAM postings
APPLY_SUSPICIOUS_CAP = 55       # hard cap for SUSPICIOUS postings

# Seniority filter. None = keep every level (just label them).
# Example: {"Junior", "Mid"} keeps jobs that include either level, plus jobs
# that do not state a level. Labels: Junior, Mid, Senior.
TARGET_LEVELS = None

# Resumes: every .pdf / .txt / .md file in this folder is treated as a resume,
# except the repository's own documentation and requirements files (which share
# those extensions but are obviously not CVs).
RESUME_EXTENSIONS = {".pdf", ".txt", ".md"}
NON_RESUME_FILENAMES = {
    "readme.md", "readme.txt", "contributing.md", "security.md", "changelog.md",
    "code_of_conduct.md", "license.md", "requirements.txt", "requirements-dev.txt",
}

# Optional built-in skill lexicon (mostly tech skills - a bonus layer, not a
# requirement). For ANY profession the script also extracts skill phrases from
# the resume's own Skills / Capabilities / Competencies section, and TF-IDF
# similarity works with no lexicon at all.
SKILLS = {
    # languages
    "Python": ["python"], "JavaScript": ["javascript"], "TypeScript": ["typescript"],
    "Java": ["java"], "C#": ["c#"], "C++": ["c++"], "Golang": ["golang"],
    "Rust": ["rust"], "PHP": ["php"], "Bash": ["bash", "shell scripting"],
    "PowerShell": ["powershell"], "SQL": ["sql"],
    # web
    "React": ["react", "react.js", "reactjs"], "Next.js": ["next.js", "nextjs"],
    "Node.js": ["node.js", "nodejs"], "Vue": ["vue", "vue.js"], "Angular": ["angular"],
    "REST APIs": ["rest api", "rest apis", "restful"], "GraphQL": ["graphql"],
    ".NET": [".net", "asp.net", "dotnet"], "Django": ["django"], "Flask": ["flask"],
    "Spring": ["spring boot"],
    # data
    "PostgreSQL": ["postgresql", "postgres"], "MySQL": ["mysql"],
    "MongoDB": ["mongodb"], "Redis": ["redis"],
    # cloud / devops
    "Docker": ["docker"], "Kubernetes": ["kubernetes", "k8s"], "Terraform": ["terraform"],
    "Ansible": ["ansible"], "AWS": ["aws", "amazon web services"], "Azure": ["azure"],
    "GCP": ["gcp", "google cloud"], "Linux": ["linux"],
    "Git": ["git", "github", "gitlab"],
    "CI/CD": ["ci/cd", "cicd", "github actions", "jenkins", "gitlab ci"],
    "Vercel": ["vercel"],
    # security
    "Penetration testing": ["penetration testing", "pentesting", "pentest", "penetration tester"],
    "OWASP": ["owasp"], "Burp Suite": ["burp suite", "burp"], "Nmap": ["nmap"],
    "Metasploit": ["metasploit"], "Wireshark": ["wireshark"], "SIEM": ["siem"],
    "Splunk": ["splunk"], "Microsoft Sentinel": ["sentinel"], "QRadar": ["qradar"],
    "Elastic/ELK": ["elk", "elasticsearch", "elastic stack"],
    "EDR": ["edr", "crowdstrike", "defender for endpoint"], "Nessus": ["nessus"],
    "Vulnerability management": ["vulnerability management", "vulnerability assessment",
                                 "vulnerability scanning"],
    "Threat modeling": ["threat modeling", "threat modelling"],
    "SAST/DAST": ["sast", "dast", "sonarqube", "checkmarx", "snyk"],
    "DevSecOps": ["devsecops"], "Secure code review": ["secure code review", "code review"],
    "Application security": ["application security", "appsec"],
    "API security": ["api security"], "Cloud security": ["cloud security"],
    "Network security": ["network security", "firewall", "ids/ips", "intrusion detection"],
    "Incident response": ["incident response", "incident handling"],
    "Digital forensics": ["forensics", "dfir"], "Malware analysis": ["malware analysis"],
    "Reverse engineering": ["reverse engineering"], "Red team": ["red team", "red teaming"],
    "Blue team": ["blue team"],
    "SOC operations": ["soc analyst", "security operations center", "security operations"],
    "Threat intelligence": ["threat intelligence", "cti"],
    "IAM": ["iam", "identity and access management"],
    "OAuth/SAML/SSO": ["oauth", "saml", "sso", "openid"], "Zero Trust": ["zero trust"],
    "Cryptography": ["cryptography", "pki", "tls"],
    "ISO 27001": ["iso 27001", "iso27001"], "NIST": ["nist"], "SOC 2": ["soc 2", "soc2"],
    "GDPR": ["gdpr"], "Risk management": ["risk management", "risk assessment"],
    "Compliance": ["compliance"],
    # general
    "Agile/Scrum": ["agile", "scrum"], "Jira": ["jira"],
    "Networking": ["tcp/ip", "networking", "dns", "vpn", "routing"],
}

# =============================================================================
# MULTILINGUAL SEARCH TERMS - local job-market languages + glossary
# =============================================================================

# Languages commonly used in job ads for each catalogue country (ISO 639-1
# codes, as returned by langdetect). Used for --within/--translations and to
# let postings written in the local language(s) through the language filter.
COUNTRY_LANGUAGES: dict[str, list[str]] = {
    "austria": ["de"], "belgium": ["nl", "fr"], "bulgaria": ["bg"], "croatia": ["hr"],
    "cyprus": ["el", "en"], "czech republic": ["cs"], "denmark": ["da"], "estonia": ["et"],
    "finland": ["fi", "sv"], "france": ["fr"], "germany": ["de"], "greece": ["el"],
    "hungary": ["hu"], "iceland": ["is"], "ireland": ["en"], "italy": ["it"],
    "latvia": ["lv"], "lithuania": ["lt"], "luxembourg": ["fr", "de"], "malta": ["en", "mt"],
    "netherlands": ["nl"], "norway": ["no"], "poland": ["pl"], "portugal": ["pt"],
    "romania": ["ro"], "serbia": ["sr"], "slovakia": ["sk"], "slovenia": ["sl"],
    "spain": ["es"], "sweden": ["sv"], "switzerland": ["de", "fr", "it"],
    "ukraine": ["uk"], "uk": ["en"],
}

# Editable search-term glossary: English phrase -> language code -> translation(s).
# Used to (a) query local-language job boards when English terms find little and
# (b) recognise local-language postings as relevant to an English resume.
# Add your own phrases here or pass a JSON mapping with --translations FILE.
# Format for --translations FILE (either shape works, values are str or list):
#   {"registered nurse": {"fi": "sairaanhoitaja"}}
#   {"fi": {"registered nurse": "sairaanhoitaja"}}
#   {"registered nurse": "sairaanhoitaja"}        (applies to every target language)
SEARCH_GLOSSARY: dict[str, dict[str, str | tuple[str, ...]]] = {
    # ---- healthcare ----
    "nurse": {"fi": "sairaanhoitaja", "sv": ("sjuksköterska", "sjuksköterskor"),
              "de": ("Krankenpfleger", "Krankenpflegerin", "Pflegefachkraft"),
              "fr": ("infirmier", "infirmière"), "nl": "verpleegkundige",
              "es": ("enfermero", "enfermera"), "it": ("infermiere", "infermiera"),
              "pt": ("enfermeiro", "enfermeira"), "pl": ("pielęgniarka", "pielęgniarz"),
              "da": "sygeplejerske", "no": "sykepleier", "cs": "zdravotní sestra"},
    "registered nurse": {"fi": "sairaanhoitaja", "sv": "legitimerad sjuksköterska",
                         "de": ("examinierte Pflegefachkraft", "Gesundheits- und Krankenpfleger"),
                         "fr": "infirmier diplômé d'État", "nl": "gediplomeerd verpleegkundige",
                         "es": "enfermero titulado", "it": "infermiere professionale",
                         "pt": "enfermeiro", "pl": "pielęgniarka",
                         "da": "sygeplejerske", "no": "sykepleier", "cs": "zdravotní sestra"},
    "practical nurse": {"fi": "lähihoitaja", "sv": "undersköterska",
                        "de": ("Altenpfleger", "Pflegehelfer"), "fr": "aide-soignant",
                        "nl": "verzorgende", "es": "auxiliar de enfermería",
                        "it": "operatore socio-sanitario", "pt": "auxiliar de enfermagem",
                        "pl": "opiekun medyczny", "da": "social- og sundhedsassistent",
                        "no": "helsefagarbeider", "cs": "praktická sestra"},
    # ---- IT / software ----
    "software developer": {"fi": ("ohjelmistokehittäjä", "ohjelmoija"),
                           "sv": ("mjukvaruutvecklare", "systemutvecklare"),
                           "de": ("Softwareentwickler", "Softwareentwicklung"),
                           "fr": ("développeur logiciel", "développeuse logicielle"),
                           "nl": "softwareontwikkelaar", "es": "desarrollador de software",
                           "it": "sviluppatore software", "pt": "desenvolvedor de software",
                           "pl": ("programista", "deweloper oprogramowania"),
                           "da": ("softwareudvikler", "programmør"), "no": "programvareutvikler",
                           "cs": ("vývojář software", "programátor")},
    "software engineer": {"fi": ("ohjelmistokehittäjä", "ohjelmistoinsinööri"),
                          "sv": ("mjukvaruingenjör", "mjukvaruutvecklare"),
                          "de": ("Softwareingenieur", "Softwareentwickler"),
                          "fr": "ingénieur logiciel", "nl": "software-ingenieur",
                          "es": "ingeniero de software", "it": "ingegnere del software",
                          "pt": "engenheiro de software", "pl": "inżynier oprogramowania",
                          "da": "softwareingeniør", "no": "programvareingeniør",
                          "cs": ("softwarový inženýr", "vývojář")},
    "developer": {"fi": "kehittäjä", "sv": "utvecklare", "de": ("Entwickler", "Entwicklerin"),
                  "fr": "développeur", "nl": "ontwikkelaar", "es": "desarrollador",
                  "it": "sviluppatore", "pt": "desenvolvedor", "pl": ("programista", "deweloper"),
                  "da": "udvikler", "no": "utvikler", "cs": "vývojář"},
    "web developer": {"fi": "verkkokehittäjä", "sv": "webbutvecklare", "de": "Webentwickler",
                      "fr": "développeur web", "nl": "webontwikkelaar",
                      "es": "desarrollador web", "it": "sviluppatore web",
                      "pt": "desenvolvedor web", "pl": "programista web",
                      "da": "webudvikler", "no": "webutvikler", "cs": "webový vývojář"},
    "application developer": {"fi": "sovelluskehittäjä", "sv": "applikationsutvecklare",
                              "de": ("Anwendungsentwickler", "Fachinformatiker"), "fr": "développeur d'applications",
                              "nl": "applicatieontwikkelaar", "es": "desarrollador de aplicaciones",
                              "it": "sviluppatore applicazioni", "pt": "desenvolvedor de aplicações",
                              "pl": "programista aplikacji", "da": "applikationsudvikler",
                              "no": "applikasjonsutvikler", "cs": "vývojář aplikací"},
    "data analyst": {"fi": "data-analyytikko", "sv": "dataanalytiker", "de": "Datenanalyst",
                     "fr": "analyste de données", "nl": "data-analist", "es": "analista de datos",
                     "it": "analista dati", "pt": "analista de dados", "pl": "analityk danych",
                     "da": "dataanalytiker", "no": "dataanalytiker", "cs": "datový analytik"},
    "data scientist": {"fi": "datatieteilijä", "sv": "dataforskare", "de": "Data Scientist",
                       "fr": "scientifique des données", "nl": "datawetenschapper",
                       "es": "científico de datos", "it": "data scientist",
                       "pt": "cientista de dados", "pl": "data scientist",
                       "da": "datascientist", "no": "dataforsker", "cs": "datový vědec"},
    "security engineer": {"fi": "tietoturvainsinööri", "sv": "säkerhetsingenjör",
                          "de": "Security Engineer", "fr": "ingénieur sécurité",
                          "nl": "security engineer", "es": "ingeniero de seguridad",
                          "it": "ingegnere della sicurezza", "pt": "engenheiro de segurança",
                          "pl": "inżynier bezpieczeństwa", "da": "sikkerhedsingeniør",
                          "no": "sikkerhetsingeniør", "cs": "bezpečnostní inženýr"},
    "it support": {"fi": "IT-tuki", "sv": "IT-support", "de": "IT-Support",
                   "fr": "support informatique", "nl": "IT-ondersteuning", "es": "soporte técnico",
                   "it": "supporto IT", "pt": "suporte de TI", "pl": "wsparcie IT",
                   "da": "IT-support", "no": "IT-støtte", "cs": "IT podpora"},
    "system administrator": {"fi": "järjestelmänvalvoja", "sv": "systemadministratör",
                             "de": ("Systemadministrator", "IT-Administrator"), "fr": "administrateur système",
                             "nl": "systeembeheerder", "es": "administrador de sistemas",
                             "it": "amministratore di sistema", "pt": "administrador de sistemas",
                             "pl": "administrator systemów", "da": "systemadministrator",
                             "no": "systemadministrator", "cs": "správce systému"},
    "devops engineer": {"fi": "DevOps-kehittäjä", "sv": "DevOps-utvecklare",
                        "de": "DevOps Engineer", "fr": "ingénieur DevOps",
                        "nl": "DevOps-engineer", "es": "ingeniero DevOps",
                        "it": "ingegnere DevOps", "pt": "engenheiro DevOps",
                        "pl": "inżynier DevOps", "da": "DevOps-udvikler",
                        "no": "DevOps-utvikler", "cs": "DevOps inženýr"},
    # ---- finance / office ----
    "accountant": {"fi": "kirjanpitäjä", "sv": ("redovisningsekonom", "revisor"),
                   "de": ("Buchhalter", "Bilanzbuchhalter"), "fr": "comptable",
                   "nl": "boekhouder", "es": ("contador", "contable"), "it": ("contabile", "ragioniere"),
                   "pt": "contabilista", "pl": "księgowy", "da": ("revisor", "bogholder"),
                   "no": ("regnskapsfører", "revisor"), "cs": "účetní"},
    "bookkeeper": {"fi": "kirjanpitäjä", "sv": "bokförare", "de": "Buchhalter",
                   "fr": "comptable", "nl": "boekhouder", "es": "contable", "it": "contabile",
                   "pt": "contabilista", "pl": "księgowy", "da": "bogholder",
                   "no": "regnskapsfører", "cs": "účetní"},
    "project manager": {"fi": "projektipäällikkö", "sv": "projektledare",
                        "de": ("Projektleiter", "Projektmanager"), "fr": "chef de projet",
                        "nl": "projectmanager", "es": ("jefe de proyecto", "gerente de proyectos"),
                        "it": "responsabile di progetto", "pt": "gestor de projetos",
                        "pl": "kierownik projektu", "da": "projektleder", "no": "prosjektleder",
                        "cs": "projektový manažer"},
    "product manager": {"fi": "tuotepäällikkö", "sv": "produktchef", "de": "Produktmanager",
                        "fr": "chef de produit", "nl": "productmanager",
                        "es": "gerente de producto", "it": "product manager",
                        "pt": "gerente de produto", "pl": "menedżer produktu",
                        "da": "produktchef", "no": "produktleder", "cs": "produktový manažer"},
    "team leader": {"fi": "tiiminvetäjä", "sv": "teamledare", "de": "Teamleiter",
                    "fr": "chef d'équipe", "nl": "teamleider", "es": "líder de equipo",
                    "it": "capo squadra", "pt": "líder de equipa", "pl": "lider zespołu",
                    "da": "teamleder", "no": "teamleder", "cs": "vedoucí týmu"},
    "administrator": {"fi": "hallintovirkailija", "sv": "administratör", "de": "Administrator",
                      "fr": "administrateur", "nl": "administrateur", "es": "administrador",
                      "it": "amministratore", "pt": "administrador", "pl": "administrator",
                      "da": "administrator", "no": "administrator", "cs": "administrátor"},
    "receptionist": {"fi": "vastaanottovirkailija", "sv": "receptionist", "de": "Rezeptionist",
                     "fr": "réceptionniste", "nl": "receptionist", "es": "recepcionista",
                     "it": "receptionist", "pt": "rececionista", "pl": "recepcjonista",
                     "da": "receptionist", "no": "resepsjonist", "cs": "recepční"},
    "assistant": {"fi": "avustaja", "sv": "assistent", "de": "Assistent", "fr": "assistant",
                  "nl": "assistent", "es": "asistente", "it": "assistente", "pt": "assistente",
                  "pl": "asystent", "da": "assistent", "no": "assistent", "cs": "asistent"},
    "manager": {"fi": ("esimies", "päällikkö"), "sv": "chef", "de": ("Manager", "Leiter"),
                "fr": "responsable", "nl": "leidinggevende", "es": ("gerente", "responsable"),
                "it": "responsabile", "pt": "gestor", "pl": ("menedżer", "kierownik"),
                "da": "leder", "no": "leder", "cs": ("manažer", "vedoucí")},
    # ---- education / engineering / trades ----
    "teacher": {"fi": "opettaja", "sv": "lärare", "de": ("Lehrer", "Lehrerin"),
                "fr": "enseignant", "nl": ("leraar", "docent"), "es": ("profesor", "maestro"),
                "it": ("insegnante", "docente"), "pt": "professor", "pl": "nauczyciel",
                "da": "lærer", "no": "lærer", "cs": "učitel"},
    "engineer": {"fi": "insinööri", "sv": "ingenjör", "de": "Ingenieur", "fr": "ingénieur",
                 "nl": "ingenieur", "es": "ingeniero", "it": "ingegnere", "pt": "engenheiro",
                 "pl": "inżynier", "da": "ingeniør", "no": "ingeniør", "cs": "inženýr"},
    "electrician": {"fi": "sähköasentaja", "sv": "elektriker", "de": "Elektriker",
                    "fr": "électricien", "nl": "elektricien", "es": "electricista",
                    "it": "elettricista", "pt": "eletricista", "pl": "elektryk",
                    "da": "elektriker", "no": "elektriker", "cs": "elektrikář"},
    "construction worker": {"fi": "rakennustyöntekijä", "sv": "byggarbetare", "de": "Bauarbeiter",
                            "fr": "ouvrier du bâtiment", "nl": "bouwvakker",
                            "es": "trabajador de la construcción", "it": "operaio edile",
                            "pt": "trabalhador da construção", "pl": "robotnik budowlany",
                            "da": "bygningsarbejder", "no": "bygningsarbeider",
                            "cs": "stavební dělník"},
    "security guard": {"fi": "vartija", "sv": "väktare", "de": "Sicherheitsmitarbeiter",
                       "fr": "agent de sécurité", "nl": "beveiliger", "es": "vigilante de seguridad",
                       "it": "addetto alla sicurezza", "pt": "segurança", "pl": "pracownik ochrony",
                       "da": "sikkerhedsvagt", "no": "vekter", "cs": "ostraha"},
    # ---- sales / service / logistics ----
    "sales": {"fi": "myynti", "sv": "försäljning", "de": "Vertrieb", "fr": "ventes",
              "nl": "verkoop", "es": "ventas", "it": "vendite", "pt": "vendas",
              "pl": "sprzedaż", "da": "salg", "no": "salg", "cs": "prodej"},
    "sales representative": {"fi": "myyntiedustaja", "sv": "säljare", "de": "Vertriebsmitarbeiter",
                             "fr": "commercial", "nl": "verkoopmedewerker", "es": "comercial",
                             "it": "addetto vendite", "pt": "representante comercial",
                             "pl": "przedstawiciel handlowy", "da": "sælger", "no": "selger",
                             "cs": "obchodní zástupce"},
    "customer service": {"fi": "asiakaspalvelu", "sv": "kundtjänst", "de": "Kundenservice",
                         "fr": "service client", "nl": "klantenservice",
                         "es": "atención al cliente", "it": "servizio clienti",
                         "pt": "atendimento ao cliente", "pl": "obsługa klienta",
                         "da": "kundeservice", "no": "kundeservice", "cs": "zákaznický servis"},
    "warehouse worker": {"fi": "varastotyöntekijä", "sv": "lagerarbetare", "de": "Lagerarbeiter",
                         "fr": "magasinier", "nl": "magazijnmedewerker", "es": "mozo de almacén",
                         "it": "magazziniere", "pt": "armazenista", "pl": "magazynier",
                         "da": "lagerarbejder", "no": "lagerarbeider", "cs": "skladník"},
    "driver": {"fi": "kuljettaja", "sv": "chaufför", "de": "Fahrer", "fr": "chauffeur",
               "nl": "chauffeur", "es": "conductor", "it": "autista", "pt": "motorista",
               "pl": "kierowca", "da": "chauffør", "no": "sjåfør", "cs": "řidič"},
    "cleaner": {"fi": "siivooja", "sv": "städare", "de": "Reinigungskraft",
                "fr": "agent d'entretien", "nl": "schoonmaker", "es": "limpiador",
                "it": "addetto alle pulizie", "pt": "assistente de limpeza", "pl": "sprzątaczka",
                "da": "rengøringsassistent", "no": "renholder", "cs": "uklízeč"},
    "cook": {"fi": "kokki", "sv": "kock", "de": "Koch", "fr": "cuisinier", "nl": "kok",
             "es": "cocinero", "it": "cuoco", "pt": "cozinheiro", "pl": "kucharz",
             "da": "kok", "no": "kokk", "cs": "kuchař"},
    "chef": {"fi": "keittiöpäällikkö", "sv": "kökschef", "de": "Küchenchef",
             "fr": "chef de cuisine", "nl": "chef-kok", "es": "jefe de cocina",
             "it": "capo cuoco", "pt": "chefe de cozinha", "pl": "szef kuchni",
             "da": "køkkenchef", "no": "kjøkkensjef", "cs": "šéfkuchař"},
    # ---- creative / marketing ----
    "marketing": {"fi": "markkinointi", "sv": "marknadsföring", "de": "Marketing",
                  "fr": "marketing", "nl": "marketing", "es": "marketing", "it": "marketing",
                  "pt": "marketing", "pl": "marketing", "da": "marketing", "no": "markedsføring",
                  "cs": "marketing"},
    "designer": {"fi": "suunnittelija", "sv": "designer", "de": "Designer", "fr": "designer",
                 "nl": "ontwerper", "es": "diseñador", "it": "designer", "pt": "designer",
                 "pl": "projektant", "da": "designer", "no": "designer", "cs": "designér"},
    "graphic designer": {"fi": "graafinen suunnittelija", "sv": "grafisk formgivare",
                         "de": "Grafikdesigner", "fr": "graphiste", "nl": "grafisch ontwerper",
                         "es": "diseñador gráfico", "it": "grafico", "pt": "designer gráfico",
                         "pl": "grafik", "da": "grafisk designer", "no": "grafisk designer",
                         "cs": "grafik"},
}


# =============================================================================
# LOCATION CATALOGUE - major European cities + UK/England + Switzerland
# "jobspy" is the country name JobSpy/Indeed expects, or None if unsupported.
# =============================================================================

LOCATION_CATALOGUE: dict[str, dict] = {
    "austria": {
        "name": "Austria", "jobspy": "austria", "aliases": ["osterreich"],
        "cities": ["Vienna", "Graz", "Linz", "Salzburg", "Innsbruck", "Klagenfurt",
                   "Villach", "St. Polten", "Wels", "Bregenz", "Eisenstadt"],
    },
    "belgium": {
        "name": "Belgium", "jobspy": "belgium", "aliases": ["belgie", "belgique", "belgien"],
        "cities": ["Brussels", "Antwerp", "Ghent", "Charleroi", "Liege", "Bruges",
                   "Namur", "Leuven", "Mons", "Aalst", "Mechelen", "Kortrijk", "Hasselt"],
    },
    "bulgaria": {
        "name": "Bulgaria", "jobspy": None, "aliases": [],
        "cities": ["Sofia", "Plovdiv", "Varna", "Burgas", "Ruse", "Stara Zagora", "Pleven"],
    },
    "croatia": {
        "name": "Croatia", "jobspy": None, "aliases": ["hrvatska"],
        "cities": ["Zagreb", "Split", "Rijeka", "Osijek", "Zadar", "Slavonski Brod", "Pula"],
    },
    "cyprus": {
        "name": "Cyprus", "jobspy": None, "aliases": [],
        "cities": ["Nicosia", "Limassol", "Larnaca", "Paphos", "Famagusta"],
    },
    "czech republic": {
        "name": "Czech Republic", "jobspy": "czech republic", "aliases": ["czechia", "cesko"],
        "cities": ["Prague", "Brno", "Ostrava", "Plzen", "Liberec", "Olomouc",
                   "Ceske Budejovice", "Hradec Kralove", "Usti nad Labem", "Pardubice", "Zlin"],
    },
    "denmark": {
        "name": "Denmark", "jobspy": "denmark", "aliases": ["danmark"],
        "cities": ["Copenhagen", "Aarhus", "Odense", "Aalborg", "Esbjerg", "Randers",
                   "Kolding", "Horsens", "Vejle", "Roskilde", "Frederiksberg"],
    },
    "estonia": {
        "name": "Estonia", "jobspy": None, "aliases": ["eesti"],
        "cities": ["Tallinn", "Tartu", "Narva", "Parnu", "Viljandi", "Rakvere"],
    },
    "finland": {
        "name": "Finland", "jobspy": "finland", "aliases": ["suomi"],
        "cities": ["Helsinki", "Espoo", "Vantaa", "Tampere", "Turku", "Oulu",
                   "Jyvaskyla", "Lahti", "Kuopio", "Pori", "Vaasa", "Joensuu",
                   "Lappeenranta", "Seinajoki", "Rovaniemi", "Hameenlinna", "Kotka",
                   "Mikkeli", "Kokkola", "Kajaani"],
    },
    "france": {
        "name": "France", "jobspy": "france", "aliases": [],
        "cities": ["Paris", "Marseille", "Lyon", "Toulouse", "Nice", "Nantes",
                   "Montpellier", "Strasbourg", "Bordeaux", "Lille", "Rennes",
                   "Reims", "Le Havre", "Saint-Etienne", "Toulon", "Grenoble",
                   "Dijon", "Angers", "Nimes", "Aix-en-Provence", "Clermont-Ferrand",
                   "Le Mans", "Brest", "Tours", "Orleans", "Rouen", "Metz", "Nancy",
                   "Perpignan", "Avignon"],
    },
    "germany": {
        "name": "Germany", "jobspy": "germany", "aliases": ["deutschland"],
        "cities": ["Berlin", "Munich", "Hamburg", "Cologne", "Frankfurt", "Stuttgart",
                   "Dusseldorf", "Leipzig", "Dortmund", "Essen", "Bremen", "Dresden",
                   "Hanover", "Nuremberg", "Duisburg", "Bochum", "Wuppertal", "Bielefeld",
                   "Bonn", "Munster", "Karlsruhe", "Mannheim", "Augsburg", "Wiesbaden",
                   "Aachen", "Freiburg", "Heidelberg", "Kiel", "Rostock", "Potsdam"],
    },
    "greece": {
        "name": "Greece", "jobspy": "greece", "aliases": ["hellas"],
        "cities": ["Athens", "Thessaloniki", "Patras", "Heraklion", "Larissa", "Volos",
                   "Rhodes", "Ioannina", "Chania", "Chalcis", "Piraeus"],
    },
    "hungary": {
        "name": "Hungary", "jobspy": "hungary", "aliases": ["magyarorszag"],
        "cities": ["Budapest", "Debrecen", "Szeged", "Miskolc", "Pecs", "Gyor",
                   "Nyiregyhaza", "Kecskemet", "Szekesfehervar", "Szombathely", "Sopron"],
    },
    "iceland": {
        "name": "Iceland", "jobspy": None, "aliases": ["island"],
        "cities": ["Reykjavik", "Kopavogur", "Hafnarfjordur", "Akureyri", "Reykjanesbaer"],
    },
    "ireland": {
        "name": "Ireland", "jobspy": "ireland", "aliases": ["eire"],
        "cities": ["Dublin", "Cork", "Galway", "Limerick", "Waterford", "Drogheda",
                   "Dundalk", "Kilkenny", "Sligo", "Wexford", "Athlone"],
    },
    "italy": {
        "name": "Italy", "jobspy": "italy", "aliases": ["italia"],
        "cities": ["Rome", "Milan", "Naples", "Turin", "Palermo", "Genoa", "Bologna",
                   "Florence", "Catania", "Bari", "Messina", "Padua", "Verona", "Trieste",
                   "Venice", "Parma", "Modena", "Pisa", "Perugia", "Cagliari", "Brescia"],
    },
    "latvia": {
        "name": "Latvia", "jobspy": None, "aliases": ["latvija"],
        "cities": ["Riga", "Daugavpils", "Liepaja", "Jelgava", "Jurmala", "Ventspils"],
    },
    "lithuania": {
        "name": "Lithuania", "jobspy": None, "aliases": ["lietuva"],
        "cities": ["Vilnius", "Kaunas", "Klaipeda", "Siauliai", "Panevezys", "Alytus"],
    },
    "luxembourg": {
        "name": "Luxembourg", "jobspy": "luxembourg", "aliases": [],
        "cities": ["Luxembourg City", "Esch-sur-Alzette", "Differdange", "Dudelange",
                   "Ettelbruck", "Diekirch"],
    },
    "malta": {
        "name": "Malta", "jobspy": None, "aliases": [],
        "cities": ["Valletta", "Birkirkara", "Sliema", "Mosta", "Qormi",
                   "Saint Julian's", "Rabat", "Marsa"],
    },
    "netherlands": {
        "name": "Netherlands", "jobspy": "netherlands", "aliases": ["holland", "nederland"],
        "cities": ["Amsterdam", "Rotterdam", "The Hague", "Utrecht", "Eindhoven",
                   "Groningen", "Tilburg", "Almere", "Breda", "Nijmegen", "Enschede",
                   "Haarlem", "Arnhem", "Zaanstad", "Amersfoort", "Apeldoorn",
                   "'s-Hertogenbosch", "Maastricht", "Leiden", "Zwolle", "Delft"],
    },
    "norway": {
        "name": "Norway", "jobspy": "norway", "aliases": ["norge", "noreg"],
        "cities": ["Oslo", "Bergen", "Trondheim", "Stavanger", "Drammen", "Fredrikstad",
                   "Kristiansand", "Tromso", "Sandnes", "Tonsberg", "Sarpsborg",
                   "Alesund", "Bodo", "Hamar", "Larvik", "Skien", "Arendal", "Haugesund"],
    },
    "poland": {
        "name": "Poland", "jobspy": "poland", "aliases": ["polska"],
        "cities": ["Warsaw", "Krakow", "Lodz", "Wroclaw", "Poznan", "Gdansk", "Szczecin",
                   "Bydgoszcz", "Lublin", "Katowice", "Bialystok", "Gdynia", "Rzeszow",
                   "Torun", "Kielce", "Olsztyn", "Gorzow Wielkopolski", "Zielona Gora"],
    },
    "portugal": {
        "name": "Portugal", "jobspy": "portugal", "aliases": [],
        "cities": ["Lisbon", "Porto", "Amadora", "Braga", "Coimbra", "Funchal",
                   "Setubal", "Almada", "Aveiro", "Faro", "Evora", "Guimaraes",
                   "Leiria", "Viseu", "Ponta Delgada"],
    },
    "romania": {
        "name": "Romania", "jobspy": "romania", "aliases": [],
        "cities": ["Bucharest", "Cluj-Napoca", "Timisoara", "Iasi", "Constanta",
                   "Craiova", "Brasov", "Galati", "Ploiesti", "Oradea", "Sibiu", "Arad"],
    },
    "serbia": {
        "name": "Serbia", "jobspy": None, "aliases": ["srbija"],
        "cities": ["Belgrade", "Novi Sad", "Nis", "Kragujevac", "Subotica", "Zrenjanin"],
    },
    "slovakia": {
        "name": "Slovakia", "jobspy": None, "aliases": ["slovensko"],
        "cities": ["Bratislava", "Kosice", "Presov", "Zilina", "Nitra",
                   "Banska Bystrica", "Trnava", "Trencin"],
    },
    "slovenia": {
        "name": "Slovenia", "jobspy": None, "aliases": ["slovenija"],
        "cities": ["Ljubljana", "Maribor", "Kranj", "Celje", "Koper", "Novo Mesto"],
    },
    "spain": {
        "name": "Spain", "jobspy": "spain", "aliases": ["espana"],
        "cities": ["Madrid", "Barcelona", "Valencia", "Seville", "Zaragoza", "Malaga",
                   "Murcia", "Palma de Mallorca", "Las Palmas de Gran Canaria", "Bilbao",
                   "Alicante", "Cordoba", "Valladolid", "Vigo", "Gijon", "A Coruna",
                   "Granada", "Vitoria-Gasteiz", "Elche", "Oviedo", "Santander",
                   "San Sebastian", "Marbella", "Tarragona", "Salamanca"],
    },
    "sweden": {
        "name": "Sweden", "jobspy": "sweden", "aliases": ["sverige"],
        "cities": ["Stockholm", "Gothenburg", "Malmo", "Uppsala", "Linkoping", "Orebro",
                   "Vasteras", "Helsingborg", "Norrkoping", "Umea", "Lund", "Jonkoping",
                   "Sundsvall", "Lulea", "Gavle", "Ostersund", "Karlstad", "Vaxjo",
                   "Halmstad", "Eskilstuna", "Sodertalje"],
    },
    "switzerland": {
        "name": "Switzerland", "jobspy": "switzerland",
        "aliases": ["schweiz", "suisse", "svizzera", "svizra"],
        "cities": ["Zurich", "Geneva", "Basel", "Bern", "Lausanne", "Lucerne",
                   "St. Gallen", "Lugano", "Winterthur", "Zug", "Fribourg",
                   "Neuchatel", "Sion", "Chur", "Schaffhausen", "Biel/Bienne",
                   "Thun", "Baden", "Kreuzlingen", "Rapperswil-Jona"],
    },
    "ukraine": {
        "name": "Ukraine", "jobspy": "ukraine", "aliases": ["ukraina"],
        "cities": ["Kyiv", "Lviv", "Odesa", "Kharkiv", "Dnipro", "Zaporizhzhia",
                   "Vinnytsia", "Ivano-Frankivsk", "Ternopil", "Poltava", "Chernivtsi"],
    },
    "uk": {
        "name": "United Kingdom", "jobspy": "uk",
        "aliases": ["uk", "united kingdom", "england", "scotland", "wales",
                    "northern ireland", "great britain", "britain"],
        "cities": ["London", "Birmingham", "Manchester", "Leeds", "Liverpool",
                   "Sheffield", "Bristol", "Newcastle upon Tyne", "Nottingham",
                   "Leicester", "Coventry", "Cambridge", "Oxford", "Southampton",
                   "Brighton", "Reading", "Milton Keynes", "York", "Bath", "Exeter",
                   "Norwich", "Derby", "Plymouth", "Edinburgh", "Glasgow", "Aberdeen",
                   "Dundee", "Cardiff", "Swansea", "Belfast", "Londonderry"],
    },
}

# Other names/local-language names for cities (used for lookup and local boards)
CITY_LOCAL_ALIASES: dict[str, list[str]] = {
    "Vienna": ["Wien"], "Munich": ["Munchen", "Muenchen"], "Cologne": ["Koln", "Koeln"],
    "Nuremberg": ["Nurnberg"], "Hanover": ["Hannover"], "Dusseldorf": ["Duesseldorf"],
    "Munster": ["Muenster"], "Gothenburg": ["Goteborg"],
    "Zurich": ["Zuerich"], "Geneva": ["Geneve"], "Lucerne": ["Luzern"],
    "Basel": ["Bale"], "Bern": ["Berne"], "Fribourg": ["Freiburg"], "Sion": ["Sitten"],
    "Copenhagen": ["Kobenhavn"], "Aarhus": ["Arhus"],
    "Brussels": ["Bruxelles", "Brussel"], "Antwerp": ["Antwerpen", "Anvers"],
    "Ghent": ["Gent", "Gand"], "Bruges": ["Brugge"], "Liege": ["Luik"],
    "The Hague": ["Den Haag", "'s-Gravenhage"], "'s-Hertogenbosch": ["Den Bosch"],
    "Warsaw": ["Warszawa"], "Krakow": ["Cracow"], "Prague": ["Praha"],
    "Rome": ["Roma"], "Milan": ["Milano"], "Naples": ["Napoli"], "Turin": ["Torino"],
    "Florence": ["Firenze"], "Venice": ["Venezia"], "Genoa": ["Genova"],
    "Lisbon": ["Lisboa"], "Athens": ["Athina"], "Belgrade": ["Beograd"],
    "Kyiv": ["Kiev"], "Odesa": ["Odessa"], "Thessaloniki": ["Salonika"],
}

# JobSpy / Glassdoor country support (Glassdoor only has specific domains)
GLASSDOOR_COUNTRIES = {
    "austria", "belgium", "france", "germany", "ireland", "italy",
    "netherlands", "spain", "switzerland", "uk",
}

# =============================================================================
# SETUP AND SMALL HELPERS
# =============================================================================

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger("jobhunter")

SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = SCRIPT_DIR / "output"

VISIBLE_COLUMNS = [
    "source", "title", "company", "location", "date_posted", "job_url",
    "salary", "is_remote", "emails", "description", "search_term", "search_location",
]
HELPER_COLUMNS = ["_salary_max", "_salary_interval"]
ALL_COLUMNS = VISIBLE_COLUMNS + HELPER_COLUMNS

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": USER_AGENT, "Accept-Language": "en"})


def text(v) -> str:
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def num(v) -> float:
    try:
        f = float(v)
        return f if f == f else float("nan")
    except (TypeError, ValueError):
        return float("nan")


def make_record(**kw) -> dict:
    rec = {c: "" for c in ALL_COLUMNS}
    rec["_salary_max"] = float("nan")
    rec.update(kw)
    return rec


def html_to_text(raw: str) -> str:
    out = BeautifulSoup(raw or "", "html.parser").get_text(" ", strip=True)
    if "<" in out:  # double-escaped HTML
        out = BeautifulSoup(out, "html.parser").get_text(" ", strip=True)
    return out


def slug_col(label: str) -> str:
    return "match_" + re.sub(r"\W+", "_", label).strip("_").lower()


def normalize_key(s: str) -> str:
    """Lowercase, strip accents and punctuation - for matching names/cities."""
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    s = s.lower().replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def detect_language(txt: str) -> str:
    cleaned = re.sub(r"https?://\S+|[#*_`>\[\]()|\-]+", " ", txt or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip()[:1500]
    if len(cleaned) < 40:
        return "unknown"
    try:
        return detect(cleaned)
    except LangDetectException:
        return "unknown"


# =============================================================================
# LOCATION LOOKUP / PROMPTING
# =============================================================================

def _build_location_index():
    countries: dict[str, str] = {}
    cities: dict[str, list[tuple[str, str]]] = defaultdict(list)
    for ckey, info in LOCATION_CATALOGUE.items():
        for nm in [ckey, info["name"], *info.get("aliases", [])]:
            countries[normalize_key(nm)] = ckey
        for city in info["cities"]:
            keys = {normalize_key(city)}
            for alias in CITY_LOCAL_ALIASES.get(city, []):
                keys.add(normalize_key(alias))
            for k in keys:
                if k:
                    cities[k].append((ckey, city))
    return countries, dict(cities)


COUNTRY_INDEX, CITY_INDEX = _build_location_index()
_LOCATION_STOPWORDS = set()
for _ck, _info in LOCATION_CATALOGUE.items():
    for _nm in [_ck, _info["name"], *_info.get("aliases", [])]:
        _LOCATION_STOPWORDS.update(t for t in normalize_key(_nm).split() if len(t) > 2)
    for _city in _info["cities"]:
        for _nm in [_city, *CITY_LOCAL_ALIASES.get(_city, [])]:
            _LOCATION_STOPWORDS.update(t for t in normalize_key(_nm).split() if len(t) > 2)
_LOCATION_STOPWORDS -= {"new", "san", "las", "the", "and", "city", "saint", "st"}

# Country names/aliases (not city names: "reading", "nice", "split" etc. can be
# real words) - kept out of auto-inferred job titles and keywords.
_COUNTRY_NAME_WORDS: set[str] = set()
for _ck, _info in LOCATION_CATALOGUE.items():
    for _nm in [_ck, _info["name"], *_info.get("aliases", [])]:
        _COUNTRY_NAME_WORDS.update(t for t in normalize_key(_nm).split() if len(t) > 1)
_LOCATION_STOPWORDS |= _COUNTRY_NAME_WORDS


# CITY_COORDS: catalogue city -> (latitude, longitude), grouped by country.
CITY_COORDS_BY_COUNTRY: dict[str, dict[str, tuple[float, float]]] = {
    "austria": {
        "Vienna": (48.2085, 16.3721), "Graz": (47.0673, 15.442), "Linz": (48.3064, 14.2861), "Salzburg": (47.7994, 13.044),
        "Innsbruck": (47.2627, 11.3945), "Klagenfurt": (46.6247, 14.3053), "Villach": (46.6103, 13.8558), "St. Polten": (48.2076, 15.6372),
        "Wels": (48.1667, 14.0333), "Bregenz": (47.5031, 9.7471), "Eisenstadt": (47.8456, 16.5233),
    },
    "belgium": {
        "Brussels": (50.8505, 4.3488), "Antwerp": (51.2205, 4.4003), "Ghent": (51.05, 3.7167), "Charleroi": (50.4114, 4.4445),
        "Liege": (50.6337, 5.5675), "Bruges": (51.2089, 3.2242), "Namur": (50.4669, 4.8675), "Leuven": (50.8796, 4.7009),
        "Mons": (50.4541, 3.9523), "Aalst": (50.936, 4.0355), "Mechelen": (51.0257, 4.4776), "Kortrijk": (50.828, 3.2649),
        "Hasselt": (50.9311, 5.3378),
    },
    "bulgaria": {
        "Sofia": (42.6975, 23.3241), "Plovdiv": (42.1539, 24.75), "Varna": (43.2191, 27.9102), "Burgas": (42.5065, 27.4689),
        "Ruse": (43.8487, 25.9534), "Stara Zagora": (42.432, 25.6426), "Pleven": (43.4179, 24.6167),
    },
    "croatia": {
        "Zagreb": (45.8144, 15.978), "Split": (43.5089, 16.4392), "Rijeka": (45.3267, 14.4424), "Osijek": (45.5507, 18.6942),
        "Zadar": (44.1158, 15.2251), "Slavonski Brod": (45.1616, 18.0163), "Pula": (44.8683, 13.8481),
    },
    "cyprus": {
        "Nicosia": (35.1728, 33.354), "Limassol": (34.6841, 33.0379), "Larnaca": (34.9221, 33.6279), "Paphos": (34.7768, 32.4245),
        "Famagusta": (35.1249, 33.9413),
    },
    "czech republic": {
        "Prague": (50.088, 14.4208), "Brno": (49.1952, 16.608), "Ostrava": (49.8347, 18.282), "Plzen": (49.7475, 13.3776),
        "Liberec": (50.7671, 15.0562), "Olomouc": (49.5955, 17.2518), "Ceske Budejovice": (48.9745, 14.4743), "Hradec Kralove": (50.2092, 15.8328),
        "Usti nad Labem": (50.6607, 14.0323), "Pardubice": (50.0408, 15.7766), "Zlin": (49.2264, 17.6706),
    },
    "denmark": {
        "Copenhagen": (55.6759, 12.5655), "Aarhus": (56.1567, 10.2108), "Odense": (55.3959, 10.3883), "Aalborg": (57.048, 9.9187),
        "Esbjerg": (55.4703, 8.4519), "Randers": (56.4607, 10.0364), "Kolding": (55.4904, 9.4722), "Horsens": (55.8607, 9.8503),
        "Vejle": (55.7093, 9.5357), "Roskilde": (55.6415, 12.0803), "Frederiksberg": (55.6794, 12.5346),
    },
    "estonia": {
        "Tallinn": (59.437, 24.7535), "Tartu": (58.3806, 26.7251), "Narva": (59.3772, 28.1903), "Parnu": (58.3859, 24.4971),
        "Viljandi": (58.3632, 25.5916), "Rakvere": (59.3464, 26.3558),
    },
    "finland": {
        "Helsinki": (60.1695, 24.9354), "Espoo": (60.2052, 24.6522), "Vantaa": (60.2941, 25.041), "Tampere": (61.4991, 23.7871),
        "Turku": (60.4515, 22.2687), "Oulu": (65.0124, 25.4682), "Jyvaskyla": (62.2415, 25.7209), "Lahti": (60.9827, 25.6615),
        "Kuopio": (62.8924, 27.677), "Pori": (61.4807, 21.7852), "Vaasa": (63.096, 21.6158), "Joensuu": (62.6012, 29.7632),
        "Lappeenranta": (61.0587, 28.1887), "Seinajoki": (62.7945, 22.8282), "Rovaniemi": (66.499, 25.6887), "Hameenlinna": (60.996, 24.4643),
        "Kotka": (60.4664, 26.9458), "Mikkeli": (61.6886, 27.2723), "Kokkola": (63.8385, 23.1307), "Kajaani": (64.2273, 27.7285),
    },
    "france": {
        "Paris": (48.8534, 2.3488), "Marseille": (43.297, 5.3811), "Lyon": (45.7491, 4.8479), "Toulouse": (43.6043, 1.4437),
        "Nice": (43.7031, 7.2661), "Nantes": (47.2172, -1.5534), "Montpellier": (43.6109, 3.8763), "Strasbourg": (48.5839, 7.7455),
        "Bordeaux": (44.8412, -0.5805), "Lille": (50.6339, 3.0551), "Rennes": (48.1111, -1.6743), "Reims": (49.2653, 4.0285),
        "Le Havre": (49.4935, 0.1079), "Saint-Etienne": (45.4339, 4.39), "Toulon": (43.1244, 5.9284), "Grenoble": (45.1787, 5.7148),
        "Dijon": (47.3134, 5.0139), "Angers": (47.4716, -0.552), "Nimes": (43.8366, 4.3579), "Aix-en-Provence": (43.5283, 5.4497),
        "Clermont-Ferrand": (45.7797, 3.0868), "Le Mans": (48.0021, 0.2025), "Brest": (48.3903, -4.4863), "Tours": (47.3948, 0.704),
        "Orleans": (47.9025, 1.9041), "Rouen": (49.4431, 1.0993), "Metz": (49.1191, 6.1727), "Nancy": (48.6844, 6.185),
        "Perpignan": (42.6976, 2.8954), "Avignon": (43.9483, 4.8089),
    },
    "germany": {
        "Berlin": (52.5244, 13.4105), "Munich": (48.1374, 11.5755), "Hamburg": (53.5507, 9.993), "Cologne": (50.9333, 6.95),
        "Frankfurt": (50.1155, 8.6842), "Stuttgart": (48.7823, 9.177), "Dusseldorf": (51.2232, 6.7793), "Leipzig": (51.3396, 12.3713),
        "Dortmund": (51.5149, 7.466), "Essen": (51.4566, 7.0123), "Bremen": (53.0758, 8.8072), "Dresden": (51.0509, 13.7383),
        "Hanover": (52.3705, 9.7332), "Nuremberg": (49.4542, 11.0775), "Duisburg": (51.4325, 6.7652), "Bochum": (51.4817, 7.2165),
        "Wuppertal": (51.2563, 7.1482), "Bielefeld": (52.0333, 8.5333), "Bonn": (50.7344, 7.0955), "Munster": (51.9624, 7.6257),
        "Karlsruhe": (49.0094, 8.4044), "Mannheim": (49.4891, 8.4669), "Augsburg": (48.3715, 10.8985), "Wiesbaden": (50.086, 8.2444),
        "Aachen": (50.7766, 6.0834), "Freiburg": (47.9959, 7.8522), "Heidelberg": (49.4077, 8.6908), "Kiel": (54.3213, 10.1349),
        "Rostock": (54.0887, 12.1405), "Potsdam": (52.3989, 13.0657),
    },
    "greece": {
        "Athens": (37.9838, 23.7278), "Thessaloniki": (40.6407, 22.9349), "Patras": (38.2462, 21.7351), "Heraklion": (35.3279, 25.1434),
        "Larissa": (39.6285, 22.4211), "Volos": (39.3692, 22.9477), "Rhodes": (36.4356, 28.222), "Ioannina": (39.6634, 20.8519),
        "Chania": (35.5112, 24.0292), "Chalcis": (38.4635, 23.6028), "Piraeus": (37.942, 23.6462),
    },
    "hungary": {
        "Budapest": (47.4984, 19.0404), "Debrecen": (47.5317, 21.6244), "Szeged": (46.253, 20.1482), "Miskolc": (48.1033, 20.7781),
        "Pecs": (46.0762, 18.2281), "Gyor": (47.6833, 17.6351), "Nyiregyhaza": (47.9554, 21.7167), "Kecskemet": (46.9062, 19.6913),
        "Szekesfehervar": (47.19, 18.4103), "Szombathely": (47.2309, 16.6215), "Sopron": (47.685, 16.5905),
    },
    "iceland": {
        "Reykjavik": (64.1355, -21.8954), "Kopavogur": (64.1123, -21.913), "Hafnarfjordur": (64.0671, -21.9377), "Akureyri": (65.6835, -18.0878),
        "Reykjanesbaer": (63.9981, -22.5611),
    },
    "ireland": {
        "Dublin": (53.3331, -6.2489), "Cork": (51.898, -8.4706), "Galway": (53.2724, -9.051), "Limerick": (52.6647, -8.6231),
        "Waterford": (52.2583, -7.1119), "Drogheda": (53.7189, -6.3478), "Dundalk": (54.0, -6.4167), "Kilkenny": (52.6542, -7.2522),
        "Sligo": (54.2697, -8.4694), "Wexford": (52.3342, -6.4575), "Athlone": (53.4228, -7.9372),
    },
    "italy": {
        "Rome": (41.8919, 12.5113), "Milan": (45.4643, 9.1895), "Naples": (40.8522, 14.2681), "Turin": (45.0705, 7.6868),
        "Palermo": (38.1166, 13.3636), "Genoa": (44.4048, 8.9444), "Bologna": (44.4938, 11.3387), "Florence": (43.7792, 11.2463),
        "Catania": (37.4922, 15.0704), "Bari": (41.1207, 16.8698), "Messina": (38.1939, 15.5526), "Padua": (45.408, 11.8859),
        "Verona": (45.4385, 10.9938), "Trieste": (45.6495, 13.7768), "Venice": (45.4371, 12.3326), "Parma": (44.7993, 10.3262),
        "Modena": (44.6478, 10.9254), "Pisa": (43.7085, 10.4036), "Perugia": (43.1122, 12.3888), "Cagliari": (39.2305, 9.1192),
        "Brescia": (45.5356, 10.2147),
    },
    "latvia": {
        "Riga": (56.946, 24.1059), "Daugavpils": (55.8833, 26.5333), "Liepaja": (56.5047, 21.0109), "Jelgava": (56.65, 23.7128),
        "Jurmala": (56.968, 23.7704), "Ventspils": (57.3948, 21.5612),
    },
    "lithuania": {
        "Vilnius": (54.6892, 25.2798), "Kaunas": (54.9016, 23.9091), "Klaipeda": (55.7068, 21.1391), "Siauliai": (55.9333, 23.3167),
        "Panevezys": (55.7319, 24.3598), "Alytus": (54.3957, 24.0389),
    },
    "luxembourg": {
        "Luxembourg City": (49.6098, 6.1327), "Esch-sur-Alzette": (49.4958, 5.9806), "Differdange": (49.5242, 5.8914), "Dudelange": (49.4806, 6.0875),
        "Ettelbruck": (49.8475, 6.1042), "Diekirch": (49.8675, 6.1558),
    },
    "malta": {
        "Valletta": (35.8997, 14.5148), "Birkirkara": (35.8971, 14.4611), "Sliema": (35.9125, 14.5017), "Mosta": (35.9094, 14.4257),
        "Qormi": (35.876, 14.472), "Saint Julian's": (35.9186, 14.4894), "Rabat": (35.8814, 14.3989), "Marsa": (35.8792, 14.4953),
    },
    "netherlands": {
        "Amsterdam": (52.374, 4.8897), "Rotterdam": (51.9225, 4.4792), "The Hague": (52.0767, 4.2986), "Utrecht": (52.0908, 5.1222),
        "Eindhoven": (51.4408, 5.4778), "Groningen": (53.2192, 6.5667), "Tilburg": (51.5555, 5.0913), "Almere": (52.3702, 5.2141),
        "Breda": (51.5866, 4.776), "Nijmegen": (51.8425, 5.8528), "Enschede": (52.2183, 6.8958), "Haarlem": (52.3808, 4.6368),
        "Arnhem": (51.98, 5.9111), "Zaanstad": (52.4531, 4.8136), "Amersfoort": (52.155, 5.3875), "Apeldoorn": (52.21, 5.9694),
        "'s-Hertogenbosch": (51.6992, 5.3042), "Maastricht": (50.8483, 5.6889), "Leiden": (52.1583, 4.4931), "Zwolle": (52.5125, 6.0944),
        "Delft": (52.0067, 4.3556),
    },
    "norway": {
        "Oslo": (59.9127, 10.7461), "Bergen": (60.393, 5.3242), "Trondheim": (63.4305, 10.3951), "Stavanger": (58.9701, 5.7333),
        "Drammen": (59.7439, 10.2045), "Fredrikstad": (59.2181, 10.9298), "Kristiansand": (58.1467, 7.9956), "Tromso": (69.6489, 18.9551),
        "Sandnes": (58.8524, 5.7352), "Tonsberg": (59.2675, 10.4076), "Sarpsborg": (59.2839, 11.1096), "Alesund": (62.4723, 6.1549),
        "Bodo": (67.2827, 14.3751), "Hamar": (60.7945, 11.068), "Larvik": (59.0533, 10.0352), "Skien": (59.2096, 9.609),
        "Arendal": (58.4615, 8.7725), "Haugesund": (59.4138, 5.268),
    },
    "poland": {
        "Warsaw": (52.2298, 21.0118), "Krakow": (50.0614, 19.9366), "Lodz": (51.7706, 19.4739), "Wroclaw": (51.1029, 17.0301),
        "Poznan": (52.4069, 16.9299), "Gdansk": (54.3523, 18.6491), "Szczecin": (53.4289, 14.553), "Bydgoszcz": (53.1235, 18.0076),
        "Lublin": (51.2506, 22.5701), "Katowice": (50.2597, 19.0217), "Bialystok": (53.1333, 23.1643), "Gdynia": (54.5189, 18.5319),
        "Rzeszow": (50.0413, 21.999), "Torun": (53.0138, 18.5981), "Kielce": (50.8703, 20.6275), "Olsztyn": (53.7838, 20.4927),
        "Gorzow Wielkopolski": (52.7337, 15.225), "Zielona Gora": (51.9355, 15.5064),
    },
    "portugal": {
        "Lisbon": (38.7251, -9.1498), "Porto": (41.1485, -8.611), "Amadora": (38.7538, -9.2308), "Braga": (41.5514, -8.4231),
        "Coimbra": (40.2069, -8.42), "Funchal": (32.6657, -16.9255), "Setubal": (38.5244, -8.8882), "Almada": (38.679, -9.1569),
        "Aveiro": (40.6457, -8.6464), "Faro": (37.0187, -7.9272), "Evora": (38.5659, -7.904), "Guimaraes": (41.4444, -8.2962),
        "Leiria": (39.7436, -8.8071), "Viseu": (40.6617, -7.909), "Ponta Delgada": (37.7395, -25.6687),
    },
    "romania": {
        "Bucharest": (44.4323, 26.1063), "Cluj-Napoca": (46.7667, 23.6), "Timisoara": (45.7537, 21.2257), "Iasi": (47.1667, 27.6),
        "Constanta": (44.1807, 28.6343), "Craiova": (44.3167, 23.8), "Brasov": (45.6486, 25.6061), "Galati": (45.4369, 28.0503),
        "Ploiesti": (44.95, 26.0167), "Oradea": (47.0458, 21.9183), "Sibiu": (45.8, 24.15), "Arad": (46.1833, 21.3167),
    },
    "serbia": {
        "Belgrade": (44.804, 20.4651), "Novi Sad": (45.2517, 19.8369), "Nis": (43.3247, 21.9033), "Kragujevac": (44.0167, 20.9167),
        "Subotica": (46.1, 19.6667), "Zrenjanin": (45.3836, 20.3819),
    },
    "slovakia": {
        "Bratislava": (48.1482, 17.1067), "Kosice": (48.7144, 21.258), "Presov": (48.9992, 21.2355), "Zilina": (49.2231, 18.7394),
        "Nitra": (48.3076, 18.0845), "Banska Bystrica": (48.7395, 19.1493), "Trnava": (48.3777, 17.586), "Trencin": (48.8945, 18.0444),
    },
    "slovenia": {
        "Ljubljana": (46.0511, 14.5051), "Maribor": (46.5558, 15.6459), "Kranj": (46.2389, 14.3556), "Celje": (46.2309, 15.2604),
        "Koper": (45.5482, 13.7296), "Novo Mesto": (45.804, 15.1689),
    },
    "spain": {
        "Madrid": (40.4165, -3.7026), "Barcelona": (41.3888, 2.159), "Valencia": (39.4739, -0.3797), "Seville": (37.3828, -5.9732),
        "Zaragoza": (41.6561, -0.8773), "Malaga": (36.7202, -4.4203), "Murcia": (37.987, -1.13), "Palma de Mallorca": (39.5694, 2.6502),
        "Las Palmas de Gran Canaria": (28.1018, -15.4157), "Bilbao": (43.2627, -2.9253), "Alicante": (38.3452, -0.4815), "Cordoba": (37.8916, -4.7728),
        "Valladolid": (41.6554, -4.7235), "Vigo": (42.2328, -8.7226), "Gijon": (43.5357, -5.6615), "A Coruna": (43.3713, -8.396),
        "Granada": (37.1882, -3.6067), "Vitoria-Gasteiz": (42.85, -2.6727), "Elche": (38.2622, -0.7011), "Oviedo": (43.3603, -5.8448),
        "Santander": (43.4659, -3.8049), "San Sebastian": (43.3128, -1.975), "Marbella": (36.5154, -4.8858), "Tarragona": (41.1191, 1.2454),
        "Salamanca": (40.4297, -3.6797),
    },
    "sweden": {
        "Stockholm": (59.3294, 18.0687), "Gothenburg": (57.7072, 11.9668), "Malmo": (55.6059, 13.0007), "Uppsala": (59.8588, 17.6389),
        "Linkoping": (58.4109, 15.6216), "Orebro": (59.2741, 15.2066), "Vasteras": (59.6162, 16.5528), "Helsingborg": (56.0467, 12.6944),
        "Norrkoping": (58.5942, 16.1826), "Umea": (63.8284, 20.2597), "Lund": (55.7058, 13.1932), "Jonkoping": (57.7814, 14.1562),
        "Sundsvall": (62.3913, 17.3063), "Lulea": (65.5841, 22.1547), "Gavle": (60.6745, 17.1417), "Ostersund": (63.1792, 14.6357),
        "Karlstad": (59.3793, 13.5036), "Vaxjo": (56.8777, 14.8091), "Halmstad": (56.6745, 12.8568), "Eskilstuna": (59.3666, 16.5077),
        "Sodertalje": (59.1955, 17.6253),
    },
    "switzerland": {
        "Zurich": (47.3667, 8.55), "Geneva": (46.2022, 6.1457), "Basel": (47.5584, 7.5733), "Bern": (46.9481, 7.4474),
        "Lausanne": (46.516, 6.6328), "Lucerne": (47.0505, 8.3064), "St. Gallen": (47.4239, 9.3748), "Lugano": (46.0101, 8.96),
        "Winterthur": (47.5056, 8.7241), "Zug": (47.1724, 8.5175), "Fribourg": (46.8024, 7.1513), "Neuchatel": (46.9918, 6.931),
        "Sion": (46.2274, 7.3556), "Chur": (46.8499, 9.5329), "Schaffhausen": (47.6973, 8.6349), "Biel/Bienne": (47.1371, 7.2461),
        "Thun": (46.7512, 7.6217), "Baden": (47.4733, 8.3059), "Kreuzlingen": (47.6505, 9.175), "Rapperswil-Jona": (47.2266, 8.8184),
    },
    "ukraine": {
        "Kyiv": (50.4547, 30.5238), "Lviv": (49.8383, 24.0232), "Odesa": (46.4857, 30.7438), "Kharkiv": (49.9818, 36.2548),
        "Dnipro": (48.4666, 35.0407), "Zaporizhzhia": (47.8517, 35.1171), "Vinnytsia": (49.2322, 28.4687), "Ivano-Frankivsk": (48.9231, 24.7125),
        "Ternopil": (49.554, 25.5907), "Poltava": (49.5892, 34.5537), "Chernivtsi": (48.2904, 25.9324),
    },
    "uk": {
        "London": (51.5085, -0.1257), "Birmingham": (52.4814, -1.8998), "Manchester": (53.4809, -2.2374), "Leeds": (53.7965, -1.5478),
        "Liverpool": (53.4106, -2.9779), "Sheffield": (53.383, -1.4659), "Bristol": (51.4552, -2.5966), "Newcastle upon Tyne": (54.9733, -1.614),
        "Nottingham": (52.9536, -1.1505), "Leicester": (52.6386, -1.1317), "Coventry": (52.4066, -1.5122), "Cambridge": (52.2, 0.1167),
        "Oxford": (51.7522, -1.256), "Southampton": (50.904, -1.4043), "Brighton": (50.8284, -0.1395), "Reading": (51.4562, -0.9711),
        "Milton Keynes": (52.0417, -0.7558), "York": (53.9576, -1.0827), "Bath": (51.3751, -2.3617), "Exeter": (50.7236, -3.5275),
        "Norwich": (52.6278, 1.2983), "Derby": (52.9228, -1.4766), "Plymouth": (50.3715, -4.143), "Edinburgh": (55.9521, -3.1965),
        "Glasgow": (55.8651, -4.2576), "Aberdeen": (57.1437, -2.0981), "Dundee": (56.4691, -2.9749), "Cardiff": (51.48, -3.18),
        "Swansea": (51.6208, -3.9432), "Belfast": (54.5968, -5.9254), "Londonderry": (54.9981, -7.3093),
    },
}

# NEARBY_PLACES: towns/suburbs near the catalogue cities (same country), used
# ONLY to widen a city search when --within KM is given (commute ring).
NEARBY_PLACES_BY_COUNTRY: dict[str, dict[str, tuple[float, float]]] = {
    "austria": {
        "Alsergrund": (48.2232, 16.3551), "Baden": (48.007, 16.234), "Dornbirn": (47.4143, 9.7419), "Eggenberg": (47.07, 15.3987),
        "Feldkirch": (47.2364, 9.5973), "Geidorf": (47.0839, 15.444), "Gries": (47.0624, 15.4242), "Hötting": (47.2681, 11.3687),
        "Innere Stadt": (48.2091, 16.3713), "Jakomini": (47.0544, 15.4498), "Josefstadt": (48.2124, 16.3455), "Klagenfurt am Wörthersee": (46.6247, 14.3053),
        "Landstraße": (48.2019, 16.3879), "Lend": (47.0826, 15.4159), "Lustenau": (47.4264, 9.6585), "Mariahilf": (48.1957, 16.3522),
        "Mödling": (48.0861, 16.2892), "Neubau": (48.2017, 16.3471), "Pradl": (47.2654, 11.4152), "Sankt Leonhard": (47.0692, 15.4578),
        "Sankt Martin": (46.6167, 14.2833), "Sankt Peter": (46.6298, 14.3402), "Sankt Pölten": (48.2076, 15.6372), "Steyr": (48.0427, 14.4213),
        "Wiener Neustadt": (47.8049, 16.232), "Wilten": (47.2583, 11.3881),
    },
    "belgium": {
        "Anderlecht": (50.8362, 4.3145), "Berchem": (51.1902, 4.4326), "Beringen": (51.0495, 5.2261), "Beveren": (51.2119, 4.2563),
        "Borgerhout": (51.2096, 4.4354), "Braine-l'Alleud": (50.6836, 4.3678), "Brasschaat": (51.2912, 4.4918), "Dendermonde": (51.0287, 4.1011),
        "Deurne": (51.2213, 4.466), "Dilbeek": (50.848, 4.2597), "Etterbeek": (50.8327, 4.3883), "Evere": (50.8744, 4.399),
        "Forest": (50.8168, 4.3277), "Genk": (50.965, 5.5008), "Grimbergen": (50.9341, 4.3721), "Heist-op-den-Berg": (51.0754, 4.7283),
        "Herstal": (50.6641, 5.6235), "Ixelles": (50.8333, 4.3667), "Jette": (50.8731, 4.3342), "La Louvière": (50.4866, 4.1879),
        "Lokeren": (51.1036, 3.9934), "Maasmechelen": (50.9654, 5.6945), "Merksem": (51.2462, 4.449), "Molenbeek-Saint-Jean": (50.8499, 4.3125),
        "Mouscron": (50.745, 3.2064), "Ostend": (51.2155, 2.927), "Roeselare": (50.9465, 3.1227), "Saint-Gilles": (50.8276, 4.3439),
        "Schaerbeek": (50.8693, 4.3774), "Seraing": (50.5836, 5.5011), "Sint-Niklaas": (51.1651, 4.1437), "Sint-Truiden": (50.8168, 5.1865),
        "Tournai": (50.6071, 3.3893), "Turnhout": (51.3225, 4.9447), "Uccle": (50.8023, 4.3394), "Verviers": (50.5891, 5.8624),
        "Vilvoorde": (50.9281, 4.4294), "Waregem": (50.889, 3.4276), "Wilrijk": (51.1673, 4.3951), "Woluwe-Saint-Lambert": (50.8439, 4.4291),
    },
    "bulgaria": {
        "Asenovgrad": (42.0167, 24.8667), "Asparuhovo": (43.1807, 27.8882), "Aytos": (42.7032, 27.2546), "Botevgrad": (42.908, 23.7927),
        "Dimitrovgrad": (42.05, 25.6), "Dobrich": (43.5649, 27.8314), "Dupnitsa": (42.2648, 23.1172), "Gabrovo": (42.8742, 25.3182),
        "Haskovo": (41.9342, 25.5556), "Karlovo": (42.6333, 24.8), "Kazanlak": (42.6167, 25.4), "Lovech": (43.1323, 24.7176),
        "Nova Zagora": (42.4833, 26.0167), "Pazardzhik": (42.1993, 24.3332), "Pernik": (42.5967, 23.0332), "Razgrad": (43.5333, 26.5185),
        "Samokov": (42.3385, 23.5581), "Sevlievo": (43.023, 25.1036), "Svishtov": (43.6187, 25.3503), "Troyan": (42.8943, 24.7159),
    },
    "croatia": {
        "Centar": (45.8131, 15.9775), "Karlovac": (45.4917, 15.55), "Sesvete": (45.8311, 16.1164), "Sisak": (45.4661, 16.3775),
        "Solin": (43.5432, 16.4931), "Velika Gorica": (45.7125, 16.0756), "Vinkovci": (45.2883, 18.8047), "Vukovar": (45.3516, 19.0023),
        "Šibenik": (43.7343, 15.8942),
    },
    "cyprus": {
        "Aglantziá": (35.1542, 33.3964), "Aradíppou": (34.9478, 33.5881), "Kyrenia": (35.3363, 33.3173), "Káto Lakatámeia": (35.1176, 33.3254),
        "Káto Polemídia": (34.6972, 32.9932), "Mórfou": (35.1987, 32.9934), "Protaras": (35.0125, 34.0583), "Stróvolos": (35.1487, 33.3338),
        "Égkomi": (35.1627, 33.8832),
    },
    "czech republic": {
        "Brno střed": (49.1934, 16.6071), "Chodov": (50.0367, 14.5044), "Chomutov": (50.4605, 13.4178), "Děčín": (50.7822, 14.2148),
        "Frýdek-Místek": (49.6833, 18.35), "Havířov": (49.7798, 18.4369), "Hlubočepy": (50.0436, 14.4016), "Holešovice": (50.1047, 14.4495),
        "Horní Měcholupy": (50.05, 14.5667), "Hostivař": (50.0486, 14.5244), "Háje": (50.0361, 14.5267), "Jablonec nad Nisou": (50.7243, 15.1711),
        "Karviná": (49.854, 18.5417), "Kladno": (50.1473, 14.1029), "Kolín": (50.0281, 15.1998), "Kroměříž": (49.2978, 17.3931),
        "Královské Vinohrady": (50.0744, 14.4437), "Krč": (50.0416, 14.4457), "Libeň": (50.1082, 14.4746), "Mladá Boleslav": (50.4113, 14.9032),
        "Modřany": (50.0112, 14.4096), "Most": (50.503, 13.6362), "Nové Město": (50.0783, 14.4209), "Nusle": (50.0646, 14.4399),
        "Opava": (49.9387, 17.9026), "Orlová": (49.8453, 18.4301), "Pilsen": (49.7475, 13.3776), "Prosek": (50.119, 14.499),
        "Prostějov": (49.4719, 17.1118), "Písek": (49.3088, 14.1475), "Přerov": (49.4551, 17.4509), "Příbram": (49.6899, 14.0104),
        "Smíchov": (50.072, 14.4041), "Staré Strašnice": (50.0765, 14.5104), "Starý Bohumín": (49.9169, 18.3362), "Stodůlky": (50.05, 14.3167),
        "Teplice": (50.6404, 13.8245), "Trutnov": (50.561, 15.9127), "Tábor": (49.4144, 14.6578), "Třebíč": (49.2149, 15.8817),
        "Třinec": (49.6776, 18.6708), "Vršovice": (50.0673, 14.4603), "Znojmo": (48.8555, 16.0488), "Záběhlice": (50.0573, 14.5038),
        "Česká Lípa": (50.6855, 14.5376), "Žižkov": (50.0833, 14.45),
    },
    "denmark": {
        "Albertslund": (55.6569, 12.3638), "Allerød": (55.8704, 12.3574), "Avedøre": (55.6272, 12.4564), "Ballerup": (55.7317, 12.3633),
        "Birkerød": (55.8476, 12.4279), "Brøndbyvester": (55.6455, 12.4101), "Charlottenlund": (55.7524, 12.5745), "Farum": (55.8086, 12.3607),
        "Fredericia": (55.5657, 9.7526), "Frederikshavn": (57.4407, 10.5366), "Glostrup": (55.6666, 12.4038), "Greve Strand": (55.5833, 12.3),
        "Haderslev": (55.2494, 9.4877), "Hedensted": (55.7704, 9.7011), "Helsingør": (56.0361, 12.6136), "Herning": (56.1362, 8.9766),
        "Hillerød": (55.9279, 12.3008), "Hjørring": (57.4642, 9.9823), "Holbæk": (55.7175, 11.7128), "Hvidovre": (55.643, 12.4771),
        "Hørsholm": (55.881, 12.5011), "Klinteby Frihed": (55.197, 11.596), "Køge": (55.458, 12.1821), "Næstved": (55.2299, 11.7609),
        "Nørresundby": (57.0588, 9.9228), "Ringsted": (55.4426, 11.7901), "Rødovre": (55.6806, 12.4537), "Silkeborg": (56.1697, 9.5451),
        "Slagelse": (55.4028, 11.3546), "Svendborg": (55.0598, 10.6068), "Taastrup": (55.6501, 12.3016), "Valby": (55.6661, 12.5139),
        "Vanløse": (55.6836, 12.4871), "Viborg": (56.4532, 9.402), "Viby": (56.1226, 10.1515),
    },
    "estonia": {
        "Kesklinn": (59.4355, 24.7575), "Kohtla-Järve": (59.3986, 27.2731), "Kristiine": (59.415, 24.7092), "Lasnamäe": (59.4336, 24.8602),
        "Mustamäe": (59.4048, 24.6812), "Pirita": (59.469, 24.838), "Põhja-Tallinn": (59.449, 24.6981),
    },
    "finland": {
        "Espoonlahti": (60.1505, 24.6531), "Haaga": (60.2213, 24.8976), "Hervanta": (61.4479, 23.853), "Hollola": (61.0, 25.5),
        "Hyvinge": (60.6333, 24.8667), "Imatra": (61.1718, 28.7524), "Järvenpää": (60.4737, 25.0899), "Kaarina": (60.4072, 22.369),
        "Kauniainen": (60.2167, 24.7333), "Kallio": (60.1843, 24.9503), "Kangasala": (61.4638, 24.076), "Karhula": (60.5216, 26.9312),
        "Kerava": (60.4034, 25.105),
        "Kirkkonummi": (60.1238, 24.4385), "Klaukkala": (60.3824, 24.751), "Kouvola": (60.8667, 26.7), "Laajasalo": (60.1752, 25.0309),
        "Lauttasaari": (60.159, 24.868), "Lempäälä": (61.3167, 23.75), "Lieto": (60.5103, 22.4618), "Lohja": (60.2486, 24.0653),
        "Matinkylä": (60.1589, 24.7424), "Mellunkylä": (60.2336, 25.0995), "Munkkiniemi": (60.1986, 24.8777), "Mäntsälä": (60.6333, 25.3167),
        "Naantali": (60.4674, 22.0243), "Nokia": (61.4667, 23.5), "Nurmijärvi": (60.4641, 24.8073), "Olari": (60.1724, 24.7271),
        "Pirkkala": (61.4612, 23.6323), "Pohjois-Hervanta": (61.4535, 23.8474), "Porvoo": (60.3923, 25.6651), "Raahe": (64.6833, 24.4833),
        "Raisio": (60.4859, 22.1689), "Rauma": (61.1272, 21.5113), "Riihimäki": (60.7377, 24.7773), "Salo": (60.3833, 23.1333),
        "Sastamala": (61.3494, 22.9093), "Sibbo": (60.3775, 25.2691), "Siilinjärvi": (63.0833, 27.6667), "Suurmetsä": (60.2696, 25.054),
        "Suutarila": (60.28, 25.0176), "Taka-Töölö": (60.1843, 24.9195), "Tuusula": (60.4037, 25.0264), "Valkeakoski": (61.2642, 24.0312),
        "Vartiokylä": (60.218, 25.0957), "Vihti": (60.417, 24.3196), "Vuosaari": (60.2096, 25.142), "Ylöjärvi": (61.5563, 23.5961),
    },
    "france": {
        "Antibes": (43.5813, 7.1249), "Antony": (48.7533, 2.2967), "Argenteuil": (48.9479, 2.2474), "Asnières-sur-Seine": (48.9167, 2.2833),
        "Aubervilliers": (48.9167, 2.3833), "Aulnay-sous-Bois": (48.9381, 2.494), "Boulogne-Billancourt": (48.8355, 2.2413), "Caen": (49.1859, -0.3591),
        "Cannes": (43.5513, 7.0127), "Cergy-Pontoise": (49.0389, 2.0781), "Chambéry": (45.5663, 5.9208), "Champigny-sur-Marne": (48.8164, 2.4937),
        "Colombes": (48.9188, 2.254), "Courbevoie": (48.8967, 2.2567), "Créteil": (48.7927, 2.4657), "Drancy": (48.9258, 2.4453),
        "Folie Méricourt": (48.8663, 2.3714), "Gare": (48.8334, 2.3751), "Hôpital Saint-Louis": (48.8772, 2.3669), "Issy-les-Moulineaux": (48.821, 2.2772),
        "Juan-les-Pins": (43.5695, 7.1131), "La Blancarde": (43.3005, 5.4056), "La Pomme": (43.2899, 5.4415), "La Seyne-sur-Mer": (43.1032, 5.8782),
        "Le Camas": (43.2947, 5.3941), "Les Moulins": (43.6752, 7.2046), "Levallois-Perret": (48.8939, 2.2886), "Maison Blanche": (48.8259, 2.3508),
        "Marne La Vallée": (48.8358, 2.6424), "Mazargues": (43.2462, 5.3979), "Montreuil": (48.8642, 2.4432), "Mérignac": (44.8425, -0.6451),
        "Nanterre": (48.892, 2.2067), "Neuilly-sur-Seine": (48.8846, 2.2696), "Noisy-le-Grand": (48.8498, 2.5627), "Plaine du Var": (43.6825, 7.2018),
        "Porte Saint-Denis": (48.8736, 2.352), "Porte Saint-Martin": (48.8715, 2.3601), "Quimper": (47.996, -4.0979), "Roquette": (48.858, 2.3815),
        "Roubaix": (50.6942, 3.1746), "Rueil-Malmaison": (48.8765, 2.1897), "Saint-Ambroise": (48.8617, 2.3754), "Saint-Barthélémy": (43.331, 5.4024),
        "Saint-Denis": (48.9356, 2.3539), "Saint-Loup": (43.2777, 5.4313), "Saint-Maur-des-Fossés": (48.794, 2.4932), "Saint-Nazaire": (47.2751, -2.2179),
        "Saint-Quentin-en-Yvelines": (48.7719, 2.0189), "Saint-Roch": (43.7149, 7.2919), "Tourcoing": (50.7239, 3.1612), "Versailles": (48.8036, 2.1342),
        "Villeneuve-d'Ascq": (50.6167, 3.1666), "Villeurbanne": (45.766, 4.8795), "Vitry-sur-Seine": (48.7872, 2.4033),
    },
    "germany": {
        "Altona": (53.55, 9.9333), "Aplerbeck": (51.4833, 7.55), "Babelsberg": (52.3925, 13.1065), "Bemerode": (52.35, 9.8333),
        "Bergisch Gladbach": (50.9856, 7.133), "Biebrich": (50.0415, 8.2488), "Bilderstöckchen": (50.9698, 6.93), "Blasewitz": (51.053, 13.7983),
        "Bochum-Werne": (51.488, 7.3122), "Bockum": (51.347, 6.6159), "Bogenhausen": (48.1522, 11.6159), "Bonn Hardtberg": (50.704, 7.054),
        "Bottrop": (51.5239, 6.9285), "Braunschweig": (52.2659, 10.5267), "Bremerhaven": (53.5536, 8.5755), "Buer": (51.5774, 7.0518),
        "Burglesum": (53.1653, 8.6887), "Darmstadt": (49.8717, 8.6503), "Deutz": (50.9346, 6.9749), "Dotzheim": (50.0744, 8.195),
        "Düsseldorf-Pempelfort": (51.2381, 6.7868), "Eimsbüttel": (53.5742, 9.9568), "Erlangen": (49.591, 11.0078), "Eving": (51.5518, 7.4809),
        "Fennpfuhl": (52.5292, 13.4727), "Frankfurt am Main": (50.1155, 8.6842), "Friedrichshain": (52.5156, 13.4548), "Fürth": (49.4759, 10.9886),
        "Gallus": (50.1004, 8.6295), "Gartenstadt": (49.4594, 8.4038), "Gelsenkirchen": (51.5051, 7.0965), "Gera": (50.8803, 12.0819),
        "Gesundbrunnen": (52.5504, 13.3914), "Gohlis": (51.366, 12.367), "Gonsenheim": (50.0017, 8.1965), "Gütersloh": (51.9069, 8.3785),
        "Hagen": (51.3608, 7.4717), "Halle (Saale)": (51.4816, 11.9795), "Hamm": (51.6803, 7.8209), "Harpen": (51.4982, 7.2883),
        "Harvestehude": (53.5782, 9.9889), "Heilbronn": (49.1399, 9.2205), "Herne": (51.5388, 7.2257), "Hildesheim": (52.1508, 9.9511),
        "Hochfeld": (51.4194, 6.7546), "Hoheluft-Ost": (53.584, 9.9758), "Huckarde": (51.5321, 7.4151), "Humboldtkolonie": (50.9318, 6.9947),
        "Hörde": (51.4837, 7.5003), "Ingolstadt": (48.7651, 11.4237), "Kaiserslautern": (49.443, 7.7716), "Kalk": (50.9401, 7.0061),
        "Kladow": (52.4542, 13.1445), "Koblenz": (50.3536, 7.5788), "Krefeld": (51.3364, 6.5538), "Kreuzberg": (52.4997, 13.4034),
        "Kröpeliner-Tor-Vorstadt": (54.0885, 12.1154), "Langendreer": (51.4602, 7.3258), "Leuben": (51.0112, 13.8203), "Leverkusen": (51.0303, 6.9843),
        "Linden": (52.3645, 9.7116), "Loschwitz": (51.0539, 13.8139), "Ludwigshafen am Rhein": (49.4812, 8.4464), "Lübeck": (53.8689, 10.6873),
        "Mainz": (49.9819, 8.2801), "Meiderich": (51.4667, 6.7667), "Misburg": (52.3901, 9.852), "Moers": (51.4534, 6.6326),
        "Mönchengladbach": (51.1854, 6.4417), "Mülheim": (51.4322, 6.8797), "Neuehrenfeld": (50.9575, 6.9361), "Neuss": (51.1981, 6.685),
        "Niederrad": (50.0831, 8.6285), "Nippes": (50.9654, 6.9531), "Oberhausen": (51.4781, 6.8625), "Offenbach": (50.1006, 8.7665),
        "Oldenburg": (53.1404, 8.2148), "Osnabrück": (52.2741, 8.0506), "Paderborn": (51.7191, 8.7544), "Pasing": (48.1415, 11.456),
        "Pforzheim": (48.8844, 8.6989), "Prenzlauer Berg": (52.5388, 13.4244), "Querenburg": (51.4522, 7.2663), "Recklinghausen": (51.6138, 7.1974),
        "Remscheid": (51.1798, 7.1925), "Reutlingen": (48.4914, 9.2043), "Rheinhausen": (51.4006, 6.7119), "Rotherbaum": (53.5671, 9.981),
        "Salzgitter": (52.157, 10.4154), "Scharnhorst": (51.5492, 7.5391), "Solingen": (51.1734, 7.0845), "St. Pauli": (53.557, 9.964),
        "Stern": (52.3834, 13.1387), "Stuttgart Feuerbach": (48.8087, 9.1572), "Stuttgart Mühlhausen": (48.8423, 9.2303), "Stuttgart-Ost": (48.7836, 9.2103),
        "Treptow": (52.4938, 13.4447), "Uerdingen": (51.3548, 6.6392), "Unterkrozingen": (47.9193, 7.6905), "Wersten": (51.1846, 6.8125),
        "Zehlendorf": (52.4333, 13.25), "Äußere Neustadt": (51.0686, 13.7559),
    },
    "greece": {
        "Acharnés": (38.0833, 23.7333), "Agios Dimitrios": (37.9333, 23.7333), "Agrínio": (38.6214, 21.4078), "Agía Paraskeví": (38.0167, 23.8333),
        "Aigáleo": (37.9833, 23.6833), "Chalkída": (38.4635, 23.6028), "Chaïdári": (38.0114, 23.666), "Elefthério - Kordelió": (40.6639, 22.8969),
        "Fylí": (38.1024, 23.669), "Galátsi": (38.0167, 23.75), "Glyfáda": (37.8629, 23.758), "Ilioúpoli": (37.9315, 23.7678),
        "Irákleio": (38.0528, 23.7652), "Irákleion": (35.3279, 25.1434), "Kalamariá": (40.5825, 22.9503), "Kallithéa": (37.95, 23.7),
        "Kateríni": (40.2696, 22.5061), "Keratsíni": (37.9625, 23.6197), "Khalándrion": (38.0237, 23.8007), "Kifisiá": (38.0744, 23.8111),
        "Korydallós": (37.9847, 23.6471), "Lagkadás": (40.75, 23.0667), "Lárisa": (39.6285, 22.4211), "Maroúsi": (38.05, 23.8),
        "Néa Ionía": (38.0357, 23.7573), "Néa Smýrni": (37.945, 23.7142), "Níkaia": (37.9667, 23.65), "Palaió Fáliro": (37.9281, 23.701),
        "Peristéri": (38.0154, 23.6919), "Petroúpolis": (38.0419, 23.6849), "Políchni": (40.6667, 22.9488), "Pylaía": (40.5992, 22.9861),
        "Pátra": (38.2462, 21.7351), "Stavroúpoli": (40.6694, 22.9381), "Sykiés": (40.6494, 22.9508), "Tríkala": (39.5549, 21.7684),
        "Výronas": (37.9611, 23.753), "Zográfos": (37.9757, 23.7691), "Álimos": (37.9103, 23.7236), "Évosmos": (40.6706, 22.9083),
        "Ílion": (38.0333, 23.7),
    },
    "hungary": {
        "Baja": (46.183, 18.9531), "Buda": (47.5, 19.0333), "Budapest I. kerület": (47.4971, 19.0396), "Budapest V. kerület": (47.4996, 19.0511),
        "Budapest VI. kerület": (47.5037, 19.0658), "Budapest XII. kerület": (47.4919, 19.0149), "Budaörs": (47.4618, 18.9584), "Cegléd": (47.1727, 19.7995),
        "Diósgyőr": (48.1, 20.6833), "Dombóvár": (46.3766, 18.137), "Dunakeszi": (47.6364, 19.1386), "Dunaújváros": (46.9648, 18.9397),
        "Eger": (47.9027, 20.3733), "Esztergom": (47.7928, 18.7415), "Gyál": (47.3845, 19.2214), "Gödöllő": (47.5966, 19.3551),
        "Hajdúböszörmény": (47.6667, 21.5167), "Hajdúszoboszló": (47.45, 21.4), "Hódmezővásárhely": (46.4167, 20.3333), "Kaposvár": (46.3667, 17.8),
        "Karcag": (47.3167, 20.9333), "Kazincbarcika": (48.25, 20.6333), "Kiskunfélegyháza": (46.7121, 19.8446), "Kiskunhalas": (46.434, 19.4848),
        "Komló": (46.1928, 18.2649), "Makó": (46.2167, 20.4833), "Monor": (47.3513, 19.4473), "Mosonmagyaróvár": (47.8679, 17.2699),
        "Nagykőrös": (47.0342, 19.7786), "Naphegy": (47.4884, 19.0254), "Orosháza": (46.5667, 20.6667), "Oroszlány": (47.4867, 18.3122),
        "Pápa": (47.33, 17.4674), "Siófok": (46.9041, 18.058), "Szekszárd": (46.3472, 18.7119), "Szentendre": (47.6694, 19.0756),
        "Szentes": (46.6583, 20.2608), "Szigetszentmiklós": (47.3438, 19.0434), "Szolnok": (47.1807, 20.1984), "Tata": (47.6529, 18.3184),
        "Tatabánya": (47.5925, 18.381), "Veszprém": (47.0933, 17.9115), "Vác": (47.7759, 19.1361), "Várpalota": (47.1994, 18.1395),
        "Zalaegerszeg": (46.837, 16.844), "Érd": (47.3949, 18.9136), "Ózd": (48.2167, 20.3), "Újszeged": (46.2475, 20.1657),
    },
    "iceland": {
        "Hafnarfjörður": (64.0671, -21.9377),
    },
    "ireland": {
        "An Muileann gCearr": (53.5247, -7.3385), "Balbriggan": (53.6085, -6.1831), "Bray": (53.2028, -6.0983), "Carlow": (52.8408, -6.9261),
        "Celbridge": (53.3417, -6.5442), "Donaghmede": (53.3984, -6.1618), "Douglas": (51.8744, -8.435), "Droichead Nua": (53.1819, -6.7967),
        "Dún Laoghaire": (53.294, -6.1359), "Ennis": (52.8436, -8.9864), "Greystones": (53.1408, -6.0631), "Naas": (53.2158, -6.6669),
        "Navan": (53.6528, -6.6814), "Portlaoise": (53.0344, -7.2998), "Sandyford": (53.2747, -6.2253), "South Dublin": (53.2903, -6.3415),
        "Swords": (53.4597, -6.2181), "Tallaght": (53.2859, -6.3734), "Templeogue": (53.2953, -6.3089),
    },
    "italy": {
        "Altamura": (40.8266, 16.5495), "Andria": (41.2312, 16.298), "Aprilia": (41.5945, 12.6542), "Arcella": (45.4218, 11.8875),
        "Arezzo": (43.4628, 11.8807), "Asti": (44.9016, 8.2075), "Aurora": (45.0807, 7.6873), "Barletta": (41.3143, 16.2816),
        "Bergamo": (45.696, 9.6672), "Brera": (45.4715, 9.1876), "Busto Arsizio": (45.6113, 8.8491), "Campo di Marte": (43.7769, 11.2771),
        "Carpi": (44.7824, 10.8777), "Casal Bertone": (41.8982, 12.5341), "Casal de' Pazzi": (41.9288, 12.5658), "Caserta": (41.0726, 14.3323),
        "Casoria": (40.9075, 14.293), "Chinatown": (45.4817, 9.1752), "Cinisello Balsamo": (45.5582, 9.2149), "Circoiscrizione I": (45.0664, 7.6868),
        "Circoiscrizione VII": (45.0782, 7.6972), "Como": (45.8082, 9.0832), "Cremona": (45.1332, 10.0213), "Duomo": (45.463, 9.1873),
        "Esquilino": (41.8993, 12.5139), "Ferrara": (44.838, 11.6206), "Fiumicino": (41.7709, 12.2366), "Fuorigrotta": (40.8333, 14.2),
        "Giardinetti-Tor Vergata": (41.8531, 12.6185), "Giugliano in Campania": (40.9285, 14.202), "Guidonia Montecelio": (41.9936, 12.7224), "Imola": (44.3592, 11.7132),
        "Latina": (41.4661, 12.9043), "Lido di Ostia": (41.7321, 12.2765), "Livorno": (43.5443, 10.3262), "Lucca": (43.8437, 10.5045),
        "Magenta - S. Vittore": (45.4639, 9.1707), "Mestre": (45.4917, 12.2454), "Montecalvario": (40.8444, 14.2455), "Monza": (45.58, 9.2725),
        "Novara": (45.4469, 8.6212), "Pendino": (40.8471, 14.2632), "Piacenza": (45.0524, 9.6934), "Pistoia": (43.9306, 10.9237),
        "Porta Palazzo": (45.0767, 7.6837), "Porta Romana": (45.4497, 9.2055), "Pozzuoli": (40.8439, 14.0952), "Prato": (43.8805, 11.097),
        "Reggio Calabria": (38.1105, 15.6613), "Reggio nell'Emilia": (44.6983, 10.6312), "Salerno": (40.6754, 14.7933), "San Carlo All'Arena": (40.8651, 14.2629),
        "San Lorenzo": (40.8569, 14.2648), "San Salvario": (45.0529, 7.6798), "Sesto San Giovanni": (45.5333, 9.2258), "Siracusa": (37.0754, 15.2866),
        "Stella": (40.8603, 14.2522), "Ticinese": (45.4498, 9.1817), "Torre del Greco": (40.7893, 14.3681), "Treviso": (45.6667, 12.2416),
        "Vanchiglia": (45.0714, 7.7042), "Varese": (45.8206, 8.8251), "Vicaria": (40.8615, 14.2733), "Vicenza": (45.5467, 11.5475),
    },
    "latvia": {
        "Dārzciems": (56.9456, 24.1746), "Ogre": (56.8162, 24.614),
    },
    "lithuania": {
        "Aleksotas": (54.8804, 23.9084), "Antakalnis": (54.7078, 25.3171), "Dainava (Kaunas)": (54.9153, 23.9683), "Eiguliai": (54.9313, 23.9324),
        "Jonava": (55.0801, 24.2754), "Karoliniškės": (54.6903, 25.219), "Kėdainiai": (55.2878, 23.9728), "Marijampolė": (54.5579, 23.35),
        "Naujamiestis": (54.6795, 25.2686), "Naujininkai": (54.6643, 25.2842), "Ukmerge": (55.25, 24.75), "Vilkpėdė": (54.6697, 25.2477),
        "Šeškinė": (54.7097, 25.2505), "Šilainiai": (54.9291, 23.886),
    },
    "luxembourg": {
        "Luxembourg": (49.6098, 6.1327),
    },
    "malta": {
        "San Pawl il-Baħar": (35.9506, 14.4156),
    },
    "netherlands": {
        "Alkmaar": (52.6317, 4.7486), "Almelo": (52.3567, 6.6625), "Almere Stad": (52.3702, 5.2141), "Alphen aan den Rijn": (52.1292, 4.6555),
        "Amstelveen": (52.3008, 4.8639), "Amsterdam-Zuidoost": (52.3075, 4.9722), "Assen": (52.9967, 6.5625), "Bergen op Zoom": (51.495, 4.2917),
        "Capelle aan den IJssel": (51.9292, 4.5778), "Den Helder": (52.9599, 4.7593), "Deventer": (52.255, 6.1639), "Doetinchem": (51.965, 6.2889),
        "Dordrecht": (51.81, 4.6736), "Ede": (52.0333, 5.6583), "Emmen": (52.7792, 6.9069), "Gouda": (52.0167, 4.7083),
        "Groot IJsselmonde": (51.8826, 4.5494), "Hardenberg": (52.5758, 6.6194), "Heerlen": (50.8837, 5.9815), "Helmond": (51.4817, 5.6611),
        "Hengelo": (52.2658, 6.7931), "Hilversum": (52.2233, 5.1764), "Hoge Vucht": (51.6079, 4.7915), "Hoofddorp": (52.3025, 4.6889),
        "Hoorn": (52.6425, 5.0597), "Jordaan": (52.3744, 4.8806), "Kampen": (52.555, 5.9111), "Kerkrade": (50.8658, 6.0625),
        "Korrewegwijk": (53.2323, 6.568), "Leeuwarden": (53.2027, 5.8097), "Leidsche Rijn": (52.095, 5.0461), "Lelystad": (52.5083, 5.475),
        "Lindenholt": (51.8327, 5.7934), "Maaspoort": (51.7261, 5.3019), "Merenwijk": (52.1765, 4.5088), "Nieuw-Vennep - Getsewoud": (52.267, 4.6117),
        "Nieuwegein": (52.0292, 5.0806), "Ommoord": (51.9595, 4.5453), "Oosterhout": (51.645, 4.8597), "Osdorp": (52.3569, 4.8008),
        "Oss": (51.765, 5.5181), "Purmerend": (52.505, 4.9597), "Roosendaal": (51.5308, 4.4653), "Schiebroek": (51.9584, 4.4712),
        "Schiedam": (51.9192, 4.3889), "Spijkenisse": (51.845, 4.3292), "Tongelre": (51.4489, 5.5198), "Veenendaal": (52.0286, 5.5589),
        "Venlo": (51.37, 6.1681), "Vlaardingen": (51.9125, 4.3417), "Weert": (51.2517, 5.7069), "Zaandam": (52.4385, 4.8264),
        "Zeist": (52.09, 5.2333), "Zoetermeer": (52.0575, 4.4931),
    },
    "norway": {
        "Asker": (59.8333, 10.4372), "Bodø": (67.2827, 14.3751), "Grimstad": (58.3405, 8.5934), "Halden": (59.1248, 11.3875),
        "Horten": (59.4172, 10.4834), "Levanger": (63.7464, 11.2996), "Lillehammer": (61.1151, 10.4663), "Lillestrøm": (59.956, 11.0492),
        "Molde": (62.7375, 7.1591), "Moss": (59.434, 10.6577), "Nesttun": (60.3182, 5.3532), "Porsgrunn": (59.1405, 9.6561),
        "Sandefjord": (59.1312, 10.2166), "Sola": (58.8885, 5.6528), "Tromsø": (69.6489, 18.9551), "Tønsberg": (59.2675, 10.4076),
        "Ytrebygda": (60.305, 5.2824), "Åsane": (60.4744, 5.325),
    },
    "poland": {
        "Bemowo": (52.2546, 20.9084), "Białołeka": (52.3213, 20.972), "Białystok": (53.1333, 23.1643), "Bielany": (52.2924, 20.9353),
        "Bielsko-Biala": (49.8225, 19.0469), "Bytom": (50.348, 18.9328), "Chełm": (54.3405, 18.6193), "Chorzów": (50.3058, 18.9742),
        "Drzetowo-Grabowo": (53.4489, 14.5792), "Dąbrowa Górnicza": (50.3339, 19.2048), "Elbląg": (54.1522, 19.4088), "Fordon": (53.1482, 18.1704),
        "Gliwice": (50.2976, 18.6766), "Gniezno": (52.5348, 17.5826), "Grudziądz": (53.4841, 18.7537), "Inowrocław": (52.7989, 18.2639),
        "Jastrzębie Zdrój": (49.9554, 18.5748), "Jaworzno": (50.2053, 19.275), "Kabaty": (52.1301, 21.0815), "Mokotów": (52.1934, 21.0349),
        "Mysłowice": (50.2075, 19.1667), "Ochota": (52.221, 20.9853), "Orunia Górna-Gdańsk Południe": (54.3249, 18.6157), "Ostrowiec Świętokrzyski": (50.9294, 21.3852),
        "Pabianice": (51.6645, 19.3547), "Piecki-Migowo": (54.357, 18.5817), "Piotrków Trybunalski": (51.4055, 19.7032), "Praga Południe": (52.2442, 21.0855),
        "Praga Północ": (52.2544, 21.0347), "Psie Pole": (51.1459, 17.0352), "Rejon placu Grunwaldzkiego": (51.1167, 17.0613), "Rejon placu Świętego Macieja": (51.1206, 17.0376),
        "Rejon ulicy Traugutta": (51.1025, 17.0483), "Ruda Śląska": (50.2584, 18.8563), "Rybnik": (50.0971, 18.5418), "Różanka-Polanka": (51.1434, 17.0199),
        "Siemianowice Śląskie": (50.3274, 19.029), "Sosnowiec": (50.2868, 19.1039), "Stargard": (53.3367, 15.0499), "Targówek": (52.2918, 21.0484),
        "Tomaszów Mazowiecki": (51.5313, 20.0085), "Tychy": (50.1372, 18.9664), "Ursynów": (52.1505, 21.0504), "Wawer": (52.1966, 21.1775),
        "Wola": (52.2348, 20.96), "Wrocław": (51.1029, 17.0301), "Wrzeszcz": (54.3765, 18.6075), "Wrzeszcz Dolny": (54.3847, 18.6127),
        "Wrzeszcz Górny": (54.3798, 18.5954), "Włocławek": (52.6482, 19.0678), "Zabrze": (50.3249, 18.7858), "Łódź": (51.7706, 19.4739),
        "Śródmieście": (51.1132, 17.0815), "Świerczewo": (53.4273, 14.513),
    },
    "portugal": {
        "Afurada de Baixo": (41.1439, -8.6464), "Alcabideche": (38.7337, -9.4093), "Alcântara": (38.701, -9.1715), "Algueirão": (38.7976, -9.3437),
        "Alvalade": (38.7533, -9.144), "Amora": (38.6296, -9.1156), "Bairro Novo": (41.5432, -8.4072), "Barreiro": (38.6631, -9.0724),
        "Benfica": (38.7509, -9.2028), "Bomfim": (41.1542, -8.5869), "Cacém": (38.767, -9.2979), "Campo De Ourique": (38.7213, -9.1674),
        "Cascais": (38.6968, -9.4215), "Cidade Universitária": (38.752, -9.1592), "Corroios": (38.64, -9.1508), "Câmara de Lobos": (32.6504, -16.9772),
        "Damaia": (38.7514, -9.2123), "Ermesinde": (41.2165, -8.5532), "Espinho": (41.0076, -8.6412), "Esposende": (41.5361, -8.782),
        "Felgueiras": (41.3681, -8.194), "Figueira da Foz": (40.1508, -8.8618), "Guarda": (40.5375, -7.2663), "Loures": (38.8309, -9.1684),
        "Lumiar": (38.7748, -9.156), "Maia": (41.2357, -8.6199), "Marvila": (38.7398, -9.1016), "Monsanto": (39.462, -8.7118),
        "Odivelas": (38.7927, -9.1838), "Oeiras": (38.691, -9.3109), "Olivais": (38.7699, -9.1067), "Olival": (38.7708, -9.2501),
        "Paranhos": (41.1729, -8.5993), "Ponte de Lima": (41.7672, -8.5839), "Portimão": (37.1386, -8.5378), "Queluz": (38.7566, -9.2545),
        "Rio Tinto": (41.1787, -8.5595), "Rio de Mouro": (38.7661, -9.328), "Santo António dos Olivais": (40.218, -8.4052), "Santo Ovídio": (41.1138, -8.6023),
        "Sesimbra": (38.4445, -9.1015), "São Domingos de Rana": (38.7019, -9.3408), "São Jorge de Arroios": (38.7289, -9.1381), "Viana do Castelo": (41.6932, -8.8329),
        "Vila Nova de Gaia": (41.124, -8.6124),
    },
    "romania": {
        "Aiud": (46.3101, 23.7213), "Alba Iulia": (46.0667, 23.5833), "Balş": (44.35, 24.1), "Blaj": (46.1751, 23.9158),
        "Brăila": (45.2715, 27.9743), "Buftea": (44.5614, 25.9489), "Caracal": (44.1167, 24.35), "Codlea": (45.7, 25.45),
        "Câmpia Turzii": (46.55, 23.8833), "Câmpina": (45.1262, 25.735), "Dej": (47.15, 23.8667), "Drăgăşani": (44.65, 24.2667),
        "Făgăraș": (45.85, 24.9667), "Gherla": (47.0333, 23.9167), "Lugoj": (45.6886, 21.9031), "Mangalia": (43.8162, 28.5766),
        "Medgidia": (44.25, 28.2833), "Mediaş": (46.1667, 24.35), "Moreni": (44.983, 25.6441), "Năvodari": (44.3167, 28.6),
        "Olteniţa": (44.0833, 26.6333), "Roman": (46.9212, 26.9265), "Sebeş": (45.9565, 23.571), "Sfântu Gheorghe": (45.8667, 25.7833),
        "Slatina": (44.4333, 24.3667), "Săcele": (45.6167, 25.711), "Turda": (46.5667, 23.7833), "Târgovişte": (44.9254, 25.4567),
        "Târgu Secuiesc": (46.0, 26.1333), "Voluntari": (44.49, 26.1734), "Zărnești": (45.5609, 25.3179),
    },
    "serbia": {
        "Aranđelovac": (44.3069, 20.56), "Bačka Palanka": (45.2497, 19.3966), "Bečej": (45.6163, 20.0333), "Gornji Milanovac": (44.026, 20.4615),
        "Inđija": (45.0482, 20.0816), "Jagodina": (43.9771, 21.2612), "Kikinda": (45.8297, 20.4653), "Knjazevac": (43.5663, 22.257),
        "Kraljevo": (43.7258, 20.6894), "Kruševac": (43.58, 21.3339), "Lazarevac": (44.3853, 20.2557), "Leskovac": (42.9981, 21.9461),
        "Novi Beograd": (44.8056, 20.4242), "Pančevo": (44.8718, 20.6417), "Pirot": (43.1531, 22.5861), "Prokuplje": (43.2342, 21.5881),
        "Ruma": (45.0081, 19.8222), "Senta": (45.9275, 20.0772), "Smederevo": (44.6644, 20.9276), "Smederevska Palanka": (44.3655, 20.9589),
        "Sombor": (45.7742, 19.1122), "Sremska Mitrovica": (44.9764, 19.6122), "Sremčica": (44.6765, 20.3923), "Trstenik": (43.6169, 21.0025),
        "Vrbas": (45.5714, 19.6408), "Zemun": (44.8458, 20.4012), "Ćuprija": (43.9275, 21.37), "Čačak": (43.8914, 20.3497),
        "Šabac": (44.7467, 19.69),
    },
    "slovakia": {
        "Bardejov": (49.2918, 21.2727), "Dlhé diely": (48.1545, 17.0461), "Dubnica nad Váhom": (48.9598, 18.1663), "Dunajská Streda": (47.9927, 17.6121),
        "Dúbravka": (48.1887, 17.0352), "Humenné": (48.9371, 21.9163), "Karlova Ves": (48.1534, 17.0552), "Komárno": (48.1167, 18.3167),
        "Levice": (48.2156, 18.6071), "Liptovský Mikuláš": (49.0806, 19.6222), "Lučenec": (48.3325, 19.6671), "Martin": (49.0665, 18.924),
        "Michalovce": (48.7543, 21.9195), "Nové Zámky": (47.9854, 18.162), "Partizánske": (48.6286, 18.3846), "Petržalka": (48.1233, 17.1287),
        "Pezinok": (48.2899, 17.2666), "Piešťany": (48.5948, 17.8259), "Podunajské Biskupice": (48.1325, 17.2096), "Považská Bystrica": (49.1215, 18.4217),
        "Prievidza": (48.7745, 18.6275), "Ružomberok": (49.0748, 19.3075), "Senec": (48.2195, 17.4004), "Spišská Nová Ves": (48.9446, 20.5615),
        "Staré Mesto": (48.1504, 17.09), "Topoľčany": (48.5636, 18.1671), "Trebišov": (48.6286, 21.7195), "Vrakuňa": (48.1383, 17.2087),
        "Vranov nad Topľou": (48.8884, 21.6848), "Zvolen": (48.5744, 19.1532), "Čadca": (49.435, 18.7889), "Šaľa": (48.1513, 17.8806),
    },
    "slovenia": {
        "Velenje": (46.3572, 15.1128),
    },
    "spain": {
        "Alcalá de Henares": (40.4821, -3.36), "Alcobendas": (40.5475, -3.642), "Alcorcón": (40.3458, -3.8249), "Algorta": (43.3493, -3.0094),
        "Almagro": (40.4329, -3.6935), "Almozara": (41.6612, -0.9017), "Badalona": (41.45, 2.2474), "Barakaldo": (43.2964, -2.9881),
        "Cartagena": (37.602, -0.984), "Castellana": (40.4335, -3.6843), "Chamartín": (40.4621, -3.6766), "Ciudad Lineal": (40.4451, -3.6513),
        "Ciutat Vella": (41.3802, 2.1732), "Cornellà de Llobregat": (41.35, 2.0833), "Coslada": (40.4238, -3.5613), "Delicias": (41.6493, -0.9076),
        "Donostia / San Sebastián": (43.3128, -1.975), "Dos Hermanas": (37.2829, -5.9209), "Dreta de l'Eixample": (41.3961, 2.1669), "Eixample": (41.389, 2.1618),
        "Embajadores": (40.4092, -3.7025), "Fuenlabrada": (40.2842, -3.7942), "Gasteiz / Vitoria": (42.85, -2.6727), "Getafe": (40.3057, -3.733),
        "Getxo": (43.3569, -3.0115), "Goya": (40.425, -3.6744), "Gràcia": (41.4024, 2.1564), "Guadalajara": (40.6286, -3.1618),
        "Ibiza": (40.4189, -3.6743), "Justicia": (40.4237, -3.6967), "L'Hospitalet de Llobregat": (41.3597, 2.1003), "Las Rozas de Madrid": (40.4929, -3.8737),
        "Lavapiés": (40.408, -3.7013), "Leganés": (40.3272, -3.7635), "Lista": (40.432, -3.6758), "Logroño": (42.4661, -2.4512),
        "Mataró": (41.5421, 2.4445), "Mijas": (36.5958, -4.6373), "Montecanal": (41.6296, -0.9387), "Móstoles": (40.3223, -3.865),
        "Oliver-Valdefierro": (41.6445, -0.9335), "Orihuela": (38.0848, -0.944), "Palacio": (40.4154, -3.7141), "Palma": (39.5694, 2.6502),
        "Palos de Moguer": (40.4035, -3.6947), "Parla": (40.236, -3.7675), "Pontevedra": (42.431, -8.6443), "Pozuelo de Alarcón": (40.4329, -3.8134),
        "Recoletos": (40.4246, -3.6858), "Reus": (41.1561, 1.1069), "Sabadell": (41.5433, 2.1094), "Sant Antoni": (41.3786, 2.1594),
        "Sant Boi de Llobregat": (41.3436, 2.0366), "Sant Martí": (41.4181, 2.1993), "Santa Coloma de Gramenet": (41.4515, 2.2081), "Santiago de Compostela": (42.8805, -8.5457),
        "Sevilla": (37.3828, -5.9732), "Telde": (27.9924, -15.4192), "Terrassa": (41.5667, 2.0167), "Torrejón de Ardoz": (40.4554, -3.4697),
        "Torrevieja": (37.9787, -0.6822), "Universidad": (40.4257, -3.7071), "el Raval": (41.3804, 2.1686),
    },
    "sweden": {
        "Alingsås": (57.9303, 12.5335), "Björlanda": (57.7667, 11.8333), "Borås": (57.721, 12.9401), "Danderyd": (59.404, 18.0238),
        "Enköping": (59.6361, 17.0777), "Falkenberg": (56.9055, 12.4912), "Gamla Uppsala": (59.8982, 17.6339), "Gustavsberg": (59.3268, 18.3897),
        "Haninge": (59.1677, 18.1448), "Huddinge": (59.2371, 17.9819), "Huskvarna": (57.786, 14.3021), "Härnösand": (62.6323, 17.9379),
        "Jakobsberg": (59.4227, 17.8351), "Karlskoga": (59.3267, 14.5239), "Katrineholm": (58.9959, 16.2072), "Kungsholmen": (59.3318, 18.0412),
        "Kungälv": (57.871, 11.9805), "Landskrona": (55.8708, 12.8302), "Lerum": (57.7705, 12.269), "Lidingö": (59.3667, 18.1333),
        "Limhamn": (55.5833, 12.95), "Majorna": (57.6919, 11.9161), "Motala": (58.5371, 15.0365), "Märsta": (59.6216, 17.8548),
        "Mölndal": (57.6554, 12.0138), "Nacka": (59.3105, 18.1637), "Nyköping": (58.753, 17.0079), "Partille": (57.7395, 12.1064),
        "Piteå": (65.3172, 21.4794), "Råsunda": (59.3659, 17.9957), "Sandviken": (60.6167, 16.7667), "Sollentuna": (59.428, 17.9509),
        "Solna": (59.36, 18.0009), "Sundbyberg": (59.3613, 17.9711), "Södermalm": (59.3128, 18.0758), "Trelleborg": (55.3751, 13.1569),
        "Trångsund": (59.2333, 18.1333), "Tumba": (59.1986, 17.8332), "Täby": (59.4439, 18.0687), "Upplands Väsby": (59.5184, 17.9113),
        "Vallentuna": (59.5344, 18.0776), "Vasastaden": (59.35, 18.0333), "Ängelholm": (56.2428, 12.8622), "Åkersberga": (59.4794, 18.2997),
        "Årsta": (59.2978, 18.0514), "Östermalm": (59.3388, 18.0849),
    },
    "switzerland": {
        "Aarau": (47.3925, 8.0442), "Baar": (47.1962, 8.5295), "Bellinzona": (46.1928, 9.017), "Bulle": (46.618, 7.0569),
        "Bülach": (47.522, 8.5405), "Dietikon": (47.4016, 8.4002), "Emmen": (47.0782, 8.2733), "Frauenfeld": (47.5578, 8.8989),
        "Horgen": (47.2598, 8.5978), "Kriens": (47.0311, 8.2855), "Köniz": (46.9244, 7.4146), "La Chaux-de-Fonds": (47.0999, 6.8259),
        "Lancy": (46.1898, 6.1144), "Montreux": (46.433, 6.9114), "Opfikon": (47.4317, 8.5759), "Rapperswil": (47.2256, 8.8223),
        "Renens": (46.5399, 6.5881), "Riehen": (47.5788, 7.6468), "Sankt Gallen": (47.4239, 9.3748), "Uster": (47.3471, 8.7209),
        "Vernier": (46.217, 6.085), "Wetzikon": (47.3264, 8.7978), "Wil": (47.4615, 9.0455), "Yverdon-les-Bains": (46.7785, 6.6411),
    },
    "ukraine": {
        "Bilhorod-Dnistrovskyi": (46.1948, 30.3483), "Bilohorodka": (50.3898, 30.2273), "Bilychi": (50.4654, 30.3465), "Boryspil": (50.3505, 30.9526),
        "Boyarka": (50.3191, 30.2973), "Brovary": (50.511, 30.7911), "Bucha": (50.5474, 30.2088), "Cheremushky": (46.4325, 30.7115),
        "Chornomors’k": (46.2991, 30.6553), "Chuhuyiv": (49.8354, 36.6865), "Dolyna": (48.9716, 23.9656), "Enerhodar": (47.4905, 34.662),
        "Fastiv": (50.078, 29.9196), "Ihren": (48.4761, 35.1584), "Irpin": (50.522, 30.2404), "Kalush": (49.024, 24.3721),
        "Kamyanske": (48.5172, 34.6062), "Khmilnyk": (49.5581, 27.9568), "Klov": (50.4349, 30.5381), "Knyahynyn": (48.9356, 24.7131),
        "Kolomyia": (48.525, 25.0371), "Kosmichnyi": (47.7841, 35.2176), "Liubotyn": (49.9469, 35.9291), "Lypky": (50.443, 30.5304),
        "Marhanets": (47.6309, 34.6245), "Merefa": (49.8211, 36.0567), "Moldavanka": (46.4752, 30.716), "Nadvirna": (48.6366, 24.5714),
        "Nemyshlyanskyi": (49.9644, 36.3338), "Nova Zabudova": (50.4281, 30.5153), "Novoyavorivs'k": (49.9302, 23.5736), "Novyi Lviv": (49.8152, 24.0317),
        "Novyi Rozdil": (49.4714, 24.1335), "Nyzhnodniprovsk": (48.4755, 35.1167), "Obukhiv": (50.1163, 30.6333), "Osnovyanskyi": (49.9366, 36.2413),
        "Pasichna": (48.9434, 24.7001), "Pechersk": (50.4444, 30.5235), "Pisochyn": (49.9516, 36.1026), "Pivdenne": (46.6247, 31.1018),
        "Podil": (49.6039, 34.5944), "Saltivskyi": (49.999, 36.316), "Samar": (48.6289, 35.2589), "Saperna Slobidka": (50.4008, 30.5349),
        "Shevchenkivskyi": (50.0202, 36.2247), "Shevchenko": (49.5645, 34.5387), "Slobidskyi": (49.9448, 36.2813), "Sofiivska Borschahivka": (50.4093, 30.3591),
        "Stare Misto": (50.4476, 30.5264), "Sykhiv": (49.7943, 24.0628), "Synelnykove": (48.3236, 35.5261), "Tatarka": (50.4694, 30.4865),
        "Vasylkiv": (50.1802, 30.3119), "Vinnytsya": (49.2322, 28.4687), "Vyshhorod": (50.5831, 30.4857), "Vyshneve": (50.3883, 30.3681),
        "Zaporizhzhya": (47.8517, 35.1171), "Zhmerynka": (49.0352, 28.114), "Zhuravlivka": (50.0125, 36.2721), "Zolochiv": (49.8074, 24.9038),
    },
    "uk": {
        "Acocks Green": (52.45, -1.8167), "Archway": (51.5673, -0.1341), "Aston": (52.5, -1.8833), "Barking": (51.5333, 0.0833),
        "Basildon": (51.5684, 0.4578), "Battersea": (51.4748, -0.1555), "Bayswater": (51.5112, -0.1843), "Belle Vale": (53.3921, -2.8602),
        "Bexley": (51.4416, 0.1487), "Birkenhead": (53.3934, -3.0148), "Blackburn": (53.75, -2.4833), "Blackpool": (53.8167, -3.05),
        "Bournemouth": (50.7205, -1.8795), "Bradford": (53.7939, -1.7521), "Burnley": (53.8, -2.2333), "Chelsea": (51.4875, -0.1694),
        "Croydon": (51.3833, -0.1), "Dudley": (52.5, -2.0833), "Enfield Town": (51.6515, -0.085), "Harrow": (51.5784, -0.3321),
        "Heavitree": (50.7204, -3.4965), "Heywood": (53.5924, -2.2194), "Huddersfield": (53.649, -1.7842), "Hunts Cross": (53.3558, -2.8657),
        "Ilford": (51.5577, 0.0728), "Islington": (51.5362, -0.103), "Kensington": (53.4086, -2.9528), "Kingston upon Hull": (53.7446, -0.3352),
        "Kirkdale": (53.4334, -2.9766), "Longsight": (53.458, -2.201), "Luton": (51.8797, -0.4175), "Mansfield": (53.1333, -1.2),
        "Middlesbrough": (54.5762, -1.2348), "Nether Edge": (53.3593, -1.4876), "Newport": (51.5877, -2.9983), "Nigg": (57.116, -2.0925),
        "Norris Green": (53.4451, -2.9207), "Northampton": (52.25, -0.8833), "Old Trafford": (53.4576, -2.2882), "Oldham": (53.5405, -2.1183),
        "Peterborough": (52.5736, -0.2478), "Pimlico": (51.489, -0.137), "Poole": (50.7143, -1.9846), "Portsmouth": (50.799, -1.0913),
        "Preston": (53.7628, -2.7045), "Queenstown": (51.4781, -0.1472), "Shirley": (52.4107, -1.8195), "Slough": (51.5095, -0.5954),
        "Soho": (51.5144, -0.1353), "Southend-on-Sea": (51.5378, 0.7143), "St Helens": (53.45, -2.7333), "Stoke-on-Trent": (53.0042, -2.1854),
        "Sunderland": (54.9046, -1.3822), "Sutton": (51.35, -0.2), "Swindon": (51.558, -1.7812), "Telford": (52.6766, -2.4493),
        "Walsall": (52.5853, -1.984), "Warrington": (53.3925, -2.5802), "Washwood Heath": (52.5005, -1.8266), "Wigan": (53.543, -2.6371),
        "Wolverhampton": (52.5855, -2.123),
    },
}


@dataclass
class LocationTarget:
    kind: str              # "city" or "country"
    city: str | None
    country_key: str
    within_km: float | None = None   # --within KM commute ring (city targets only)

    @property
    def country_name(self) -> str:
        return LOCATION_CATALOGUE[self.country_key]["name"]

    @property
    def jobspy_country(self) -> str | None:
        return LOCATION_CATALOGUE[self.country_key].get("jobspy")

    @property
    def display(self) -> str:
        return f"{self.city}, {self.country_name}" if self.city else self.country_name

    @property
    def display_ext(self) -> str:
        """Display including the commute ring when --within is set."""
        if self.kind == "city" and self.city and self.within_km:
            return f"{self.display} (within {self.within_km:g} km)"
        return self.display

    @property
    def jobspy_location(self) -> str:
        return self.display


def parse_location_input(raw: str) -> LocationTarget | None:
    """Resolve free text to a city or country from the catalogue.
    Also accepts 'Any City, Known Country' for places beyond the major-city list."""
    raw = (raw or "").strip().strip('"').strip("'")
    if not raw:
        return None
    n = normalize_key(raw)
    if n in COUNTRY_INDEX:
        return LocationTarget("country", None, COUNTRY_INDEX[n])
    # "City, Country" form
    parts = [p.strip() for p in re.split(r"\s*,\s*", raw) if p.strip()]
    if len(parts) >= 2:
        ckey = COUNTRY_INDEX.get(normalize_key(parts[-1]))
        if ckey:
            city_query = ", ".join(parts[:-1])
            nq = normalize_key(city_query)
            if nq in CITY_INDEX:
                for ck, city in CITY_INDEX[nq]:
                    if ck == ckey:
                        return LocationTarget("city", city, ck)
            if re.search(r"[A-Za-z]", city_query) and len(city_query) <= 50:
                return LocationTarget("city", city_query, ckey)
    if n in CITY_INDEX:
        ck, city = CITY_INDEX[n][0]
        return LocationTarget("city", city, ck)
    # "Helsinki Finland" without comma: try trailing country words
    words = raw.split()
    for cut in range(1, min(4, len(words))):
        ckey = COUNTRY_INDEX.get(normalize_key(" ".join(words[-cut:])))
        if ckey:
            nq = normalize_key(" ".join(words[:-cut]))
            if nq in CITY_INDEX:
                for ck, city in CITY_INDEX[nq]:
                    if ck == ckey:
                        return LocationTarget("city", city, ck)
    return None


def location_suggestions(raw: str, limit: int = 6) -> list[str]:
    n = normalize_key(raw)
    pool: dict[str, str] = {}
    for ckey, info in LOCATION_CATALOGUE.items():
        pool.setdefault(normalize_key(ckey), info["name"])
        for city in info["cities"]:
            pool.setdefault(normalize_key(city), f"{city}, {info['name']}")
    # also match individual tokens
    choices = list(pool.keys())
    matches = difflib.get_close_matches(n, choices, n=limit, cutoff=0.55)
    if not matches:
        for tok in n.split():
            matches += difflib.get_close_matches(tok, choices, n=limit, cutoff=0.6)
    out = []
    for m in dict.fromkeys(matches):
        disp = pool[m]
        if disp not in out:
            out.append(disp)
    return out[:limit]


def print_catalogue(filter_text: str | None = None) -> None:
    if filter_text:
        target = parse_location_input(filter_text)
        keys = [target.country_key] if target else []
        if not keys:
            # allow partial country/city name
            nf = normalize_key(filter_text)
            keys = [ck for ck, info in LOCATION_CATALOGUE.items()
                    if nf in normalize_key(info["name"])]
        if not keys:
            print(f"No country matched '{filter_text}'.")
            return
    else:
        keys = list(LOCATION_CATALOGUE)
    for ck in keys:
        info = LOCATION_CATALOGUE[ck]
        note = "" if info.get("jobspy") else "  (Indeed/JobSpy not available - uses LinkedIn/Google/local sources)"
        print(f"{info['name']}{note}:")
        print("  " + ", ".join(info["cities"]))


def choose_location(cli_location: str | None) -> LocationTarget:
    if cli_location:
        loc = parse_location_input(cli_location)
        if not loc:
            sugg = location_suggestions(cli_location)
            msg = f"Unknown location: {cli_location!r}."
            if sugg:
                msg += " Did you mean: " + ", ".join(sugg) + "?"
            raise SystemExit(msg)
        return loc
    print("\n" + "=" * 78)
    print("WHERE DO YOU WANT TO WORK?")
    print("Type a city (e.g. Helsinki, London, Zurich) or a country (e.g. Finland,")
    print("United Kingdom, Switzerland). City -> jobs in that city only;")
    print("country -> nationwide. Type 'list' to see all supported countries and")
    print("major cities, or 'list <country>' for one country.")
    print("=" * 78)
    while True:
        try:
            raw = input("Location > ").strip()
        except (EOFError, KeyboardInterrupt):
            raise SystemExit("\nCancelled.")
        if not raw:
            continue
        if raw.lower() == "list" or raw.lower().startswith("list "):
            filt = raw[5:].strip() if raw.lower().startswith("list ") else None
            print_catalogue(filt or None)
            continue
        loc = parse_location_input(raw)
        if loc:
            return loc
        sugg = location_suggestions(raw)
        print(f"  Could not recognise {raw!r}.")
        if sugg:
            print("  Did you mean: " + ", ".join(sugg) + "?")
        print("  Try a city or country name, or type 'list'.")


def jobspy_sites_for(loc: LocationTarget, override: list[str] | None = None) -> list[str]:
    requested = ENABLED_JOBSPY_SITES if override is None else override
    sites = []
    for site in requested:
        site = site.strip().lower()
        if site == "indeed":
            if loc.jobspy_country:
                sites.append(site)
        elif site == "glassdoor":
            if loc.jobspy_country in GLASSDOOR_COUNTRIES:
                sites.append(site)
        elif site in {"linkedin", "google"}:
            sites.append(site)
    # preserve order, dedupe
    return list(dict.fromkeys(sites))


# =============================================================================
# RESUMES: DISCOVERY AND USER SELECTION
# =============================================================================

def read_resume(path: Path) -> str:
    if path.suffix.lower() == ".pdf":
        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    return path.read_text(encoding="utf-8", errors="ignore")


def discover_resumes() -> list[Path]:
    return sorted(
        (p for p in SCRIPT_DIR.iterdir()
         if p.is_file() and p.suffix.lower() in RESUME_EXTENSIONS
         and p.name.lower() not in NON_RESUME_FILENAMES),
        key=lambda p: p.name.lower(),
    )


def resume_label(path: Path) -> str:
    parts = re.split(r"\s[\u2013\u2014-]\s", path.stem)
    label = parts[-1].strip() if len(parts) > 1 else path.stem.strip()
    return label or path.stem


def _load_resume_paths(paths: list[Path]) -> dict[str, str]:
    loaded: dict[str, str] = {}
    labels_used: set[str] = set()
    for path in paths:
        try:
            content = read_resume(path)
        except Exception as exc:  # noqa: BLE001 - encrypted/corrupt files
            log.warning("Could not read resume %s (%s)", path.name, exc)
            continue
        if len(content.strip()) < 200:
            log.warning("Resume %s has almost no readable text (scanned image PDF?) - skipped",
                        path.name)
            continue
        label = resume_label(path)
        if label in labels_used:
            label = path.stem
        labels_used.add(label)
        loaded[label] = content
        log.info("Loaded resume '%s' from %s (%d characters)", label, path.name, len(content))
    return loaded


def _resolve_resume_spec(spec: str, discovered: list[Path]) -> Path | None:
    p = Path(spec).expanduser()
    candidates = []
    if p.is_absolute():
        candidates.append(p)
    else:
        candidates.append(Path.cwd() / p)
        candidates.append(SCRIPT_DIR / p)
    for c in candidates:
        if c.is_file():
            return c
    target = normalize_key(spec)
    for f in discovered:
        if normalize_key(resume_label(f)) == target or normalize_key(f.stem) == target or f.name.lower() == spec.lower():
            return f
    return None


def choose_resumes(cli_resumes: list[str] | None) -> dict[str, str]:
    discovered = discover_resumes()

    if cli_resumes:
        paths = []
        for spec in cli_resumes:
            p = _resolve_resume_spec(spec, discovered)
            if not p:
                labels = ", ".join(repr(resume_label(f)) for f in discovered) or "none found"
                raise SystemExit(f"Resume not found: {spec!r}. Available resumes: {labels}")
            paths.append(p)
        loaded = _load_resume_paths(paths)
        if not loaded:
            raise SystemExit("None of the selected resumes could be read (need readable text, "
                             "at least 200 characters).")
        return loaded

    # No resumes found: ask the user to place one in the folder (or paste a path)
    if not discovered:
        print("\n" + "=" * 78)
        print("NO RESUME FOUND")
        print(f"Put your resume in this folder:\n  {SCRIPT_DIR}")
        print("Supported formats: .pdf (text-based), .txt, .md")
        print("=" * 78)
        while not discovered:
            try:
                ans = input("Press Enter to scan again, or paste a path to your resume: ").strip().strip('"')
            except (EOFError, KeyboardInterrupt):
                raise SystemExit("\nNo resume provided - cancelled.")
            if ans:
                p = Path(ans).expanduser()
                if not p.is_absolute():
                    p = (Path.cwd() / p) if (Path.cwd() / p).exists() else (SCRIPT_DIR / p)
                if p.is_file():
                    loaded = _load_resume_paths([p])
                    if loaded:
                        return loaded
                    print("  That file could not be read as a text resume. Try another one.")
                else:
                    print(f"  File not found: {p}")
            discovered = discover_resumes()

    # One resume -> use it
    if len(discovered) == 1:
        loaded = _load_resume_paths(discovered)
        if not loaded:
            raise SystemExit("The resume in the folder could not be read (need readable text, "
                             "at least 200 characters).")
        return loaded

    # Several resumes -> let the user pick
    print("\n" + "=" * 78)
    print("MULTIPLE RESUMES FOUND - WHICH ONE(S) SHOULD I USE?")
    for i, p in enumerate(discovered, 1):
        size_kb = max(1, p.stat().st_size // 1024)
        print(f"  [{i}] {resume_label(p)}   ({p.name}, {size_kb} KB)")
    print("Type numbers separated by spaces (e.g. '1' or '1 2'), or 'all'.")
    print("=" * 78)
    while True:
        try:
            ans = input("Resume(s) [1] > ").strip()
        except (EOFError, KeyboardInterrupt):
            raise SystemExit("\nCancelled.")
        if not ans:
            ans = "1"
        if ans.lower() in {"all", "*"}:
            chosen = discovered
        else:
            nums = [int(x) for x in re.findall(r"\d+", ans)]
            if not nums or any(n < 1 or n > len(discovered) for n in nums):
                print(f"  Please enter numbers between 1 and {len(discovered)}.")
                continue
            chosen = [discovered[n - 1] for n in dict.fromkeys(nums)]
        loaded = _load_resume_paths(chosen)
        if loaded:
            return loaded
        print("  None of those files produced readable text. Choose another.")


# =============================================================================
# RESUME ANALYSIS (profession-agnostic)
# =============================================================================

ROLE_SUFFIXES = {
    "engineer", "developer", "programmer", "analyst", "designer", "manager",
    "consultant", "specialist", "architect", "administrator", "coordinator",
    "director", "officer", "technician", "scientist", "researcher",
    "accountant", "nurse", "teacher", "professor", "lecturer", "lawyer",
    "attorney", "paralegal", "recruiter", "marketer", "writer", "editor",
    "strategist", "planner", "buyer", "chef", "electrician", "mechanic",
    "operator", "clerk", "auditor", "controller", "advisor", "practitioner",
    "therapist", "pharmacist", "dentist", "physician", "surgeon",
    "veterinarian", "assistant", "supervisor", "representative", "leader",
    "intern", "trainee", "apprentice", "surveyor", "drafter", "estimator",
    "inspector", "installer", "statistician", "economist", "psychologist",
    "counselor", "banker", "broker", "agent", "tester", "translator",
    "interpreter", "librarian", "curator", "photographer", "artist",
    "animator", "illustrator", "barista", "waiter", "underwriter",
    "merchandiser", "receptionist", "secretary", "salesperson", "worker",
    "caregiver", "midwife", "paramedic", "hygienist", "optician", "tailor",
    "sommelier", "florist", "carpenter", "plumber", "mason", "welder",
    "machinist", "foreman", "dispatcher", "teller", "actuary", "biologist",
    "chemist", "physicist", "geologist", "archaeologist", "historian",
    "journalist", "producer", "composer", "musician", "actor", "dancer",
    "coach", "trainer", "instructor", "tutor", "mentor", "principal",
    "executive", "owner", "partner", "treasurer", "bookkeeper", "solicitor",
    "advocate", "counsel", "judge", "notary", "mediator", "arbitrator",
    "fundraiser", "steward", "warden", "ranger", "firefighter", "founder",
    "entrepreneur", "proprietor", "superintendent", "guard", "cleaner",
    "housekeeper", "janitor", "courier", "driver", "pilot", "detective",
    "barber", "hairdresser", "beautician", "caretaker", "lifeguard",
}
LEVEL_WORDS = {
    "junior", "senior", "jr", "sr", "jr.", "sr.", "mid", "mid-level",
    "entry", "entry-level", "principal", "staff", "associate", "internship",
    "graduate", "experienced", "independent", "freelance", "certified",
    "passionate", "motivated", "results-driven", "detail-oriented",
    "dynamic", "innovative", "creative", "secure", "global", "remote",
    # Generic nouns that are not part of a job title
    "role", "position", "job", "opportunity", "opening", "vacancy", "career",
}
FLUFF_SUFFIX = re.compile(r"\b\w+-(?:focused|driven|oriented|minded|based)\b", re.I)
CONNECTORS = {"and", "or", "of", "for", "the", "a", "an", "in", "with", "to", "&", "/", "+"}

# Section headings in English + common European languages (generic, any job)
_SECTION_EXPERIENCE = re.compile(
    r"^(work |professional |main |additional |relevant |selected )?experience\b"
    r"|^(employment|career)( history| experience)?\b"
    r"|^(berufserfahrung|erfahrung|beruflicher werdegang|arbeitserfahrung)\b"
    r"|^(experience professionnelle|experiences professionnelles|parcours professionnel)\b"
    r"|^(experiencia( laboral| profesional)?|trayectoria profesional)\b"
    r"|^(experiencia profissional|trajetoria profissional)\b"
    r"|^(esperienza( professionale| lavorativa)?)\b"
    r"|^(tyokokemus|kokemus|tyoura)\b"
    r"|^(arbetslivserfarenhet|erfarenhet|yrkeserfarenhet)\b"
    r"|^(arbeidserfaring|erfaring|yrkeserfaring)\b"
    r"|^(werkervaring|ervaring|beroepservaring)\b"
    r"|^(praxe|pracovni zkusenosti|zkušenosti|doświadczenie|doswiadczenie|zyciorys zawodowy)\b",
    re.I,
)
_SECTION_SKILLS = re.compile(
    r"^(technical |core |key |professional |main |relevant )?skills?\b"
    r"|^capabilit|^core competencies|^competenc|^areas? of expertise|^expertise"
    r"|^tech(?:nical)? stack|^tools(?: &| and)? technologies|^what i bring"
    r"|^(fahigkeiten|kenntnisse|kompetenzen|technische kenntnisse)\b"
    r"|^(competences|competences techniques|savoir-faire)\b"
    r"|^(habilidades|competencias|conocimientos|aptitudes)\b"
    r"|^(competencias|habilidades|conhecimentos)\b"
    r"|^(competenze|abilita|conoscenze)\b"
    r"|^(taidot|osaaminen|ammattitaito)\b"
    r"|^(kompetenser|fardigheter|kunskaper)\b"
    r"|^(ferdigheter|kompetanse|kunnskaper)\b"
    r"|^(vaardigheden|competenties|kennis)\b",
    re.I,
)
_SECTION_OTHER = re.compile(
    r"^(?:(?:selected|ongoing|additional|relevant|key|core|professional|technical"
    r"|academic|personal|other|my|career|continuing)\s+)*"
    r"(?:profile|summary|about me|objective|education|projects\b|project experience"
    r"|certifications?|certificates?|training|courses?|completions?|languages?"
    r"|awards?|honors?|honours?|publications?|presentations?|talks?|interests?"
    r"|hobbies|references?|volunteer(?:ing)?|achievements?|accomplishments?"
    r"|qualifications?|highlights?|findings?|record|activities|memberships?"
    r"|affiliations?|licenses?|patents?|grants?|conferences?|workshops?"
    r"|seminars?|leadership|community|service|contact|details|portfolio"
    r"|development)\b",
    re.I,
)
_SECTION_OTHER_INTL = re.compile(
    r"^(profil|uber mich|zusammenfassung|ausbildung|studium|projekte|zertifikate"
    r"|weiterbildung|sprachen|profil professionnel|formation|langues"
    r"|perfil|formacion|idiomas|proyectos|certificaciones|linguas"
    r"|profilo|formazione|lingue|koulutus|projektit|kielet|sertifikaatit"
    r"|utbildning|sprak|projekt|sertifieringar|utdanning|sprok|kurs"
    r"|kompetensutveckling|arbetslivserfarenhet)\b",
    re.I,
)


def clean_line(s: str) -> str:
    s = re.sub(r"\s+", " ", (s or "").replace("\xa0", " ")).strip()
    s = re.sub(r"^[^\w(+]+", "", s)  # strip PDF bullets / private-use icon glyphs
    s = re.sub(r"[\s\-–—:,.;]+$", "", s)
    return s


def is_heading(line: str) -> str | None:
    s = clean_line(line)
    if not s or len(s) > 72 or len(s.split()) > 8:
        return None
    # An experience entry such as "Training Manager - Acme" starts with a
    # section word but is a job title, not a heading: only treat a line with a
    # suffix/separator as a heading when it is not shaped like "Title - Company".
    if re.search(r"\s[—–-]\s|\s+(?:at|@)\s+|,\s+", s):
        prefix = re.split(r"\s+[—–-]\s+|\s+(?:at|@)\s+|,\s+", s, maxsplit=1)[0]
        left_words = normalize_key(prefix).split()
        if left_words and left_words[-1] in ROLE_SUFFIXES:
            return None
    key = normalize_key(s)   # accent-insensitive across languages
    if _SECTION_EXPERIENCE.search(key):
        return "experience"
    if _SECTION_SKILLS.search(key):
        return "skills"
    if _SECTION_OTHER.search(key) or _SECTION_OTHER_INTL.search(key):
        return "other"
    # "Selected Security Training & Completions", "Findings & Remediation Record"
    if re.match(r"^(?:selected|ongoing|additional|relevant|key|core|professional"
                r"|technical|academic|continuing)\b", key) and re.search(
            r"\b(?:training|completions?|certifications?|certificates?|education|skills?"
            r"|expertise|portfolio|record|findings?|awards?|achievements?|courses?"
            r"|projects?|languages?)\b", key):
        return "other"
    # Many resumes use ALL-CAPS section titles with extra words in between
    if s.isupper() and len(s) >= 4:
        if re.search(r"\b(?:experience|employment|career)\b", key):
            return "experience"
        if re.search(r"\b(?:skills?|capabilities|competenc\w*|expertise)\b", key):
            return "skills"
        if re.search(r"\b(?:profile|summary|objective|education|projects?|training"
                     r"|completions?|certifications?|awards?|honors?|languages?"
                     r"|findings?|record|build|portfolio|publications?|references?"
                     r"|achievements?|courses?|qualifications?|interests?|volunteer\w*"
                     r"|activities|memberships?|leadership)\b", key):
            return "other"
    return None


def _title_case_like(phrase: str) -> bool:
    words = re.findall(r"[A-Za-z][A-Za-z0-9+#.&/'/-]*", phrase)
    if not words:
        return False
    bad = 0
    for w in words:
        if w.lower() in CONNECTORS or any(c.isupper() for c in w[1:]) or w[0].isupper():
            continue
        bad += 1
    return bad <= 1 and words[0][0].isupper()


def _has_role_suffix(phrase: str) -> bool:
    """True if the phrase contains a known job-title noun (works for any field)."""
    return any(tok in ROLE_SUFFIXES for tok in re.findall(r"[^\W\d_][\w+#.]*", (phrase or "").lower()))


def _role_variants(raw: str) -> list[str]:
    p = re.sub(r"\b(?:full|part)[\s-]+time\b", " ", raw, flags=re.I)
    p = re.sub(r"\([^)]*\)", " ", p)
    p = FLUFF_SUFFIX.sub(" ", p)
    p = p.replace("&", " and ").replace("/", " / ")
    p = re.sub(r"\bengineering\b", "engineer", p, flags=re.I)
    p = re.sub(r"\s+", " ", p).strip(" -–—•|·,;:")
    raw_tokens = re.findall(r"[^\W\d_][\w+#.]*|[&/+]", p)
    role_noise = _COUNTRY_NAME_WORDS | _MONTHS | {
        "remote", "hybrid", "onsite", "relocation", "relocate", "visa", "sponsorship",
        "available", "immediately", "salary", "negotiable", "preferred", "preferably",
        "location", "located", "based", "summer", "winter", "spring", "autumn",
    }
    toks: list[tuple[str, bool]] = []  # (token, adjacent_to_previous)
    prev_connector = True
    for rt in raw_tokens:
        low = rt.lower()
        if low in CONNECTORS:
            prev_connector = True
            continue
        if low in LEVEL_WORDS or low in role_noise:
            continue
        adjacent = bool(toks) and not prev_connector
        if len(low) > 1:
            toks.append((low, adjacent))
        prev_connector = False
    if not toks:
        return []
    words = [t for t, _ in toks]
    suffix_positions = [i for i, t in enumerate(words) if t in ROLE_SUFFIXES]
    if not suffix_positions:
        return [" ".join(words[-4:])] if len(words) <= 5 else []
    out: list[str] = []
    consumed_until = 0
    for pos in suffix_positions:
        suffix = words[pos]
        pre = toks[consumed_until:pos][-3:]
        consumed_until = pos + 1
        if not pre:
            if suffix not in {"intern", "trainee", "apprentice"}:
                out.append(suffix)
            continue
        out.append(f"{pre[-1][0]} {suffix}")
        for tok, _adj in pre[:-1]:
            if len(tok) >= 3 and tok != suffix:
                out.append(f"{tok} {suffix}")
        if len(pre) >= 2 and pre[-1][1] and pre[-2][0] != suffix:
            out.append(" ".join([pre[-2][0], pre[-1][0], suffix]))
    return list(dict.fromkeys(out))


def extract_role_candidates(text: str) -> list[tuple[str, float]]:
    """Infer target job titles from any resume. Returns ranked (term, score)."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    scored: dict[str, float] = defaultdict(float)
    evidence: dict[str, list[str]] = defaultdict(list)

    def add(raw: str, weight: float, source: str) -> None:
        raw = raw.strip()
        if not raw:
            return
        for v in _role_variants(raw):
            if 3 <= len(v) <= 45 and re.search(r"[a-z]", v):
                scored[v] += weight
                if source not in evidence[v]:
                    evidence[v].append(source)

    flat = re.sub(r"\s+", " ", text)
    seek_rx = re.compile(
        r"\b(?:seeking|looking for|searching for|targeting|open to|interested in"
        r"|wanting to work as|want to work as|desired role(?:\s*:)?"
        r"|seeking a position as|goal(?:\s*:)?)\s+"
        r"(?:a|an|the\s+)?([^.;\n]{2,100}?)"
        r"(?:\s+(?:role|position|job|opportunity))?(?=[.;\n])", re.I)
    for m in seek_rx.finditer(flat):
        for part in re.split(r"\bor\b|;|,", m.group(1), flags=re.I):
            part = part.strip(" -–—")
            if part:
                add(part, 12, "objective")

    # Headline / title lines before the first recognised section heading
    header_lines: list[str] = []
    for ln in lines:
        if is_heading(ln):
            break
        header_lines.append(ln)
        if len(header_lines) >= 12:
            break
    name_line = clean_line(header_lines[0]) if header_lines else ""
    name_norm = normalize_key(name_line)
    for ln in header_lines:
        low = ln.lower()
        if any(x in low for x in ("@", "http", "www.", "linkedin", "github", "page ", "curriculum")):
            continue
        if not re.search(r"[^\W\d_]", ln):
            continue
        if normalize_key(ln) == name_norm:
            continue
        if any(ch in ln for ch in "|•·"):
            for seg in re.split(r"[|•·]", ln):
                seg = seg.strip()
                if 1 <= len(seg.split()) <= 6 and normalize_key(seg) != name_norm:
                    # Titles with a real role word outrank skill-like headline segments
                    add(seg, 10 if _has_role_suffix(seg) else 5, "headline")
        elif _has_role_suffix(ln):
            add(ln, 10, "headline")

    # Experience-section title lines: "Title — Company Dates" / "Title - Company" / "Title at Company"
    section = None
    exp_seen = 0
    for ln in lines:
        h = is_heading(ln)
        if h:
            section = h
            continue
        if section != "experience":
            continue
        low_ln = ln.lower()
        if "page " in low_ln or re.search(r"\bpage\s+\d+", low_ln):
            continue
        if "| page" in low_ln or re.search(r"\b(cv|resume|résumé)\b", low_ln) and "|" in ln:
            continue
        if "|" in ln:
            # Metadata lines (location/date/contract) and "Title | Company | Dates"
            # headers: only use the first segment and only if it looks like a title.
            left = ln.split("|", 1)[0].strip()
            if (left and len(left) <= 70 and len(left.split()) <= 7
                    and _has_role_suffix(left)
                    and not re.search(r"\b(?:19|20)\d{2}\b|\d{1,2}\.\d{1,2}\.", left)):
                weight = max(5.0, 8.0 - exp_seen)
                add(left, weight, "experience")
                exp_seen += 1
            continue
        m = (re.match(r"^(.{2,70}?)\s+[—–]\s+(.{2,100})$", ln)
             or re.match(r"^(.{2,70}?)\s+-\s+(.{2,100})$", ln)
             or re.match(r"^(.{2,70}?)\s+(?:at|@)\s+(.{2,100})$", ln, re.I))
        if not m:
            continue
        left = m.group(1).strip()
        if left.isupper() or len(left.split()) > 9 or normalize_key(left) == name_norm:
            continue
        # Dates like "2021 - March 2023" or "December 2021 - March 2023" are not titles
        if re.search(r"\b(?:19|20)\d{2}\b", left) and not _has_role_suffix(left):
            continue
        has_suffix = _has_role_suffix(left)
        if has_suffix or _title_case_like(left):
            weight = max(5.0, 8.0 - exp_seen)
            add(left, weight, "experience")
            exp_seen += 1

    ranked = sorted(scored.items(), key=lambda kv: (-kv[1], kv[0]))
    return ranked


# -----------------------------------------------------------------------------
# Generic skill-phrase extraction from a resume's own Skills / Capabilities section
# -----------------------------------------------------------------------------

_SKILL_GENERIC = {
    "skills", "core skills", "key skills", "main skills", "technical skills",
    "familiar with", "currently learning", "programming", "network", "networks",
    "platforms", "tools", "technologies", "systems", "rules", "data", "business",
    "solutions", "services", "development", "security", "testing", "communication",
    "teamwork", "leadership", "management", "languages", "others", "misc",
}


# Standalone sub-headings inside a Skills section (skipped, not turned into skills)
_SKILL_SUBHEADINGS = {
    "skills", "core skills", "key skills", "main skills", "technical skills",
    "soft skills", "hard skills", "other skills", "additional skills", "familiar with",
    "also familiar with", "currently learning", "currently studying", "nice to have",
    "comfortable with", "working knowledge", "tools", "tools & platforms",
    "tools and platforms", "programming", "programming languages", "frameworks",
    "libraries", "databases", "cloud", "devops",
}

# Inline skills lines such as "Skills: Excel, SQL, budgeting" or
# "Technical Skills - Python, Git" (very common resume format)
_INLINE_SKILLS_RX = re.compile(
    r"^(?:(?:technical|core|key|professional|main|relevant|soft|hard|other)\s+)?"
    r"(?:skills?|competenc(?:y|ies)|capabilities|expertise"
    r"|tools(?:\s*(?:&|and)\s*platforms)?|tech(?:nical)?\s+stack)"
    r"\s*[:\-–—]\s*(.+)$", re.I)


def _joined_skill_lines(lines: list[str]) -> str:
    """Join PDF-wrapped skill lines while keeping separate lines/bullets apart."""
    out: list[str] = []
    buf, prev_raw = "", ""
    for raw in lines:
        raw_s = raw.strip()
        ln = clean_line(raw_s)
        if not ln:
            continue
        if not buf:
            buf, prev_raw = ln, raw_s
            continue
        prev_last = prev_raw.rstrip()[-1:] if prev_raw else ""
        first = ln[:1]
        if prev_last in ":,;" or buf.endswith((",", ";")):
            # category/list continues on the next line
            buf += " " + ln
        elif prev_last in "·•|" or prev_last in ".!?":
            out.append(buf)
            buf = ln
        elif first.isupper() or first.isdigit() or first in "✓✔•·-–—":
            # A wrapped single-word tail such as "Firestore Security\nRules."
            if len(ln.split()) <= 2 and ln.endswith(".") and prev_last not in "·•|":
                buf += " " + ln
            else:
                out.append(buf)
                buf = ln
        else:
            # lower-case continuation of a wrapped line
            buf += " " + ln
        prev_raw = raw_s
    if buf:
        out.append(buf)
    return "\n".join(out)


def extract_skill_phrases(text: str) -> list[str]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    section, chunks = None, []
    for ln in lines:
        s = clean_line(ln)
        m = _INLINE_SKILLS_RX.match(s)
        if m and (len(s) > 72 or len(s.split()) > 8):
            # Long inline list: definitely content, even if it starts like a heading
            section = "skills"
            chunks.append(m.group(1))
            continue
        h = is_heading(ln)
        if h:
            section = h
            if m:  # inline list short enough to also look like a heading
                chunks.append(m.group(1))
            continue
        if section == "skills":
            if normalize_key(s.rstrip(" :")) in _SKILL_SUBHEADINGS:
                continue
            chunks.append(ln)
    joined = _joined_skill_lines(chunks)
    raw_items: list[str] = []
    for line in joined.splitlines():
        line = re.sub(r"^[^\w(+]+", "", line).strip().rstrip(".;")
        if not line:
            continue
        for seg in re.split(r"\s*[·•|;]\s*", line):
            for part in _split_top_level(seg, {","}):
                part = part.strip()
                if ":" in part:
                    left, right = part.split(":", 1)
                    right = right.strip(" .;")
                    if (right and not re.fullmatch(r"[\d\s:./-]+", right)
                            and len(left.split()) <= 4 and len(left) <= 40):
                        part = right
                bits = [part]
                if re.search(r"\s/\s", part):
                    bits = [b.strip() for b in re.split(r"\s+/\s+", part)]
                for b in bits:
                    b = re.sub(r"\s+", " ", b).strip(" -–—•·,;:")
                    if not b or len(b) < 2 or len(b) > 48:
                        continue
                    if len(b.split()) > 6 or not re.search(r"[^\W\d_]", b):
                        continue
                    if b.lower() in _SKILL_GENERIC:
                        continue
                    raw_items.append(b)
    out: list[str] = []
    seen: set[str] = set()
    for it in raw_items:
        k = it.lower()
        if k not in seen and k not in _SKILL_GENERIC:
            seen.add(k)
            out.append(it)
    return out[:70]


def _split_top_level(s: str, seps: set[str]) -> list[str]:
    parts, cur, depth = [], [], 0
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth = max(0, depth - 1)
        if depth == 0 and ch in seps:
            part = "".join(cur).strip()
            if part:
                parts.append(part)
            cur = []
        else:
            cur.append(ch)
    part = "".join(cur).strip()
    if part:
        parts.append(part)
    return parts


# -----------------------------------------------------------------------------
# Generic keyword extraction (relevance / profile summary)
# -----------------------------------------------------------------------------

_KEYWORD_STOP_EXTRA = {
    "experience", "experiences", "skill", "skills", "work", "working", "works",
    "team", "teams", "project", "projects", "development", "developing",
    "knowledge", "ability", "strong", "excellent", "good", "years", "year",
    "role", "position", "job", "company", "candidate", "required", "require",
    "requirements", "responsibility", "responsibilities", "benefits", "apply",
    "application", "applications", "looking", "seeking", "plus", "nice",
    "must", "well", "new", "related", "field", "degree", "bachelor", "master",
    "english", "finnish", "using", "used", "use", "including", "include",
    "etc", "tools", "platform", "technologies", "technology", "systems",
    "system", "data", "business", "solutions", "solution", "services", "service",
    "based", "hands", "understanding", "familiar", "proficient", "professional",
    "present", "ongoing", "current", "currently", "learning", "built", "build",
    "developed", "designed", "implemented", "created", "managed", "led",
    "worked", "helped", "improved", "ensured", "ensure", "ensuring", "fixed",
    "fix", "resolved", "identified", "analyzed", "analysed", "tested",
    "testing", "provided", "including", "included", "responsible", "various",
    "across", "within", "also", "may", "will", "can", "per", "via", "one",
    "two", "three", "four", "five", "six", "first", "second", "high", "low",
    "medium", "time", "times", "week", "weeks", "month", "months", "day", "days",
    "page", "oct", "nov", "dec", "jan", "feb", "mar", "apr", "may", "jun",
    "jul", "aug", "sep", "sept", "mon", "tue", "wed", "thu", "fri", "sat", "sun",
}
_MONTHS = {"january", "february", "march", "april", "may", "june", "july",
           "august", "september", "october", "november", "december"}
# Function words from common European languages so keyword extraction and
# TF-IDF similarity stay useful for resumes/jobs that are not in English.
_MULTILINGUAL_STOP = set("""
ja on ei se että kun niin kuin myös sekä kanssa joka jotka olen ollut ovat tai mutta jos vain
yli alle asti läpi avulla aikana työtä työn työssä vuoden vuotta vuosien hyvä hyvät
och att det som en ett på för med av till den är om har jag inte eller men var från vid kan ska
också efter under över mellan genom
og å en et på for med av til er om har jeg ikke eller men var fra ved kan skal også etter
under over mellom gjennom
und der die das den dem des ein eine einen einem einer mit für von zu im in am an auf
aus bei als auch oder aber nicht sich ich wir sie es ist sind war waren wird werden haben
hat hatte kann können sowie über unter durch nach vor zwischen mehr sehr zum zur vom beim
noch nur bereits
le la les de des du un une et en à au aux pour par avec sans sur sous dans entre vers chez
que qui quoi dont où ce cet cette ces mon ma mes votre notre nos vos leur leurs est sont
été être avoir ont plus moins très bien aussi mais ou donc car comme si tout tous toute
toutes autre autres même
el la los las un una unos unas de del al a en y o que por para con sin sobre entre hasta
desde hacia como donde cuando se su sus mi mis tu tus nuestro nuestra es son fue fueron ser
estar está están hay ha han he has hemos más menos muy también pero sino porque pues aunque
todo toda todos todas otro otra otros otras mismo misma
o a os as um uma uns umas de do da dos das em no na nos nas por para com sem sobre entre
até desde como onde quando se seu sua seus suas meu minha nosso nossa é são foi foram ser
estar está estão há mais menos muito muita também mas porque pois embora todo toda todos
todas outro outra outros outras mesmo mesma
il lo la i gli le un uno una di del dello della dei degli delle a al allo alla ai agli alle
da dal dallo dalla dai dagli dalle in nel nello nella nei negli nelle con su sul sullo sulla
sui sugli sulle per tra fra e ed o od ma che chi cui quale quali come dove quando se suo sua
suoi sue mio mia nostro nostra è sono era erano essere avere hanno ho hai più meno molto
molta anche perché poiché tutto tutta tutti tutte altro altra altri altre stesso stessa
de het een en van voor met aan op in te dat die dit deze is zijn was waren worden wordt
hebben heeft had kan kunnen niet geen ook maar of als bij uit door over onder tussen naar
om tot nog al zeer meer minder onze hun zich wij ik je jouw uw
""".split())
# Resume section titles in several languages (otherwise they dominate keywords
# of non-English resumes and make every posting look "relevant").
_RESUME_SECTION_WORDS = {
    "profile", "profil", "summary", "zusammenfassung", "objective", "education",
    "ausbildung", "studium", "formation", "formacion", "koulutus", "utbildning",
    "experience", "erfahrung", "berufserfahrung", "arbeitserfahrung", "experiencia",
    "experiencia profesional", "experiencia laboral", "tyokokemus", "arbetslivserfarenhet",
    "arbeidserfaring", "werkervaring", "skills", "fähigkeiten", "fahigkeiten", "kenntnisse",
    "kompetenzen", "competences", "competences techniques", "habilidades", "competencias",
    "conocimientos", "competenze", "taidot", "osaaminen", "kompetenser", "färdigheter",
    "fardigheter", "ferdigheter", "kompetanse", "vaardigheden", "projects", "projekte",
    "projekte", "projets", "proyectos", "projektit", "certifications", "zertifikate",
    "zertifizierungen", "certificaciones", "certificações", "sertifikaatit", "certifieringar",
    "training", "weiterbildung", "fortbildung", "formation continue", "languages", "sprachen",
    "langues", "idiomas", "linguas", "kielet", "språk", "sprak", "sprok", "interests",
    "references", "referenzen", "contact", "kontakt", "kontakty", "details", "achievements",
    "auszeichnungen", "honors", "awards", "publications", "hobbies", "volunteer", "freiwilliges",
}
_RESUME_SECTION_WORDS |= {normalize_key(w) for w in list(_RESUME_SECTION_WORDS)}
_RESUME_SECTION_WORDS.discard("")
_MULTILINGUAL_STOP |= _RESUME_SECTION_WORDS
_KEYWORD_STOP = (set(ENGLISH_STOP_WORDS) | _KEYWORD_STOP_EXTRA | _MONTHS
                 | _LOCATION_STOPWORDS | _MULTILINGUAL_STOP)


def extract_keywords(text: str, top_n: int = 30) -> list[str]:
    t = str(text or "")
    # Remove URLs, emails, bare domains, phone numbers
    t = re.sub(r"https?://\S+|www\.\S+|\S+@\S+", " ", t)
    t = re.sub(r"\b[\w-]+\.(?:com|fi|org|net|io|dev|app|co|uk|ch|se|no|de|fr|ai|me|info|tech|xyz)(?:/\S*)?", " ", t, flags=re.I)
    t = re.sub(r"\+?\d[\d\s()\-]{6,}\d", " ", t)
    lines = [ln for ln in t.splitlines() if ln.strip()]
    exclude: set[str] = set()
    # Remove the person's name and contact/headline lines from the resume header
    # (short lines before the first recognised section heading).
    for ln in lines[:8]:
        if is_heading(ln):
            break
        cand = clean_line(ln)
        if not cand or len(cand.split()) > 5:
            continue
        low = cand.lower()
        if any(x in low for x in ("@", "http", "www.", "page ")) or re.search(r"\d{3}", cand):
            continue
        exclude.update(w for w in normalize_key(cand).split() if len(w) > 2)
    # Remove company names from experience header lines
    for ln in lines:
        m = (re.match(r"^.{2,70}?\s+[—–]\s+(.{2,100})$", ln)
             or re.match(r"^.{2,70}?\s+-\s+(.{2,100})$", ln)
             or re.match(r"^.{2,70}?\s+(?:at|@)\s+(.{2,100})$", ln, re.I))
        if not m:
            continue
        right = m.group(1)
        right = re.split(r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*\d{4}", right, maxsplit=1, flags=re.I)[0]
        right = re.split(r"\b(?:19|20)\d{2}\b", right, maxsplit=1)[0]
        right = right.split("·")[0].split("|")[0].split(",")[0]
        exclude.update(w for w in normalize_key(right).split() if len(w) > 2)
    tokens: list[str] = []
    for raw_tok in re.findall(r"[^\W\d_][\w+#.]*", t.lower()):  # Unicode-aware
        x = raw_tok.strip(".")
        if (len(x) >= 3 and x not in _KEYWORD_STOP and x not in exclude
                and not x.isdigit() and not any(ch.isdigit() for ch in x)):
            tokens.append(x)
    uni = Counter(tokens)
    bigrams = Counter()
    for a, b in zip(tokens, tokens[1:]):
        if a != b:
            bigrams[f"{a} {b}"] += 1
    scores: dict[str, float] = {}
    for term, c in uni.items():
        scores[term] = c * (1.0 + 0.08 * (len(term) - 3))
    for term, c in bigrams.items():
        if c >= 2:
            scores[term] = c * 2.0
    ranked = sorted(scores.items(), key=lambda kv: (-kv[1], kv[0]))
    out: list[str] = []
    for term, _sc in ranked:
        if any(term != o and term in o and o.startswith(term + " ") for o in out):
            continue
        out.append(term)
        if len(out) >= top_n:
            break
    return out


# -----------------------------------------------------------------------------
# Skill regexes (built-in lexicon + resume phrases)
# -----------------------------------------------------------------------------

def _skill_regex(aliases):
    alts = "|".join(re.escape(a) for a in sorted(aliases, key=len, reverse=True))
    return re.compile(rf"(?<![\w])(?:{alts})(?![\w])", re.I)


SKILL_PATTERNS = {name: _skill_regex(aliases) for name, aliases in SKILLS.items()}


def extract_skills(txt: str) -> set[str]:
    return {name for name, rx in SKILL_PATTERNS.items() if rx.search(txt or "")}


_PHRASE_REGEX_CACHE: dict[str, re.Pattern] = {}
_LOOSE_PHRASE_REGEX_CACHE: dict[str, re.Pattern] = {}


def phrase_regex(phrase: str) -> re.Pattern:
    key = phrase.strip().lower()
    if key not in _PHRASE_REGEX_CACHE:
        esc = re.escape(phrase.strip())
        esc = esc.replace(r"\ ", r"[\s\-]+")
        _PHRASE_REGEX_CACHE[key] = re.compile(
            rf"(?<![\w]){esc}(?![\w])", re.I)
    return _PHRASE_REGEX_CACHE[key]


def loose_phrase_regex(phrase: str) -> re.Pattern:
    """Like phrase_regex but tolerates inflection/compound suffixes, e.g.
    German 'Softwareentwickler' also matches 'Softwareentwicklerin', Finnish
    'sairaanhoitaja' also matches 'sairaanhoitajaa'. Used for translated
    search terms only (original terms stay exact to avoid false hits)."""
    key = phrase.strip().lower()
    if key not in _LOOSE_PHRASE_REGEX_CACHE:
        esc = re.escape(phrase.strip())
        esc = esc.replace(r"\ ", r"[\s\-]+")
        _LOOSE_PHRASE_REGEX_CACHE[key] = re.compile(
            rf"(?<![\w]){esc}\w*", re.I)
    return _LOOSE_PHRASE_REGEX_CACHE[key]


def compile_phrase_patterns(phrases: list[str]) -> list[tuple[str, re.Pattern]]:
    out, seen = [], set()
    for p in phrases:
        k = p.lower().strip()
        if k and k not in seen:
            seen.add(k)
            out.append((p, phrase_regex(p)))
    return out


# -----------------------------------------------------------------------------
# Profile object / analysis
# -----------------------------------------------------------------------------

@dataclass
class ResumeProfile:
    label: str
    text: str
    known_skills: set[str]
    skill_phrases: list[str]
    phrase_patterns: list[tuple[str, re.Pattern]]


@dataclass
class Profile:
    resumes: dict[str, ResumeProfile]
    roles: list[str]
    keywords: list[str]
    skill_phrases: list[str]
    known_skills: set[str]
    languages: set[str]


def analyze_resumes(resumes: dict[str, str]) -> Profile:
    profiles: dict[str, ResumeProfile] = {}
    all_known: set[str] = set()
    all_phrases: list[str] = []
    seen_phrases: set[str] = set()
    for label, content in resumes.items():
        known = extract_skills(content)
        phrases = extract_skill_phrases(content)
        all_known |= known
        for p in phrases:
            if p.lower() not in seen_phrases:
                seen_phrases.add(p.lower())
                all_phrases.append(p)
        profiles[label] = ResumeProfile(
            label=label, text=content, known_skills=known, skill_phrases=phrases,
            phrase_patterns=compile_phrase_patterns(phrases),
        )
    combined = "\n\n".join(resumes.values())
    roles = [t for t, _sc in extract_role_candidates(combined)][:12]
    if not roles:
        # fallback for resumes without recognisable titles: use top skill phrases / keywords
        roles = all_phrases[:MAX_INFERRED_TERMS] or extract_keywords(combined, 8)[:MAX_INFERRED_TERMS]
    keywords = extract_keywords(combined, top_n=30)
    languages = set()
    for content in resumes.values():
        lang = detect_language(content)
        if lang != "unknown":
            languages.add(lang)
    return Profile(
        resumes=profiles, roles=roles, keywords=keywords, skill_phrases=all_phrases,
        known_skills=all_known, languages=languages,
    )


def print_profile_summary(profile: Profile) -> None:
    print("\n" + "=" * 78)
    print("RESUME ANALYSIS")
    print("=" * 78)
    print("Resume(s): " + ", ".join(profile.resumes))
    detected = ", ".join(sorted(profile.languages)) or "unknown"
    print(f"Detected language(s): {detected}")
    print("\nInferred target roles / titles:")
    for i, role in enumerate(profile.roles[:10], 1):
        print(f"  {i:>2}. {role}")
    # skills display: canonical lexicon skills first + extracted skill phrases
    display_skills: list[str] = []
    seen = set()
    for s in list(profile.known_skills) + profile.skill_phrases:
        k = s.lower()
        if k not in seen:
            seen.add(k)
            display_skills.append(s)
    if display_skills:
        print("\nSkills recognised: " + ", ".join(display_skills[:18]))
        if len(display_skills) > 18:
            print(f"  ... and {len(display_skills) - 18} more")
    if profile.keywords:
        print("\nKey focus areas: " + ", ".join(profile.keywords[:14]))


def _clean_term(t: str) -> str:
    t = re.sub(r"\s+", " ", t or "").strip(" ,;|-")
    return t.lower()


def choose_search_terms(profile: Profile, cli_terms: str | None) -> list[str]:
    if cli_terms:
        terms = []
        for part in re.split(r"[,;]", cli_terms):
            term = _clean_term(part)
            if term and term not in terms:
                terms.append(term)
        if not terms:
            raise SystemExit("--terms was empty.")
        return terms

    default_terms = [_clean_term(r) for r in profile.roles[:MAX_INFERRED_TERMS]]
    default_terms = list(dict.fromkeys(t for t in default_terms if t))
    if not default_terms:
        default_terms = [k for k in profile.keywords[:3]]
    print("\nProposed search terms (job titles / role keywords):")
    for i, t in enumerate(default_terms, 1):
        print(f"  {i}. {t}")
    print("\nPress Enter to accept, or type your own terms separated by commas")
    print("(tip: 3-6 terms works well; fewer is faster, more finds broader results).")
    while True:
        try:
            ans = input("Search terms > ").strip()
        except (EOFError, KeyboardInterrupt):
            raise SystemExit("\nCancelled.")
        if not ans:
            if default_terms:
                return default_terms
            print("  No default terms were inferred - please type at least one.")
            continue
        terms = []
        for part in re.split(r"[,;]", ans):
            term = _clean_term(part)
            if term and term not in terms:
                terms.append(term)
        if terms:
            return terms
        print("  Please enter at least one term.")

# =============================================================================
# SCAM DETECTION (heuristic - a flag is a reason to look closer, not a verdict)
# =============================================================================

def _rule(label, weight, pattern):
    return (label, weight, re.compile(pattern, re.I))


# Sentences that *exclude* candidate payments ("we will not pay fees to agencies",
# "no registration fee", "you don't need to buy equipment") are blanked before the
# payment rule runs so legitimate employer disclaimers are not flagged.
_NEGATED_PAYMENT = re.compile(
    r"\b(?:will not|does not|do not|won't|don't|never|cannot|can't)\s+(?:be\s+)?"
    r"(?:required\s+to\s+|have\s+to\s+|need\s+to\s+)?(?:pay|purchase|buy)\b[^.\n]{0,60}"
    r"|\bno\s+(?:need|requirement|obligation)\s+to\s+(?:pay|purchase|buy)\b[^.\n]{0,50}"
    r"|\bno\s+(?:\w+\s+){0,2}fees?\b[^.\n]{0,40}"
    r"|\bwithout\s+(?:paying|purchasing|buying|any)\b[^.\n]{0,50}"
    r"|\bfree\s+of\s+(?:charge|cost)\b[^.\n]{0,40}"
    r"|\b(?:fee|fees|deposit)\s+(?:is|are|will\s+be)\s+(?:fully\s+)?(?:covered|paid|reimbursed|provided|borne)\b[^.\n]{0,40}"
    r"|\b(?:we|employer|company|client|university)\s+(?:will\s+)?(?:cover|pay|pay\s+for|reimburse)s?\b[^.\n]{0,40}\b(?:fee|fees|deposit)\b",
    re.I,
)

SCAM_RULES = [
    _rule("asks candidate to pay fees/deposit/equipment", 5,
          r"\b(?:registration|processing|application|admin|starter kit|onboarding|training)\s+fee"
          r"|\bpay\s+(?:a\s+|an?\s+|the\s+|upfront\s+|up-front\s+|us\b|now\b)[^.\n]{0,30}?\b(?:deposit|fee)s?\b"
          r"|\bpay\s+(?:us|me|now|directly|in advance|upfront|up front)\b"
          r"|\bpay\s*(?:[$€£]\s*\d+|\d+\s*(?:usd|eur|gbp|dollars|euros?))\b"
          r"|\b(?:purchase|buy)\s+(?:your own\s+)?(?:equipment|laptop|computer|software|tools)\b"
          r"|\brefundable deposit\b"),
    _rule("wire transfer / crypto / gift cards", 4,
          r"wire transfer|western union|moneygram|bitcoin|crypto(currency)? payment|gift cards?|cashier'?s? che(ck|que)"),
    _rule("asks for passport/ID/bank details up front", 4,
          r"(send|provide|submit)\s+(us\s+)?(a\s+)?(copy of\s+)?(your\s+)?(passport|id card|national id|bank (account|details)|social security|ssn)"),
    _rule("recruiting via chat apps", 3,
          r"whatsapp|telegram|wechat|viber|text (us|me) (at|on)"),
    _rule("interview only via chat", 3,
          r"(interview|assessment)\s+(will be\s+|is\s+)?(conducted\s+)?(via|on|through|over)\s+(whatsapp|telegram|text|chat|skype)"),
    _rule("unrealistic earnings promise", 3,
          r"guaranteed (income|salary|pay)|make money (from home|online|fast)|passive income"
          r"|earn (up to )?[\u20ac$\u00a3]?\s?\d{2,5}\s?(eur|usd|\u20ac|\$|\u00a3)?\s?(per|a|/)\s?(day|hour|week)"),
    _rule("typical scam job type (reshipping, payment processing, mystery shopper)", 3,
          r"package (forwarding|reshipping)|re-?shipping|payment (processor|processing agent)"
          r"|process payments? (for|on behalf)|mystery shopper|envelope stuffing|money mule|rebate processor"),
    _rule("'no experience / instant hire' pitch", 2,
          r"no experience (needed|required|necessary)|no (cv|resume) (needed|required)|no interview"
          r"|hired (immediately|instantly|on the spot)|instant(ly)? hir"),
    _rule("URL shortener in posting", 2, r"bit\.ly|tinyurl|cutt\.ly|rb\.gy|goo\.gl|is\.gd"),
    _rule("urgency / hype language", 1,
          r"urgent(ly)? (hiring|needed|required)|act now|limited (slots|spots|positions)"),
]
FREE_EMAIL_RE = re.compile(
    r"[\w.+-]+@(?:gmail|googlemail|yahoo|hotmail|outlook|live|aol|icloud|proton(?:mail)?|gmx|mail|yandex|zoho)\.[a-z.]{2,}", re.I)
GENERIC_COMPANIES = {"", "confidential", "confidential company", "private employer",
                     "anonymous", "hiring", "hiring manager", "recruiter", "company"}


def assess_scam(rec):
    score, flags = 0, []
    desc, company = rec["description"], rec["company"].strip().lower()
    haystack = f"{rec['title']}\n{_NEGATED_PAYMENT.sub(' ', desc)}\n{rec['emails']}"
    for label, weight, rx in SCAM_RULES:
        if rx.search(haystack):
            score += weight
            flags.append(label)
    if FREE_EMAIL_RE.search(haystack):
        score += 3
        flags.append("contact uses a free personal email address")
    if company in GENERIC_COMPANIES:
        score += 2
        flags.append("missing or generic company name")
    if len(desc) == 0:
        score += 1
        flags.append("no description")
    elif len(desc) < 250:
        score += 1
        flags.append("very short description")
    letters = [c for c in desc if c.isalpha()]
    if len(letters) > 150 and sum(c.isupper() for c in letters) / len(letters) > 0.35:
        score += 1
        flags.append("mostly capital letters")
    if desc.count("!") > 5:
        score += 1
        flags.append("excessive exclamation marks")
    hi, interval = rec["_salary_max"], str(rec["_salary_interval"]).lower()
    if pd.notna(hi) and (("hour" in interval and hi > 150) or ("year" in interval and hi > 400000)):
        score += 2
        flags.append("salary looks unrealistically high")
    return score, flags


def scam_label(score):
    if score >= SCAM_THRESHOLD:
        return "POTENTIALLY SCAM"
    if score >= SUSPICIOUS_THRESHOLD:
        return "SUSPICIOUS"
    return ""


# =============================================================================
# FEATURE 7: COMPANY PLAUSIBILITY (quality_flags) + "WORTH YOUR TIME" SCORE
# =============================================================================
# Everything here is offline and deterministic: no extra network requests.

# Legal forms / filler words ignored when comparing a company name to a domain.
_COMPANY_LEGAL_SUFFIXES = {
    "oy", "oyj", "ab", "abp", "as", "asa", "aps", "ltd", "limited", "ltda",
    "inc", "incorporated", "llc", "llp", "lp", "gmbh", "mbh", "ag", "kg", "ug",
    "ohg", "se", "sa", "sas", "sarl", "srl", "spa", "snc", "bv", "nv", "plc",
    "pvt", "pte", "sl", "sro", "sp", "co", "corp", "corporation", "company",
}
_GENERIC_COMPANY_WORDS = {
    "the", "and", "of", "group", "holding", "holdings", "solutions", "solution",
    "services", "service", "consulting", "consultants", "consultant", "partners",
    "partner", "international", "global", "europe", "tech", "technology",
    "technologies", "digital", "systems",
}
_GENERIC_EMPLOYER_KEYS = {
    normalize_key(c) for c in GENERIC_COMPANIES if normalize_key(c)
} | {"n a", "na", "none", "unknown", "not specified", "not disclosed",
     "undisclosed", "private", "employer", "company name"}
_GENERIC_DOMAIN_SECTION_LABELS = {
    "co", "com", "net", "org", "gov", "edu", "ac", "or", "ne", "go", "gob",
    "nic", "mil", "sch",
}

_EMAIL_DOMAIN_RE = re.compile(
    r"[A-Za-z0-9._%+\-]+@([A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,})")
_URL_IN_TEXT_RE = re.compile(r"(?:https?://|www\.)[^\s<>\"'`]+", re.I)
_EMAIL_IN_TEXT_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)+")

_FREE_MAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "yahoo.co.uk", "yahoo.fi", "yahoo.de",
    "yahoo.fr", "yahoo.es", "yahoo.it", "yahoo.se", "hotmail.com", "hotmail.co.uk",
    "hotmail.fi", "hotmail.de", "hotmail.fr", "hotmail.es", "hotmail.it", "hotmail.se",
    "outlook.com", "outlook.fi", "outlook.de", "outlook.fr", "live.com", "live.fi",
    "live.se", "live.de", "live.fr", "msn.com", "aol.com", "icloud.com", "me.com",
    "mac.com", "proton.me", "protonmail.com", "protonmail.ch", "pm.me", "gmx.com",
    "gmx.de", "gmx.net", "gmx.at", "gmx.ch", "gmx.fi", "mail.com", "mail.ru",
    "yandex.com", "yandex.ru", "zoho.com", "zohomail.com", "web.de", "freenet.de",
    "t-online.de", "seznam.cz", "centrum.cz", "wp.pl", "o2.pl", "onet.pl",
    "interia.pl", "libero.it", "virgilio.it", "laposte.net", "orange.fr", "free.fr",
    "sfr.fr", "wanadoo.fr", "telenet.be", "ziggo.nl", "kpnmail.nl", "home.nl",
    "hetnet.nl", "tele2.se", "telia.com", "telia.fi", "suomi24.fi", "luukku.com",
    "elisanet.fi", "saunalahti.fi", "netikka.fi", "jippii.fi",
}
_FREE_MAIL_ROOT_LABELS = {
    "gmail", "googlemail", "yahoo", "hotmail", "outlook", "live", "aol", "icloud",
    "protonmail", "proton", "gmx", "yandex", "zoho",
}
# Job boards and applicant-tracking systems: a mention is expected/neutral.
_PLATFORM_DOMAINS = {
    "indeed.com", "linkedin.com", "glassdoor.com", "google.com", "monster.com",
    "stepstone.com", "stepstone.de", "stepstone.at", "stepstone.ch", "duunitori.fi",
    "jobly.fi", "oikotie.fi", "jobs.ch", "jobup.ch", "arbetsformedlingen.se",
    "platsbanken.se", "nav.no", "finn.no", "jobindex.dk", "welcometothejungle.com",
    "xing.com", "kununu.com", "jobs.ie", "irishjobs.ie", "reed.co.uk", "totaljobs.com",
    "cv-library.co.uk", "jobs.ac.uk", "gradcracker.com", "greenhouse.io", "lever.co",
    "workday.com", "myworkdayjobs.com", "teamtailor.com", "recruitee.com",
    "smartrecruiters.com", "workable.com", "bamboohr.com", "personio.com",
    "personio.de", "ashbyhq.com", "jobvite.com", "icims.com", "taleo.net",
    "successfactors.com", "oraclecloud.com", "sapsf.com",
}
_NEUTRAL_LINK_DOMAINS = {
    "facebook.com", "instagram.com", "twitter.com", "x.com", "youtube.com",
    "youtu.be", "tiktok.com", "github.com", "gitlab.com", "medium.com",
    "wikipedia.org", "crunchbase.com", "bloomberg.com",
}
_SHORT_LINK_DOMAINS = {
    "bit.ly", "tinyurl.com", "cutt.ly", "rb.gy", "goo.gl", "is.gd", "shorturl.at",
    "t.co", "rebrand.ly", "ow.ly", "buff.ly", "tiny.cc", "lnkd.in", "surl.li",
}
_RISKY_APPLY_DOMAINS = _SHORT_LINK_DOMAINS | {
    "forms.gle", "docs.google.com", "drive.google.com", "forms.office.com",
    "jotform.com", "typeform.com", "surveymonkey.com", "forms.zohopublic.com",
    "t.me", "telegram.me", "wa.me", "chat.whatsapp.com", "linktr.ee",
}

# Sentences that explicitly reject agencies/headhunters ("... may not submit
# resumes", "does not accept unsolicited ...", "no agencies please") are
# boilerplate on legitimate employer ads and must not be flagged.
_AGENCY_NEGATION_RE = re.compile(
    r"\b(?:do|does|did|will|would|shall|should|may|must|can|are|is)?\s*not\s+"
    r"(?:accept|consider|pay|respond|review|submit|forward|work|use|engage|hire)\b"
    r"|\bno\s+(?:agenc(?:y|ies)|headhunt\w*|recruit\w*|staffing|unsolicited)\b"
    r"|\bunsolicited\b"
    r"|\b(?:agencies|headhunters?|recruiters?)\s*[:,]?\s*(?:please\s+)?"
    r"(?:do not|don't|must not|should not|may not)\b",
    re.I,
)
_AGENCY_SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+|\n+")

_AGENCY_RE = re.compile(
    r"\b(?:hiring\s+)?on behalf of (?:our|a|the|its) (?:client|clients|customer)\b"
    r"|\bfor (?:our|a|one of our) (?:client|clients|customer)\b"
    r"|\bour client (?:is|seeks|is looking|is seeking|is hiring|offers|operates|has)\b"
    r"|\bthe client (?:is|seeks|is looking|is seeking)\b"
    r"|\bconfidential (?:client|employer|company)\b"
    r"|\brecruit(?:ment|ing) (?:agency|firm|company|consultancy)\b"
    r"|\bstaffing (?:agency|firm|company)\b|\bemployment agency\b"
    r"|\bexecutive search\b|\bheadhunt(?:er|ers|ing)\b"
    r"|\bwe are (?:a|an) (?:recruitment|recruiting|staffing|headhunting|"
    r"executive search) (?:agency|firm|company|consultancy|boutique)\b"
    r"|\brekrytointitoimisto\b|\bhenkilöstöpalvelu(?:yhtiö|yritys)?\b"
    r"|\bhenkilöstövuokraus\b|\btyövoimavuokraus\b"
    r"|\b(?:etsimme|haemme|rekrytoimme)[^.\n]{0,40}\basiakkaallemme\b"
    r"|\basiakasyrityksellemme\b|\basiakkaamme (?:etsii|hakee)\b"
    r"|\bbemanningsföretag\b|\brekryteringsföretag\b|\bför vår kund\b"
    r"|\bå vår kunds vägnar\b|\bzeitarbeit\b|\bpersonalvermittlung\b"
    r"|\bpersonalberatung\b|\bfür unseren kunden\b|\bunser kunde (?:ist|sucht)\b"
    r"|\bim auftrag unseres kunden\b|\bagence de recrutement\b"
    r"|\bcabinet de recrutement\b|\bpour notre client\b"
    r"|\bpour le compte de notre client\b|\buitzendbureau\b|\bwervingsbureau\b"
    r"|\bvoor onze klant\b|\bagenzia per il lavoro\b|\bsocietà di selezione\b"
    r"|\bper nostro cliente\b|\bagencia de (?:empleo|selección)\b"
    r"|\bpara nuestro cliente\b",
    re.I,
)
_AGENCY_COMPANY_RE = re.compile(
    r"\b(?:recruit\w*|staffing\w*|headhunt\w*|employment agency\w*|"
    r"personnel(?:\s+services?)?\w*|resourcing\w*|interim\w*|"
    r"bemanning\w*|rekrytering\w*|zeitarbeit\w*|personalvermittlung\w*|uitzend\w*|"
    r"työvuokraus\w*|henkilöstöpalvelu\w*)",
    re.I,
)
_CAREERS_HOST_RE = re.compile(
    r"(?:^|[.-])(?:careers?|jobs?|join|apply|recruit|rekry|urat?|tyopaikat)(?:[.-]|$)",
    re.I,
)
_CAREERS_URL_RE = re.compile(
    r"(?:careers?|jobs?|join[-_]?us|work[-_]?(?:with|for)[-_]?us|apply|application|"
    r"vacanc(?:y|ies)|tyopaikat|työpaikat|rekry|avoimet|urat?|karriere|"
    r"stellen(?:angebote)?|bewerben|emploi|recrutement|carriere|carrière|vacature|"
    r"sollicit|lavora(?:connoi)?|concorsi|lediga(?:jobb)?|ansokan|ansökan|arbete)",
    re.I,
)


def _domain_in(domain: str, domains) -> bool:
    d = text(domain).lower().strip(".")
    return bool(d) and any(d == x or d.endswith("." + x) for x in domains)


def _is_free_mail_domain(domain: str) -> bool:
    d = text(domain).lower().strip(".")
    if not d:
        return False
    if d in _FREE_MAIL_DOMAINS or any(d.endswith("." + p) for p in _FREE_MAIL_DOMAINS):
        return True
    labels = d.split(".")
    if len(labels) == 2 and labels[0] in _FREE_MAIL_ROOT_LABELS:
        return True
    return (len(labels) == 3 and labels[0] in _FREE_MAIL_ROOT_LABELS
            and labels[1] in {"co", "com", "net", "org"})


def _domain_brand_parts(domain: str) -> tuple[list[str], str]:
    d = text(domain).lower().strip(".")
    if d.startswith("www."):
        d = d[4:]
    raw_parts = [p for p in d.split(".") if p]
    parts = [re.sub(r"[^a-z0-9]", "", p) for p in raw_parts]
    parts = [p for p in parts if p]
    if len(parts) >= 2:
        parts = parts[:-1]                                 # drop TLD
        while len(parts) >= 2 and parts[-1] in _GENERIC_DOMAIN_SECTION_LABELS:
            parts = parts[:-1]                             # .co.uk / .com.fi etc.
    return parts, "".join(parts)


def _company_name_words(company: str) -> list[str]:
    words = [w for w in normalize_key(company).split() if w]
    if not words:
        return []
    while len(words) > 1 and words[-1] in _COMPANY_LEGAL_SUFFIXES:
        words.pop()
    while len(words) > 1 and words[0] in _COMPANY_LEGAL_SUFFIXES:
        words.pop(0)
    return words


def _company_tokens(company: str) -> list[str]:
    words = _company_name_words(company)
    if not words:
        return []
    distinct = [w for w in words if len(w) >= 2 and w not in _COMPANY_LEGAL_SUFFIXES
                and w not in _GENERIC_COMPANY_WORDS]
    if not distinct:
        distinct = [w for w in words if len(w) >= 2 and w not in _COMPANY_LEGAL_SUFFIXES]
    if not distinct:
        distinct = [w for w in words if len(w) >= 2] or words
    return distinct


def _company_matches_domain(company: str, domain: str) -> bool:
    """Loose check: does an email/careers domain look like this company?
    Handles legal forms (Oy/AB/GmbH...), joined names, subdomains, acronyms."""
    words = _company_name_words(company)
    tokens = _company_tokens(company)
    parts, joined = _domain_brand_parts(domain)
    if not tokens or not parts or not joined:
        return False
    part_set = set(parts)
    full_compact = "".join(words)
    compact = "".join(tokens)
    for key in {full_compact, compact}:
        if not key:
            continue
        if key == joined or key in part_set:
            return True
        if len(key) >= 4 and (key in joined
                              or (len(joined) >= 4 and joined in key)):
            return True
    if len(tokens) >= 2:
        acronym = "".join(t[0] for t in tokens)
        if len(acronym) >= 2 and acronym in part_set:
            return True
        if len(acronym) >= 3 and any(p.startswith(acronym) for p in parts):
            return True
    for tok in tokens:
        if len(tok) >= 4 and (tok in joined or tok in part_set):
            return True
        if 2 <= len(tok) < 4 and tok in part_set:
            return True
    return False


def _link_domain(url: str) -> str:
    u = text(url).strip().strip("<>\"'")
    if not u:
        return ""
    if u.lower().startswith("www."):
        u = "http://" + u
    try:
        host = urlparse(u).hostname or ""
    except ValueError:
        return ""
    host = host.lower().strip(".")
    while host.startswith("www."):
        host = host[4:]
    return host if "." in host else ""


def _is_risky_apply_domain(domain: str) -> bool:
    return _domain_in(domain, _RISKY_APPLY_DOMAINS)


def _looks_like_careers_or_apply_link(url: str) -> bool:
    u = text(url)
    if not u:
        return False
    try:
        parsed = urlparse(u if "://" in u else "http://" + u)
    except ValueError:
        return bool(_CAREERS_URL_RE.search(u))
    host = (parsed.hostname or "").lower()
    if _CAREERS_HOST_RE.search(host):
        return True
    return bool(_CAREERS_URL_RE.search((parsed.path or "") + "?" + (parsed.query or "")))


def _extract_email_domains(*chunks) -> list[str]:
    out: list[str] = []
    for chunk in chunks:
        blob = chunk if isinstance(chunk, str) else text(chunk)
        if not blob:
            continue
        for m in _EMAIL_DOMAIN_RE.finditer(blob):
            d = m.group(1).lower().strip(".")
            if d and d not in out:
                out.append(d)
    return out


def company_plausibility(rec) -> list[str]:
    """Offline company/application plausibility checks for one posting.

    Returns a list of human-readable `quality_flags`:
      - missing / generic employer name
      - contact email domain vs company name (incl. free mailboxes)
      - recruitment-agency / intermediary wording or company name
      - careers/application links on unrelated, form, messaging or short-link domains
    """
    flags: list[str] = []
    company = text(rec.get("company"))
    comp_key = normalize_key(company)
    desc_raw = text(rec.get("description"))
    desc = html_to_text(desc_raw) if "<" in desc_raw else desc_raw
    job_url = text(rec.get("job_url"))

    no_employer = (not comp_key) or (comp_key in _GENERIC_EMPLOYER_KEYS)
    if no_employer:
        flags.append("missing or generic employer name")

    # --- email domain vs company name ---
    domains = _extract_email_domains(rec.get("emails"), desc_raw)
    free_domains, mismatch_domains = [], []
    for d in domains:
        if _is_free_mail_domain(d):
            if d not in free_domains:
                free_domains.append(d)
        elif _domain_in(d, _PLATFORM_DOMAINS) or _domain_in(d, _NEUTRAL_LINK_DOMAINS):
            continue
        elif not no_employer and not _company_matches_domain(company, d):
            if d not in mismatch_domains:
                mismatch_domains.append(d)
    if free_domains:
        flags.append("contact uses free mailbox @" + ", @".join(sorted(free_domains))
                     + " instead of a company domain")
    if mismatch_domains:
        flags.append("email domain " + ", ".join(sorted(mismatch_domains))
                     + " doesn't match company name '" + company + "'")

    # --- generic agency / intermediary patterns ---
    agency_desc = " ".join(sent for sent in _AGENCY_SENTENCE_SPLIT_RE.split(desc[:8000])
                           if sent and not _AGENCY_NEGATION_RE.search(sent))
    agency_text = f"{company}\n{text(rec.get('title'))}\n{agency_desc}"
    m = _AGENCY_RE.search(agency_text)
    if m:
        snippet = re.sub(r"\s+", " ", m.group(0)).strip(" .,;:")
        flags.append(f"recruitment-agency/intermediary wording ('{snippet[:45]}')")
    elif _AGENCY_COMPANY_RE.search(company):
        flags.append("company name suggests a staffing/recruitment agency")

    # --- careers / application link check ---
    link_urls = [u.rstrip(".,;:!?)]}>'\"")
                 for u in _URL_IN_TEXT_RE.findall(desc_raw)]
    risky: list[str] = []
    unrelated: list[str] = []
    for u in link_urls:
        d = _link_domain(u)
        if not d:
            continue
        if _is_risky_apply_domain(d):
            if d not in risky:
                risky.append(d)
            continue
        if not no_employer and _company_matches_domain(company, d):
            continue                                          # on the company's own site
        if _domain_in(d, _PLATFORM_DOMAINS) or _domain_in(d, _NEUTRAL_LINK_DOMAINS):
            continue
        if _looks_like_careers_or_apply_link(u) and d not in unrelated:
            unrelated.append(d)
    jd = _link_domain(job_url)
    if jd and _is_risky_apply_domain(jd) and jd not in risky:
        risky.append(jd)
    if risky:
        flags.append("application link uses form/messaging/short-link service ("
                     + ", ".join(sorted(risky)) + ")")
    if unrelated:
        flags.append("careers/application link points to unrelated domain ("
                     + ", ".join(sorted(unrelated)) + ")")
    return list(dict.fromkeys(flags))


def _opt_float(v) -> float | None:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return f if np.isfinite(f) else None


def _coerce_posted_date(raw):
    """Best-effort parse of date_posted -> datetime.date (or None)."""
    if raw is None:
        return None
    if isinstance(raw, str) and raw.strip().lower() in {
            "", "nan", "nat", "none", "unknown", "null"}:
        return None
    try:
        if bool(pd.isna(raw)):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if not isinstance(raw, str) and hasattr(raw, "year") and hasattr(raw, "month") \
            and hasattr(raw, "day"):
        try:
            return date(int(raw.year), int(raw.month), int(raw.day))
        except (TypeError, ValueError):
            return None
    s = text(raw)
    if not s or s.lower() in {"nan", "nat", "none", "unknown", "null"}:
        return None
    try:
        return datetime.fromisoformat(s.replace("Z", "+00:00")).date()
    except ValueError:
        pass
    m = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})[./](\d{1,2})[./](\d{4})", s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        day, month = (a, b) if (a > 12 or b <= 12) else (b, a)
        try:
            return date(y, month, day)
        except ValueError:
            return None
    return None


def freshness_score(date_posted, now=None) -> int:
    """0-100 freshness from date_posted; unknown dates get a neutral value."""
    posted = _coerce_posted_date(date_posted)
    if posted is None:
        return APPLY_UNKNOWN_DATE_SCORE
    if isinstance(now, datetime):
        ref = now.date()
    elif isinstance(now, date):
        ref = now
    else:
        ref = datetime.now().date()
    age = max(0, (ref - posted).days)
    if age <= 0:
        return 100
    if age <= 2:
        return 95
    if age <= 5:
        return 88
    if age <= 7:
        return 80
    if age <= 14:
        return 65
    if age <= 21:
        return 50
    if age <= 30:
        return 38
    if age <= 45:
        return 22
    if age <= 60:
        return 10
    return 0


_RICH_HEADING_RE = re.compile(
    r"\b(?:responsibilit(?:y|ies)|requirements?|qualifications?|your profile|"
    r"about (?:us|the role|the team)|what you(?:'ll|’ll| will) do|we offer|benefits?|"
    r"skills?|experience|tasks?|aufgaben|profil|voraussetzungen|wir bieten|"
    r"tehtävät|tehtäväkuvaus|odotamme|tarjoamme|koulutus|osaaminen|edellytykset|"
    r"arbetsuppgifter|kvalifikationer|vi erbjuder|om tjänsten|tâches|"
    r"profil recherché|avantages|compétences|responsabilités|"
    r"verantwoordelijkheden|functie-eisen|wat wij bieden|mansioni|requisiti|"
    r"cosa offriamo|responsabilidades|requisitos|ofrecemos)\b",
    re.I,
)
_BULLET_LINE_RE = re.compile(r"(?m)^\s*(?:[-*•·▪◦–]|\d+[.)])\s+")
_DETAIL_GROUPS = [
    re.compile(r"\b(?:requirements?|qualifications?|skills?|experience|years?|profil|"
               r"osaaminen|koulutus|edellytykset|voraussetzungen|erfahrung|"
               r"kvalifikationer|compétences|requisitos|requisiti)\b", re.I),
    re.compile(r"\b(?:salary|palkka|palkkaus|gehalt|salaire|lön|benefits?|we offer|"
               r"tarjoamme|edut|bonus|equity|vacation|holiday|loma|urlaub|congés|"
               r"vacaciones|ferie)\b", re.I),
    re.compile(r"\b(?:remote|hybrid|on-site|etätyö|toimisto|flexible|joustava|"
               r"full[- ]time|kokoaikainen|permanent|vakituinen|part[- ]time|"
               r"osa-aikainen|working hours|työaika|määräaikainen)\b", re.I),
    re.compile(r"(?:@|\b(?:apply|hae|rekry|contact|yhteystiedot|send your|liitä|"
               r"ansökan|bewerben|postuler|solliciteer)\b)", re.I),
]


def description_richness(desc: str) -> int:
    """0-100: length + structure (bullets/sections) + concrete detail signals."""
    d = str(desc or "")
    if not d.strip():
        return 0
    words = len(d.split())
    if words >= 350:
        length_pts = 45
    elif words >= 250:
        length_pts = 43
    elif words >= 180:
        length_pts = 40
    elif words >= 120:
        length_pts = 35
    elif words >= 80:
        length_pts = 28
    elif words >= 50:
        length_pts = 20
    elif words >= 25:
        length_pts = 12
    elif words >= 10:
        length_pts = 5
    else:
        length_pts = 2
    bullets = len(_BULLET_LINE_RE.findall(d))
    if bullets == 0 and d.count("•") >= 2:
        bullets = d.count("•")
    bullet_pts = min(12, bullets * 2)
    headings = {m.group(0).lower() for m in _RICH_HEADING_RE.finditer(d)}
    heading_pts = min(13, len(headings) * 3)
    structure_pts = min(25, bullet_pts + heading_pts)
    detail_hits = sum(1 for rx in _DETAIL_GROUPS if rx.search(d))
    numbers = len(re.findall(r"\d+(?:[.,]\d+)?", d))
    detail_pts = min(30, detail_hits * 6 + (4 if numbers >= 2 else 0))
    return int(max(0, min(100, length_pts + structure_pts + detail_pts)))


def apply_likelihood_score(row, now=None) -> int:
    """'Worth your time' score (0-100): resume match (50%), freshness (20%),
    description richness (15%) and trust (15%: scam-free + company plausibility
    + ghost signals). Scam postings are hard-capped."""
    def get(key, default=None):
        try:
            v = row.get(key, default)
        except AttributeError:
            return default
        return default if v is None else v

    match = _opt_float(get("match_score"))
    match = 50.0 if match is None else min(100.0, max(0.0, match))
    fresh = float(freshness_score(get("date_posted"), now=now))
    rich = float(description_richness(text(get("description"))))

    trust = 100.0
    scam_sc = _opt_float(get("scam_score")) or 0.0
    if scam_sc > 0:
        trust -= APPLY_TRUST_SCAM_STEP * scam_sc
    qtext = text(get("quality_flags"))
    q_items = [x for x in qtext.split("; ") if x.strip()] if qtext else []
    trust -= APPLY_TRUST_QUALITY_STEP * len(q_items)
    gtext = text(get("ghost_flags"))
    g_items = [x for x in gtext.split("; ") if x.strip()] if gtext else []
    trust -= APPLY_TRUST_GHOST_STEP * len(g_items)
    trust = min(100.0, max(0.0, trust))

    score = (APPLY_WEIGHTS["match"] * match + APPLY_WEIGHTS["fresh"] * fresh
             + APPLY_WEIGHTS["rich"] * rich + APPLY_WEIGHTS["trust"] * trust)
    label = text(get("scam_label"))
    if not label and scam_sc > 0:
        label = scam_label(scam_sc)
    if label == "POTENTIALLY SCAM":
        score = min(score, APPLY_SCAM_CAP)
    elif label == "SUSPICIOUS":
        score = min(score, APPLY_SUSPICIOUS_CAP)
    return int(round(min(100.0, max(0.0, score))))


def add_apply_scores(df, now=None) -> pd.DataFrame:
    """Adds the blended `apply_score` column (does not mutate the input df)."""
    df = df.copy()
    if df.empty:
        df["apply_score"] = pd.Series(dtype="int64")
        return df
    ref = now if now is not None else datetime.now()
    rows = df.to_dict("records")
    df["apply_score"] = [apply_likelihood_score(r, now=ref) for r in rows]
    return df


# =============================================================================
# FINNISH REQUIREMENT + SENIORITY DETECTION
# =============================================================================

FI_OPTIONAL = re.compile(
    r"finnish[^.;\n]{0,40}(plus|advantage|asset|beneficial|nice to have|merit|not (required|necessary|needed))"
    r"|(no|not)\s+(need|require|requiring)[^.;\n]{0,30}finnish|without finnish", re.I)
FI_REQUIRED = re.compile(
    r"(fluent|fluency|excellent|good|strong|native|proficient|working knowledge)[^.;\n]{0,25}\bfinnish\b"
    r"|\bfinnish\b[^.;\n]{0,40}(required|mandatory|must|essential|needed)"
    r"|suomen kielen (taito|erinomainen)|sujuva suomen", re.I)
FI_MENTION = re.compile(r"\bfinnish\b|suomen kiel|suomea", re.I)


def finnish_requirement(desc):
    if FI_OPTIONAL.search(desc):
        return "Finnish optional"
    if FI_REQUIRED.search(desc):
        return "Finnish likely required"
    if FI_MENTION.search(desc):
        return "Finnish mentioned"
    return ""


LEVELS = ["Junior", "Mid", "Senior"]

_MID_SENIOR = re.compile(r"mid[- ]?senior", re.I)
_TITLE_JUNIOR = re.compile(
    r"\b(?:junior|jr\.?|entry[- ]level|graduate|trainee|intern|internship|apprentice|early[- ]career|new grad)\b", re.I)
_TITLE_MID = re.compile(r"\b(?:mid[- ]?level|mid|intermediate)\b", re.I)
_TITLE_SENIOR = re.compile(
    r"\b(?:senior|sr\.?|lead|principal|staff|head of|architect|director)\b", re.I)
_TITLE_TIER = re.compile(r"\b(?:tier|level|lvl|l)\s?-?\s?([123])\b", re.I)  # SOC L1/L2/L3

_YEARS_RE = re.compile(
    r"(?<!\d)(\d{1,2})\s*(?:\+|plus)?\s*(?:(?:-|\u2013|to)\s*(\d{1,2})\s*)?(?:\+\s*)?years?", re.I)

_DESC_JUNIOR = re.compile(
    r"entry[- ]level|recent graduates?|graduate (?:program(?:me)?|role|position|scheme)"
    r"|new grads?|early[- ]career|no (?:prior|previous) (?:work )?experience"
    r"|internship|trainee program", re.I)
_DESC_SENIOR = re.compile(
    r"senior[- ]level|seasoned|extensive experience|lead(?:ing)? a team"
    r"|mentor(?:ing)? (?:junior|other|less|team)|technical leadership|principal engineer", re.I)


def _title_levels(title):
    t, levels = title, set()
    if _MID_SENIOR.search(t):
        levels |= {"Mid", "Senior"}
        t = _MID_SENIOR.sub(" ", t)
    if _TITLE_JUNIOR.search(t):
        levels.add("Junior")
    if _TITLE_MID.search(t):
        levels.add("Mid")
    if _TITLE_SENIOR.search(t):
        levels.add("Senior")
    m = _TITLE_TIER.search(t)
    if m:
        levels.add(LEVELS[int(m.group(1)) - 1])
    return levels


def _years_required(desc):
    lows = []
    for m in _YEARS_RE.finditer(desc):
        ctx = desc[max(0, m.start() - 70): m.end() + 70].lower()
        if "experience" in ctx and int(m.group(1)) <= 20:
            lows.append(int(m.group(1)))
    return max(lows) if lows else None


def detect_seniority(title, desc):
    """Returns (label, basis). Label: Junior, Mid, Senior, a combination
    like Junior/Mid, or 'Not specified'."""
    levels = _title_levels(title)
    if levels:
        return "/".join(l for l in LEVELS if l in levels), "title"
    years = _years_required(desc)
    if years is not None:
        level = "Junior" if years <= 1 else "Mid" if years <= 4 else "Senior"
        return level, f"{years}+ years experience asked"
    j, s = bool(_DESC_JUNIOR.search(desc)), bool(_DESC_SENIOR.search(desc))
    if j and not s:
        return "Junior", "description wording"
    if s and not j:
        return "Senior", "description wording"
    return "Not specified", ""


# =============================================================================
# SOURCE 1: JobSpy (Indeed, LinkedIn, Google Jobs, Glassdoor)
# =============================================================================

class UnsupportedCountry(Exception):
    pass


_REGION_CODE = re.compile(r"^[A-Z]{1,2}\d{1,2}$")


def clean_location_text(raw: str) -> str:
    """Tidy scraped locations, e.g. Indeed's 'Helsinki, F19, Finland' -> 'Helsinki, Finland'."""
    s = re.sub(r"\s+", " ", text(raw)).strip(" ,")
    if not s:
        return ""
    parts = [p.strip() for p in s.split(",") if p.strip()]
    kept = [p for p in parts if not _REGION_CODE.match(p)]
    return ", ".join(kept or parts)


def records_from_jobspy(df, term, location):
    out = []
    for row in df.to_dict("records"):
        lo, hi = num(row.get("min_amount")), num(row.get("max_amount"))
        interval, currency = text(row.get("interval")), text(row.get("currency"))
        salary = ""
        if pd.notna(lo) or pd.notna(hi):
            salary = (f"{'' if pd.isna(lo) else int(lo)}-"
                      f"{'' if pd.isna(hi) else int(hi)} {currency} {interval}").strip()
        emails = row.get("emails")
        if isinstance(emails, (list, tuple)):
            emails = ", ".join(str(e) for e in emails if e)
        out.append(make_record(
            source=text(row.get("site")) or "jobspy",
            title=text(row.get("title")),
            company=text(row.get("company")),
            location=clean_location_text(row.get("location")),
            date_posted=text(row.get("date_posted")),
            job_url=text(row.get("job_url")),
            salary=salary,
            is_remote=text(row.get("is_remote")),
            emails=text(emails),
            description=text(row.get("description")),
            search_term=term,
            search_location=location,
            _salary_max=hi,
            _salary_interval=interval,
        ))
    return out


def _google_query(term: str, loc: LocationTarget) -> str:
    if HOURS_OLD <= 24:
        horizon = "in the last 24 hours"
    elif HOURS_OLD <= 168:
        horizon = "in the last week"
    elif HOURS_OLD <= 720:
        horizon = "in the last month"
    else:
        horizon = ""
    if loc.kind == "city":
        q = f"{term} jobs near {loc.display}"
    else:
        q = f"{term} jobs in {loc.country_name}"
    return " ".join(x for x in [q, horizon] if x)


def _call_jobspy_site(site: str, term: str, loc: LocationTarget, results_wanted: int):
    kwargs = dict(
        site_name=[site],
        search_term=term,
        location=loc.jobspy_location,
        country_indeed=loc.jobspy_country or "usa",
        results_wanted=max(1, int(results_wanted)),
        hours_old=HOURS_OLD,
        verbose=0,
    )
    if site == "linkedin":
        kwargs["fetch_description"] = bool(LINKEDIN_FETCH_DESCRIPTION)
    if site == "google":
        kwargs["google_search_term"] = _google_query(term, loc)
    return scrape_jobs(**kwargs)


def run_jobspy_site(site: str, term: str, loc: LocationTarget, results_wanted: int):
    """Try one JobSpy site/query with retries.
    Returns (records, warnings, error). On failure records is [] and error is set."""
    last_error = ""
    warnings: list[str] = []
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            df = _call_jobspy_site(site, term, loc, results_wanted)
        except Exception as exc:  # noqa: BLE001 - scrapers fail in many ways
            msg = str(exc)
            if "invalid country" in msg.lower():
                raise UnsupportedCountry(loc.country_name) from exc
            last_error = f"{type(exc).__name__}: {exc}"
            if attempt < MAX_RETRIES:
                time.sleep(RETRY_BACKOFF_SECONDS * attempt)
            continue
        if df is None:
            last_error = "no data returned"
        else:
            errors = df.attrs.get("errors") or {}
            warns = df.attrs.get("warnings") or {}
            err = errors.get(site)
            w = warns.get(site) or []
            if not isinstance(w, list):
                w = [str(w)]
            warnings = [str(x) for x in w]
            if not err:
                new = records_from_jobspy(df, term, loc.display)
                return new, warnings, ""
            last_error = str(err)
        if attempt < MAX_RETRIES:
            time.sleep(RETRY_BACKOFF_SECONDS * attempt)
    return [], warnings, last_error or "unknown error"


def collect_jobspy(records, stats, terms, loc: LocationTarget, results_wanted: int,
                   sites: list[str]):
    if not sites:
        return
    tasks = [(term, site) for term in terms for site in sites]
    total = len(tasks)
    health = {site: {"consecutive": 0, "disabled": False} for site in sites}
    for idx, (term, site) in enumerate(tasks, 1):
        if health[site]["disabled"]:
            log.info("[%d/%d] %s | %s -> skipped (too many errors earlier)", idx, total, site, term)
            stats.append({"phase": "jobspy", "source": site, "term": term,
                          "location": loc.display, "count": 0, "seconds": 0.0,
                          "error": "skipped after repeated errors", "warnings": 0,
                          "skipped": True})
            continue
        log.info("[%d/%d] %s | %s", idx, total, site, term)
        t0 = time.time()
        new, warnings, err = [], [], ""
        try:
            new, warnings, err = run_jobspy_site(site, term, loc, results_wanted)
        except UnsupportedCountry as exc:
            err = f"country not supported: {exc}"
        except Exception as exc:  # noqa: BLE001
            err = f"{type(exc).__name__}: {exc}"
        secs = time.time() - t0
        if err:
            log.warning("  -> failed: %s", err)
            health[site]["consecutive"] += 1
            if health[site]["consecutive"] >= SITE_DISABLE_AFTER:
                health[site]["disabled"] = True
                log.warning("  %s failed %d time(s) in a row - skipping it for the rest of this run",
                            site, health[site]["consecutive"])
        else:
            health[site]["consecutive"] = 0
            records.extend(new)
            extra = f" ({len(warnings)} detail warnings)" if warnings else ""
            log.info("  -> %d jobs%s", len(new), extra)
        stats.append({"phase": "jobspy", "source": site, "term": term,
                      "location": loc.display, "count": len(new),
                      "seconds": round(secs, 1), "error": err,
                      "warnings": len(warnings)})
        time.sleep(DELAY_SECONDS + random.uniform(0, 2))


# --- Commute ring helpers (use CITY_COORDS_BY_COUNTRY / NEARBY_PLACES_BY_COUNTRY) ---

_PLACE_POINTS_CACHE: dict[str, list[tuple[str, tuple[str, ...], float, float]]] = {}
_RING_CACHE: dict[tuple[str, str, float], list[tuple[str, tuple[str, ...], float]]] = {}
_RING_NAMES_CACHE: dict[tuple[str, str, float], set[str]] = {}


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Great-circle distance in kilometres."""
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(min(1.0, a)))


def _norm_names(*names: str) -> tuple[str, ...]:
    out: list[str] = []
    for n in names:
        k = normalize_key(n)
        if k and k not in out:
            out.append(k)
    return tuple(out)


def _place_points(country_key: str) -> list[tuple[str, tuple[str, ...], float, float]]:
    """All known places in a country: (display, (normalized names), lat, lon)."""
    if country_key not in _PLACE_POINTS_CACHE:
        pts: list[tuple[str, tuple[str, ...], float, float]] = []
        for city, (la, lo) in CITY_COORDS_BY_COUNTRY.get(country_key, {}).items():
            pts.append((city, _norm_names(city, *CITY_LOCAL_ALIASES.get(city, [])), la, lo))
        for town, (la, lo) in NEARBY_PLACES_BY_COUNTRY.get(country_key, {}).items():
            names = _norm_names(town)
            if names:
                pts.append((town, names, la, lo))
        _PLACE_POINTS_CACHE[country_key] = pts
    return _PLACE_POINTS_CACHE[country_key]


def city_coordinates(city: str, country_key: str):
    """(names, lat, lon) for a catalogue city (also accepts local aliases), or None."""
    want = normalize_key(city)
    if not want:
        return None
    for name, (lat, lon) in CITY_COORDS_BY_COUNTRY.get(country_key, {}).items():
        names = _norm_names(name, *CITY_LOCAL_ALIASES.get(name, []))
        if want in names:
            return names, lat, lon
    return None


def commute_ring_details(city: str, country_key: str, within_km: float):
    """[(display, normalized names, km)] for places within within_km of city (incl. city itself)."""
    km = float(within_km)
    key = (normalize_key(city), country_key, round(km, 3))
    if key in _RING_CACHE:
        return _RING_CACHE[key]
    target = city_coordinates(city, country_key)
    ring: list[tuple[str, tuple[str, ...], float]] = []
    if target is not None:
        t_names, t_lat, t_lon = target
        for display, names, lat, lon in _place_points(country_key):
            if set(names) & set(t_names):
                dist = 0.0
            else:
                dist = haversine_km(t_lat, t_lon, lat, lon)
            if dist <= km + 1e-9:
                ring.append((display, names, round(dist, 1)))
        ring.sort(key=lambda x: (x[2], x[0]))
    _RING_CACHE[key] = ring
    return ring


def ring_place_names(loc: LocationTarget) -> set[str]:
    """Normalized names of every place inside the commute ring (empty if no --within)."""
    if loc.kind != "city" or not loc.city or not loc.within_km:
        return set()
    key = (normalize_key(loc.city), loc.country_key, round(float(loc.within_km), 3))
    if key not in _RING_NAMES_CACHE:
        names: set[str] = set()
        for _display, nm, _dist in commute_ring_details(loc.city, loc.country_key, loc.within_km):
            names.update(nm)
        _RING_NAMES_CACHE[key] = names
    return set(_RING_NAMES_CACHE[key])


def ring_display_names(loc: LocationTarget, exclude_city: bool = True) -> list[str]:
    if loc.kind != "city" or not loc.city or not loc.within_km:
        return []
    city_key = normalize_key(loc.city)
    out: list[str] = []
    seen: set[str] = set()
    for display, names, _dist in commute_ring_details(loc.city, loc.country_key, loc.within_km):
        if exclude_city and city_key in names:
            continue
        k = normalize_key(display)
        if k and k not in seen:
            seen.add(k)
            out.append(display)
    return out


def _mentions_other_country(loc: LocationTarget, hay: str) -> bool:
    """True if the haystack clearly names a country other than the target's."""
    for ck, info in LOCATION_CATALOGUE.items():
        if ck == loc.country_key:
            continue
        for nm in [info["name"], *info.get("aliases", [])]:
            nk = normalize_key(nm)
            if len(nk) >= 3 and f" {nk} " in hay:
                return True
    return False


def distance_for_location(loc: LocationTarget, location_text: str) -> float:
    """Approx. km from the target city to the place named in a posting's location.
    Returns 0.0 for the target city itself, NaN when it cannot be determined."""
    if loc.kind != "city" or not loc.city:
        return float("nan")
    hay = f" {normalize_key(location_text)} "
    if not hay.strip():
        return float("nan")
    target = city_coordinates(loc.city, loc.country_key)
    if target is None:
        direct = _norm_names(loc.city, *CITY_LOCAL_ALIASES.get(loc.city, []))
        return 0.0 if any(f" {n} " in hay for n in direct) else float("nan")
    t_names, t_lat, t_lon = target
    if any(f" {n} " in hay for n in t_names):
        return 0.0
    if _mentions_other_country(loc, hay):
        # e.g. "Baden, Austria" must not be read as the Swiss town Baden
        return float("nan")
    best = float("nan")
    for _display, names, lat, lon in _place_points(loc.country_key):
        if any(f" {n} " in hay for n in names):
            d = haversine_km(t_lat, t_lon, lat, lon)
            if not math.isfinite(best) or d < best:
                best = d
    return round(best, 1) if math.isfinite(best) else float("nan")


def parse_within_arg(raw) -> float:
    """Parse --within: '30', '30km', '30 km' -> 30.0 (must be > 0 and <= MAX_TRANSLATION_KM)."""
    m = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*(?:km)?\s*$", str(raw or ""), re.I)
    if not m:
        raise SystemExit(f"--within expects a distance in km (e.g. --within 30), got {raw!r}.")
    km = float(m.group(1).replace(",", "."))
    if not math.isfinite(km) or km <= 0:
        raise SystemExit("--within must be greater than 0 km.")
    if km > MAX_TRANSLATION_KM:
        raise SystemExit(f"--within supports at most {MAX_TRANSLATION_KM:g} km.")
    return km


def apply_commute_filter(df, loc: LocationTarget):
    """Adds `distance_km` (city targets only); when loc.within_km is set, drops
    postings known to lie outside the commute ring (Remote ones are kept)."""
    if loc.kind != "city" or not loc.city or df.empty:
        return df
    df = df.copy()
    df["distance_km"] = [distance_for_location(loc, text(l)) for l in df["location"]]
    if loc.within_km:
        dist = df["distance_km"].to_numpy(dtype=float)
        remote = (df["remote_track"].astype(str).eq("Remote").to_numpy()
                  if "remote_track" in df.columns else np.zeros(len(df), dtype=bool))
        keep = ~(np.isfinite(dist) & (dist > float(loc.within_km)) & ~remote)
        removed = int((~keep).sum())
        if removed:
            log.info("Commute ring %g km around %s: dropped %d posting(s) outside the ring",
                     loc.within_km, loc.city, removed)
        df = df[keep].reset_index(drop=True)
    return df


# --- Multilingual search terms -------------------------------------------------

_KNOWN_LANGUAGE_CODES = {
    "en", "fi", "sv", "de", "fr", "nl", "es", "it", "pt", "pl", "da", "no", "cs",
    "et", "lv", "lt", "is", "el", "hu", "ro", "sk", "sl", "hr", "bg", "uk", "sr",
    "mt", "ru", "tr", "ar",
}


def _translation_values(value) -> list[str]:
    if isinstance(value, str):
        vals = [value]
    elif isinstance(value, (list, tuple, set)):
        vals = [str(v) for v in value]
    else:
        vals = []
    out: list[str] = []
    seen: set[str] = set()
    for v in vals:
        s = re.sub(r"\s+", " ", str(v or "")).strip()
        k = normalize_key(s)
        if k and k not in seen:
            seen.add(k)
            out.append(s)
    return out


def normalize_glossary(raw: dict | None) -> dict[str, dict[str, list[str]]]:
    """Canonical glossary: {normalized source phrase: {lang or '*': [translations]}}."""
    out: dict[str, dict[str, list[str]]] = {}
    if not isinstance(raw, dict):
        return out
    for phrase, langs in raw.items():
        pk = normalize_key(phrase)
        if not pk or not isinstance(langs, dict):
            continue
        entry: dict[str, list[str]] | None = None
        for lang, value in langs.items():
            lk = str(lang or "").strip().lower()
            vals = _translation_values(value)
            if not lk or not vals:
                continue
            if entry is None:
                entry = out.setdefault(pk, {})
            bucket = entry.setdefault(lk, [])
            known = {normalize_key(v) for v in bucket}
            for v in vals:
                if normalize_key(v) not in known:
                    bucket.append(v)
                    known.add(normalize_key(v))
    return out


def merge_glossaries(*canons: dict[str, dict[str, list[str]]] | None) -> dict[str, dict[str, list[str]]]:
    """Combine canonical glossaries; earlier ones take priority / come first."""
    out: dict[str, dict[str, list[str]]] = {}
    for canon in canons:
        if not canon:
            continue
        for pk, langs in canon.items():
            entry = out.setdefault(pk, {})
            for lang, vals in langs.items():
                bucket = entry.setdefault(lang, [])
                known = {normalize_key(v) for v in bucket}
                for v in vals:
                    if normalize_key(v) not in known:
                        bucket.append(v)
                        known.add(normalize_key(v))
    return out


_BUILTIN_GLOSSARY_CANON: dict[str, dict[str, list[str]]] | None = None


def builtin_glossary() -> dict[str, dict[str, list[str]]]:
    """Canonical (normalized) form of the editable SEARCH_GLOSSARY above."""
    global _BUILTIN_GLOSSARY_CANON
    if _BUILTIN_GLOSSARY_CANON is None:
        _BUILTIN_GLOSSARY_CANON = normalize_glossary(SEARCH_GLOSSARY)
    return _BUILTIN_GLOSSARY_CANON


def target_languages_for(loc: LocationTarget) -> list[str]:
    """Local job-market languages for the target country (never includes English)."""
    langs = [l for l in COUNTRY_LANGUAGES.get(loc.country_key, []) if l and l != "en"]
    return list(dict.fromkeys(langs))


def translations_for(phrase: str, target_languages, glossary=None,
                     max_per_language: int = MAX_TRANSLATIONS_PER_TERM,
                     max_total: int = MAX_TRANSLATIONS_PER_TERM) -> list[str]:
    """Translations of an English phrase for the requested languages (from the
    glossary, or a canonical glossary passed explicitly). Takes the first
    translation of each language first, then second variants, up to max_total."""
    langs = [str(l).lower() for l in (target_languages or []) if l and str(l).lower() != "en"]
    langs = list(dict.fromkeys(langs))
    if not langs:
        return []
    pk = normalize_key(phrase)
    if not pk:
        return []
    canon = glossary if glossary is not None else builtin_glossary()
    candidates = [pk]
    if pk.endswith("s") and len(pk) > 3:
        candidates.insert(0, pk[:-1])
    entries: list[dict[str, list[str]]] = []
    for key in candidates:
        if key in canon:
            entries = [canon[key]]
            break
    if not entries:
        # Longer titles like "senior software developer" or "application
        # security engineer": use glossary phrases contained in the title
        # (longest match first, skip matches inside an already chosen phrase).
        hay = f" {pk} "
        matches = [k for k in canon if len(k) >= 4 and f" {k} " in hay]
        matches.sort(key=lambda k: (-len(k), k))
        picked: list[str] = []
        for k in matches:
            if any(f" {k} " in f" {p} " for p in picked):
                continue
            picked.append(k)
        entries = [canon[k] for k in picked[:2]]
    out: list[str] = []
    seen: set[str] = {pk}
    for entry in entries:
        per_lang: list[list[str]] = []
        for lang in langs:
            vals: list[str] = []
            vals.extend(entry.get("*", []))
            vals.extend(entry.get(lang, []))
            if max_per_language is not None and max_per_language > 0:
                vals = vals[:max_per_language]
            per_lang.append(vals)
        # interleave: [fi0, sv0, fi1, sv1, ...] so every language gets its
        # primary translation before secondary variants are added
        depth = max((len(v) for v in per_lang), default=0)
        for idx in range(depth):
            for vals in per_lang:
                if idx >= len(vals):
                    continue
                v = vals[idx]
                nk = normalize_key(v)
                if not nk or nk in seen:
                    continue
                if max_total and len(out) >= max_total:
                    return out
                seen.add(nk)
                out.append(v)
    return out


def load_translations_file(path: str) -> dict[str, dict[str, list[str]]]:
    """Load a user JSON mapping of extra search-term translations.

    Accepted shapes (values may be a string or a list of strings):
      {"registered nurse": {"fi": "sairaanhoitaja"}}
      {"fi": {"registered nurse": "sairaanhoitaja"}}
      {"registered nurse": "sairaanhoitaja"}     (flat -> every target language)
    """
    p = Path(path).expanduser()
    try:
        raw = p.read_text(encoding="utf-8")
    except OSError as exc:
        raise SystemExit(f"Could not read translations file {p}: {exc}")
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise SystemExit(f"Translations file {p} is not valid JSON: {exc}")
    if not isinstance(data, dict) or not data:
        raise SystemExit(f"Translations file {p} must contain a non-empty JSON object, "
                         "e.g. {\"registered nurse\": {\"fi\": \"sairaanhoitaja\"}}.")

    def _lang_like(k) -> bool:
        s = str(k).strip().lower()
        return s == "*" or s in _KNOWN_LANGUAGE_CODES

    outer_lang_like = all(_lang_like(k) for k in data)
    dict_keys = [k for k, v in data.items() if isinstance(v, dict)]
    scalar_keys = [k for k, v in data.items() if not isinstance(v, dict)]
    if dict_keys and scalar_keys and (outer_lang_like
                                      or any(_lang_like(k) for k in scalar_keys)):
        raise SystemExit(
            f"Translations file {p} mixes language-first and term-first shapes "
            f"(keys: {', '.join(map(str, data.keys()))}). Use ONE of: "
            "{\"term\": {\"fi\": \"...\"}}, {\"fi\": {\"term\": \"...\"}}, "
            "or {\"term\": \"...\"}.")
    inner_keys = [str(k2).strip().lower() for v in data.values() if isinstance(v, dict) for k2 in v]
    lang_first = bool(outer_lang_like and dict_keys and not scalar_keys
                      and inner_keys and not all(_lang_like(k) for k in inner_keys))
    terms: dict[str, dict] = {}
    if lang_first:
        for lang, mapping in data.items():
            if not isinstance(mapping, dict):
                raise SystemExit(f"Translations file {p}: entry for {lang!r} must be an object "
                                 "mapping terms to translations.")
            for phrase, value in mapping.items():
                if not str(phrase).strip():
                    continue
                terms.setdefault(str(phrase), {})[str(lang).strip().lower()] = value
    else:
        for phrase, langs in data.items():
            if not str(phrase).strip():
                continue
            if isinstance(langs, dict):
                bad = [k for k in langs if not _lang_like(k)]
                if bad:
                    raise SystemExit(
                        f"Translations file {p}: entry {phrase!r} has unrecognised language "
                        f"key(s) {', '.join(map(str, bad))}. Use codes like 'fi', 'de', 'fr' "
                        "or '*' - or put language codes on the outer level.")
                terms[str(phrase)] = {str(k).strip().lower(): v for k, v in langs.items()}
            else:
                terms[str(phrase)] = {"*": langs}
    canon = normalize_glossary(terms)
    if not canon:
        raise SystemExit(f"Translations file {p} contained no usable term translations.")
    return canon


def expand_search_terms(terms: list[str], target_languages, glossary=None,
                        max_extra: int = MAX_TRANSLATED_TERMS):
    """Original terms + glossary translations for the target languages.
    Returns (terms_to_query, {original_term: [added translations]})."""
    translated: dict[str, list[str]] = {}
    out = list(terms)
    if not target_languages:
        return out, translated
    seen = {normalize_key(t) for t in terms if normalize_key(t)}
    added_total = 0
    for term in terms:
        added: list[str] = []
        for tr in translations_for(term, target_languages, glossary):
            if added_total >= max_extra:
                break
            clean = _clean_term(tr)
            nk = normalize_key(clean)
            if not clean or not nk or nk in seen:
                continue
            seen.add(nk)
            out.append(clean)
            added.append(clean)
            added_total += 1
        if added:
            translated[term] = added
    return out, translated


def format_term_translations(translated_map: dict[str, list[str]]) -> str:
    return "; ".join(f"{k} -> {', '.join(v)}" for k, v in (translated_map or {}).items()
                     if v)


# --- Remote-eligible track -----------------------------------------------------

_REMOTE_NEGATED = re.compile(
    r"(?:\b(?:no|not|never|without|cannot|can't|can not|isn't|is not|aren't|are not|"
    r"doesn't|does not|don't|do not|unable to|non|kein[e]?|keine[mn]?|keinen|nicht|"
    r"pas de|sans|sin|ei|eikä|inte|ingen|geen|ikke)\b[^.,;:!?\n]{0,32}?"
    r"(?:remote\w*|home[\s-]?office|homeoffice|work(?:ing)?\s+from\s+home|wfh|"
    r"telecommut\w*|telework\w*|télétravail|teletrabaj\w*|trabajo\s+remoto|"
    r"et[äa]ty[öo]\w*|et[äa]n[äa]|distansarbete|distans|hjemmekontor\w*|hjemmefra|"
    r"fjernarbeid|thuiswerk\w*|op\s+afstand)\b"
    r"|\b(?:remote\w*|home[\s-]?office|homeoffice|work(?:ing)?\s+from\s+home|wfh|"
    r"telecommut\w*|telework\w*|télétravail|teletrabaj\w*|et[äa]ty[öo]\w*|et[äa]n[äa]|"
    r"distansarbete|hjemmekontor\w*|thuiswerk\w*)\b[^.,;:!?\n]{0,32}?"
    r"(?:not\s+(?:be\s+)?(?:possible|available|offered|an\s+option|eligible|allowed|permitted)|"
    r"is\s+not|isn't|are\s+not|aren't|nicht\s+(?:möglich|verfügbar|angeboten)|"
    r"pas\s+(?:possible|disponible)|no\s+(?:disponible|possibile)|niet\s+mogelijk|"
    r"inte\s+möjligt|ikke\s+(?:mulig|tilgjengelig)|ei\s+ole(?:\s+(?:mahdollista|tarjolla))?)\b"
    r"|\b(?:remote\w*|home[\s-]?office|homeoffice|work(?:ing)?\s+from\s+home|"
    r"et[äa]ty[öo]\w*)\b\s*[:=/\-]\s*(?:no|nein|non|ei|ei ole|nej|false|none|käytössä)\b)",
    re.I)

_REMOTE_FULL_RE = re.compile(
    r"\b(?:fully\s+remote|100\s*%\s*remote|completely\s+remote|fully\s+distributed|"
    r"remote[- ]first|work\s+from\s+anywhere|täysin\s+etätyö|täysin\s+etänä|"
    r"vollständig\s+remote|100\s*%\s*homeoffice|100\s*%\s*télétravail|télétravail\s+total)\b", re.I)
_REMOTE_HYBRID_RE = re.compile(
    r"\bhybrid\s+(?:work(?:ing)?|model|office|role|position|arrangement|setup|schedule|"
    r"mode|policy|job)\b"
    r"|\b(?:work(?:ing)?|role|position|job|model|mode|based)\s*[:\-]?\s*hybrid\b"
    r"|\b(?:remote|etätyö)\s*[/&+]\s*hybrid\b|\bhybrid\s*[/&+]\s*(?:remote|etätyö)\b"
    r"|\bremote\s+or\s+hybrid\b|\bhybrid\s+or\s+remote\b"
    r"|\bhybridi\w*\b|\bhybrides?\s+(?:arbeiten|modell|arbeitsmodell)\b"
    r"|\btélétravail\s+hybride\b|\bhybride\b", re.I)
_REMOTE_TITLE_RE = re.compile(
    r"\bremote\b|\bhome[\s-]?office\b|\bwork\s+from\s+home\b|\bwfh\b|"
    r"\btelecommut\w*|\bet[äa]ty[öo]\w*|\bet[äa]n[äa]\b|\btélétravail\b|"
    r"\bteletrabaj\w*|\bdistans\w*|\bhjemmekontor\w*|\bthuiswerk\w*|\bremoto\b", re.I)
_REMOTE_DESC_RE = re.compile(
    r"\b(?:fully\s+|100\s*%\s*|completely\s+|entirely\s+)?remote\s+"
    r"(?:work(?:ing)?|position|role|job(?:\s+opening)?|opportunity|arrangement|"
    r"employment|contract|team|first|friendly|eligible|possible|option|options)\b"
    r"|\bremote\s*[/&+]\s*hybrid\b|\bhybrid\s*[/&+]\s*remote\b"
    r"|\b(?:work(?:ing)?|operate|operating)\s+(?:fully\s+|100\s*%\s+)?(?:remotely|from\s+home|from\s+anywhere)\b"
    r"|\b(?:100\s*%\s*|fully\s+)remote\b|\bremote[- ]first\b|\bremote[- ]friendly\b"
    r"|\bwork\s+from\s+home\b|\bwfh\b|\bhome[\s-]?office\b|\bhomeoffice\b"
    r"|\btelecommut\w*|\btelework\w*"
    r"|\bt[ée]l[ée]travail\b|\bteletrabaj\w*|\btrabajo\s+remoto\b"
    r"|\blavoro\s+(?:da\s+)?remoto\b|\bda\s+remoto\b|\bteletrabalho\b|\btrabalho\s+remoto\b"
    r"|\bet[äa]ty[öo]\w*|\bet[äa]n[äa]\b|\bet[äa]ty[öo]skentely\w*"
    r"|\bdistansarbete\b|\bp[åa]\s+distans\b|\bhjemmekontor\w*|\bhjemmefra\b"
    r"|\bfjernarbeid\w*|\bthuiswerk\w*|\bop\s+afstand\b"
    r"|\bremote\s+m[öo]glich\b|\bhomeoffice\s+m[öo]glich\b"
    r"|\b(?:remote|home[\s-]?office|homeoffice|et[äa]ty[öo]\w*)\s*[:=]\s*"
    r"(?:yes|true|possible|available|allowed|ok|kyllä|ja)\b", re.I)


def detect_remote_track(title: str, desc: str, is_remote="") -> str:
    """Classify a posting as Remote, Hybrid or On-site (work mode).
    Negated phrases like 'no remote work' / 'etätyö ei ole mahdollista' are ignored."""
    title = title or ""
    desc = desc or ""
    title_clean = _REMOTE_NEGATED.sub(" ", title)
    desc_clean = _REMOTE_NEGATED.sub(" ", desc[:8000])
    is_rem = str(is_remote).strip().lower() in {"true", "1", "yes", "y", "remote"}
    hybrid = bool(_REMOTE_HYBRID_RE.search(title_clean) or _REMOTE_HYBRID_RE.search(desc_clean))
    full_remote = bool(_REMOTE_FULL_RE.search(title_clean) or _REMOTE_FULL_RE.search(desc_clean))
    if hybrid and not full_remote:
        return "Hybrid"
    if is_rem or _REMOTE_TITLE_RE.search(title_clean) or _REMOTE_DESC_RE.search(desc_clean):
        return "Remote"
    return "On-site"




# =============================================================================
# SOURCE 2: pluggable local job boards (HTML schema.org / public APIs)
# =============================================================================

_ROBOTS: dict[str, RobotFileParser] = {}


def allowed_by_robots(url: str) -> bool:
    p = urlparse(url)
    base = f"{p.scheme}://{p.netloc}"
    if base not in _ROBOTS:
        rp = RobotFileParser()
        try:
            r = SESSION.get(base + "/robots.txt", timeout=REQUEST_TIMEOUT)
            rp.parse(r.text.splitlines() if r.ok else [])
        except requests.RequestException:
            rp.parse([])
        _ROBOTS[base] = rp
    return _ROBOTS[base].can_fetch(USER_AGENT, url)


def polite_get(url: str) -> str | None:
    if not allowed_by_robots(url):
        log.warning("  robots.txt disallows %s - skipped", url)
        return None
    try:
        r = SESSION.get(url, timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
        time.sleep(LOCAL_DELAY_SECONDS + random.uniform(0, 1))
        return r.text
    except requests.RequestException as exc:
        log.warning("  fetch failed %s (%s)", url, exc)
        return None


def _get_json(url: str, params: dict | None = None):
    r = SESSION.get(url, params=params, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()
    return r.json()


def _walk_jsonld(node):
    if isinstance(node, list):
        for item in node:
            yield from _walk_jsonld(item)
    elif isinstance(node, dict):
        t = node.get("@type")
        types = t if isinstance(t, list) else [t]
        if "JobPosting" in types:
            yield node
        for v in node.values():
            if isinstance(v, (list, dict)):
                yield from _walk_jsonld(v)


def iter_jobpostings(soup):
    for tag in soup.find_all("script", type="application/ld+json"):
        raw = tag.string or tag.get_text()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        yield from _walk_jsonld(data)


COUNTRY_CODE_TO_NAME = {
    "CH": "Switzerland", "FI": "Finland", "SE": "Sweden", "NO": "Norway",
    "DK": "Denmark", "DE": "Germany", "AT": "Austria", "FR": "France",
    "GB": "United Kingdom", "UK": "United Kingdom", "IE": "Ireland",
    "NL": "Netherlands", "BE": "Belgium", "ES": "Spain", "PT": "Portugal",
    "IT": "Italy", "PL": "Poland", "CZ": "Czech Republic", "EE": "Estonia",
    "LV": "Latvia", "LT": "Lithuania", "GR": "Greece", "HU": "Hungary",
    "RO": "Romania", "SK": "Slovakia", "SI": "Slovenia", "HR": "Croatia",
    "LU": "Luxembourg", "MT": "Malta", "CY": "Cyprus", "IS": "Iceland",
    "RS": "Serbia", "UA": "Ukraine", "US": "United States",
}


def posting_to_record(p, url, source_name):
    org = p.get("hiringOrganization") or {}
    company = org.get("name", "") if isinstance(org, dict) else str(org)
    loc = p.get("jobLocation")
    if isinstance(loc, list):
        loc = loc[0] if loc else {}
    addr = loc.get("address", {}) if isinstance(loc, dict) else {}
    location = ""
    if isinstance(addr, dict):
        country = addr.get("addressCountry", "")
        if isinstance(country, dict):
            country = country.get("name", "")
        if isinstance(country, str):
            country = COUNTRY_CODE_TO_NAME.get(country.upper(), country)
        locality = text(addr.get("addressLocality")) or text(addr.get("addressRegion"))
        location = ", ".join(x for x in [locality, text(country)] if x)
    return make_record(
        source=source_name,
        title=text(p.get("title")),
        company=text(company),
        location=location,
        date_posted=text(p.get("datePosted"))[:10],
        job_url=url,
        is_remote="True" if text(p.get("jobLocationType")).upper() == "TELECOMMUTE" else "",
        description=html_to_text(text(p.get("description"))),
        search_term="",
        search_location=source_name,
    )


def city_matches(loc: LocationTarget, haystack: str) -> bool:
    """True if loc is a country target, or the city name (or a local alias)
    appears. With --within KM the commute ring around the city also matches
    (e.g. Espoo/Vantaa for Helsinki), unless the text names another country."""
    if loc.kind != "city" or not loc.city:
        return True
    hay = f" {normalize_key(haystack)} "
    names = [loc.city, *CITY_LOCAL_ALIASES.get(loc.city, [])]
    if any(f" {normalize_key(n)} " in hay for n in names if normalize_key(n)):
        return True
    if loc.within_km:
        if _mentions_other_country(loc, hay):
            return False
        return any(f" {n} " in hay for n in ring_place_names(loc))
    return False


def _parse_ddmmyyyy(raw: str) -> str:
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", raw or "")
    if not m:
        return ""
    try:
        return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))).date().isoformat()
    except ValueError:
        return ""


# --- Finland: Jobly (HTML listing cards; detail pages block bots, so listing data is used)

def connect_jobly(term: str, loc: LocationTarget, limit: int) -> list[dict]:
    name = "jobly"
    url = "https://www.jobly.fi/en/jobs?" + urlencode({"search": term})
    html = polite_get(url)
    if not html:
        return []
    soup = BeautifulSoup(html, "html.parser")
    out, seen = [], set()
    for art in soup.select("article.node-job"):
        a = art.select_one("h2.node__title a[href]") or art.select_one("a.recruiter-job-link[href]")
        if not a:
            continue
        href = urljoin(url, a["href"]).split("#")[0]
        if href in seen:
            continue
        # Use the visible anchor text: the title attribute is double-escaped HTML
        raw_title = html_unescape(a.get_text(" ", strip=True) or a.get("title") or "")
        title = re.sub(r"\s+", " ", raw_title).strip()
        org_el = art.select_one(".recruiter-company-profile-job-organization")
        company = org_el.get_text(" ", strip=True) if org_el else ""
        loc_el = art.select_one(".location")
        city = re.sub(r"\s+", " ", loc_el.get_text(" ", strip=True)).strip() if loc_el else ""
        date_el = art.select_one(".date")
        date_posted = _parse_ddmmyyyy(date_el.get_text(" ", strip=True) if date_el else "")
        if loc.kind == "city" and not city_matches(loc, city or art.get_text(" ", strip=True)):
            continue
        location = city if "finland" in city.lower() else (f"{city}, Finland" if city else "Finland")
        desc = (f"{title} at {company or 'a company'} in {location}. "
                "Listing imported from Jobly (jobly.fi); open the job URL for the full description.")
        out.append(make_record(
            source=name, title=title, company=company, location=location,
            date_posted=date_posted, job_url=href, description=desc,
            search_term=term, search_location=loc.display,
        ))
        seen.add(href)
        if len(out) >= limit:
            break
    return out


# --- Sweden: Arbetsformedlingen open search API (JobTech Dev)

_JOBTECH_MUNICIPALITIES: dict[str, str] | None = None
JOBTECH_SEARCH_URL = "https://jobsearch.api.jobtechdev.se/search"
JOBTECH_TAXONOMY_URL = "https://taxonomy.api.jobtechdev.se/v1/taxonomy/main/concepts"


def _jobtech_municipality_id(city: str) -> str | None:
    global _JOBTECH_MUNICIPALITIES
    if _JOBTECH_MUNICIPALITIES is None:
        cache: dict[str, str] = {}
        try:
            data = _get_json(JOBTECH_TAXONOMY_URL, {"type": "municipality", "limit": 400})
            for item in data if isinstance(data, list) else []:
                label = item.get("taxonomy/preferred-label") or ""
                ident = item.get("taxonomy/id") or ""
                if label and ident:
                    cache[normalize_key(label)] = ident
        except Exception as exc:  # noqa: BLE001
            log.warning("  JobTech taxonomy lookup failed: %s", exc)
        _JOBTECH_MUNICIPALITIES = cache
    for nm in [city, *CITY_LOCAL_ALIASES.get(city, [])]:
        k = normalize_key(nm)
        if k in _JOBTECH_MUNICIPALITIES:
            return _JOBTECH_MUNICIPALITIES[k]
    return None


def connect_jobtech(term: str, loc: LocationTarget, limit: int) -> list[dict]:
    name = "jobtech_se"
    params: dict[str, str | int] = {"q": term, "limit": min(max(int(limit), 1), 100)}
    municipality_id = None
    # The API only accepts ONE municipality, so a commute ring (--within) must
    # be filtered locally on workplace_address instead (city_matches is ring-aware).
    if loc.kind == "city" and loc.city and not loc.within_km:
        municipality_id = _jobtech_municipality_id(loc.city)
        if municipality_id:
            params["municipality"] = municipality_id
    data = _get_json(JOBTECH_SEARCH_URL, params)
    cutoff = datetime.now() - timedelta(hours=HOURS_OLD)
    out = []
    for h in data.get("hits") or []:
        addr = h.get("workplace_address") or {}
        if loc.kind == "city" and not municipality_id:
            addr_text = " ".join(str(addr.get(k) or "") for k in
                                 ("municipality", "region", "city", "country"))
            if not city_matches(loc, addr_text):
                continue
        pub = text(h.get("publication_date"))
        if pub:
            try:
                if datetime.strptime(pub[:10], "%Y-%m-%d") < cutoff:
                    continue
            except ValueError:
                pass
        desc_obj = h.get("description") or {}
        desc = text(desc_obj.get("text")) if isinstance(desc_obj, dict) else text(desc_obj)
        if isinstance(desc_obj, dict):
            req = desc_obj.get("requirements")
            if isinstance(req, dict) and req.get("text"):
                desc += "\n\nRequirements:\n" + text(req.get("text"))
        title = text(h.get("headline"))
        company = text((h.get("employer") or {}).get("name"))
        city = text(addr.get("municipality")) or text(addr.get("region"))
        country = COUNTRY_CODE_TO_NAME.get(text(addr.get("country_code")).upper(), "") or "Sweden"
        location = f"{city}, {country}" if city else country
        url = text(h.get("webpage_url")) or (
            f"https://arbetsformedlingen.se/platsbanken/annonser/{text(h.get('id'))}")
        out.append(make_record(
            source=name, title=title, company=company, location=location,
            date_posted=pub[:10], job_url=url, description=desc,
            search_term=term, search_location=loc.display,
        ))
        if len(out) >= limit:
            break
    return out


# --- Norway: NAV Arbeidsplassen (public search API)

def connect_nav(term: str, loc: LocationTarget, limit: int) -> list[dict]:
    name = "nav_no"
    size = min(100, max(int(limit), 20 if loc.kind == "city" else int(limit)))
    data = _get_json("https://arbeidsplassen.nav.no/stillinger/api/search",
                     {"q": term, "size": size})
    hits = ((data.get("hits") or {}).get("hits")) or []
    cutoff = datetime.now() - timedelta(hours=HOURS_OLD)
    out = []
    for hit in hits:
        src = hit.get("_source") or {}
        places = src.get("locationList") or []
        loc_text = " ; ".join(
            " ".join(str(x.get(k) or "") for k in ("city", "municipal", "county", "address", "country"))
            for x in places if isinstance(x, dict))
        if loc.kind == "city" and not city_matches(loc, loc_text):
            continue
        pub = text(src.get("published"))
        if pub:
            try:
                if datetime.strptime(pub[:10], "%Y-%m-%d") < cutoff:
                    continue
            except ValueError:
                pass
        title = text(src.get("title"))
        emp = src.get("employer") or {}
        company = text(emp.get("name")) or text(src.get("businessName"))
        city = ""
        if places and isinstance(places[0], dict):
            city = text(places[0].get("city")) or text(places[0].get("municipal"))
        location = f"{city.title()}, Norway" if city else "Norway"
        desc = text((src.get("generatedSearchMetadata") or {}).get("shortSummary"))
        tags = (src.get("properties") or {}).get("searchtagsai") or []
        if isinstance(tags, list) and tags:
            desc = (desc + "\nKeywords: " + ", ".join(str(t) for t in tags)).strip()
        uuid = text(src.get("uuid")) or text(hit.get("_id"))
        url = f"https://arbeidsplassen.nav.no/stillinger/stilling/{uuid}"
        out.append(make_record(
            source=name, title=title, company=company, location=location,
            date_posted=pub[:10], job_url=url, description=desc,
            search_term=term, search_location=loc.display,
        ))
        if len(out) >= limit:
            break
    return out


# --- Switzerland: jobs.ch (HTML listing + schema.org JobPosting detail pages)

def connect_jobsch(term: str, loc: LocationTarget, limit: int) -> list[dict]:
    name = "jobsch"
    url = "https://www.jobs.ch/en/vacancies/?" + urlencode({"term": term})
    html = polite_get(url)
    if not html:
        return []
    soup = BeautifulSoup(html, "html.parser")
    seen, candidates = set(), []
    for a in soup.select('a[href*="/en/vacancies/detail/"]'):
        href = urljoin(url, a["href"]).split("?")[0].split("#")[0]
        if href in seen:
            continue
        tokens = [t.strip() for t in a.get_text(" | ", strip=True).split("|") if t.strip()]
        list_loc, title = "", ""
        for i, tok in enumerate(tokens):
            if tok.lower() == "place of work":
                for prev in reversed(tokens[:i]):
                    if prev not in (":",):
                        title = prev
                        break
                for nxt in tokens[i + 1:i + 4]:
                    if nxt not in (":",) and ":" not in nxt:
                        list_loc = nxt
                        break
                break
        listing_text = " | ".join(tokens)
        if loc.kind == "city" and not city_matches(loc, list_loc or listing_text):
            continue
        seen.add(href)
        candidates.append({"href": href, "title": title, "list_loc": list_loc,
                           "listing_text": listing_text})
    out = []
    max_details = min(max(int(limit), 0), JOBSCH_MAX_DETAILS)
    for cand in candidates[:max_details]:
        rec = None
        page = polite_get(cand["href"])
        if page:
            s2 = BeautifulSoup(page, "html.parser")
            postings = list(iter_jobpostings(s2))
            if postings:
                rec = posting_to_record(postings[0], cand["href"], name)
        if rec is None:
            ltxt = cand["list_loc"] or loc.country_name
            location = ltxt if "switzerland" in ltxt.lower() else f"{ltxt}, Switzerland"
            rec = make_record(
                source=name, title=cand["title"], company="", location=location,
                date_posted="", job_url=cand["href"], description=cand["listing_text"],
                search_term=term, search_location=loc.display,
            )
        else:
            rec["search_term"] = term
            rec["search_location"] = loc.display
            if not rec["title"]:
                rec["title"] = cand["title"]
            if not rec["location"]:
                ltxt = cand["list_loc"] or loc.country_name
                rec["location"] = ltxt if "switzerland" in ltxt.lower() else f"{ltxt}, Switzerland"
            elif "switzerland" not in rec["location"].lower():
                rec["location"] = f"{rec['location']}, Switzerland"
        out.append(rec)
    return out


# --- Global: Wellfound (robots-allowed SEO role/location pages + schema.org details)

WELLFOUND_BASE_URL = "https://wellfound.com"
WELLFOUND_SOURCE = "wellfound"

# Role slugs verified on wellfound.com. A term is only mapped to a role page if
# its direct slug or an alias resolves to one of these; other terms use the
# location-wide page with a local title-token filter instead of probing 404s.
WELLFOUND_ROLE_SLUGS = frozenset({
    "software-engineer", "software-developer", "developer",
    "full-stack-engineer", "full-stack-developer",
    "frontend-engineer", "front-end-engineer", "backend-engineer",
    "mobile-engineer", "ios-engineer", "devops-engineer",
    "site-reliability-engineer", "security-engineer", "qa-engineer",
    "data-analyst", "data-scientist", "data-engineer",
    "machine-learning-engineer", "artificial-intelligence-engineer",
    "computer-vision", "product-manager", "product-owner", "product-designer",
    "product-marketing-manager", "technical-program-manager", "scrum-master",
    "solutions-engineer", "sales-engineer", "ui-ux-designer",
    "graphic-designer", "designer", "web-designer", "ux-researcher",
    "creative-director", "art-director", "marketing", "growth-marketer",
    "marketing-manager", "copywriter", "sales", "sales-manager",
    "account-manager", "business-development-manager", "finance",
    "financial-analyst", "finance-manager", "hr-manager", "recruiter",
    "people-operations", "office-manager", "admin", "executive-assistant",
    "operations-manager", "chief-of-staff", "business-intelligence",
    "blockchain", "hardware-engineer", "game-developer",
})

# Normalised term -> verified role slug (synonyms and common variants).
WELLFOUND_ROLE_ALIASES = {
    "programmer": "software-engineer", "coder": "software-engineer",
    "software development engineer": "software-engineer",
    "web developer": "software-developer", "web programmer": "software-developer",
    "fullstack engineer": "full-stack-engineer",
    "fullstack developer": "full-stack-engineer",
    "full stack web developer": "full-stack-developer",
    "frontend developer": "frontend-engineer",
    "front end engineer": "frontend-engineer",
    "front end developer": "frontend-engineer",
    "react developer": "frontend-engineer", "react engineer": "frontend-engineer",
    "backend developer": "backend-engineer",
    "back end engineer": "backend-engineer",
    "back end developer": "backend-engineer",
    "server engineer": "backend-engineer", "api engineer": "backend-engineer",
    "mobile developer": "mobile-engineer", "android developer": "mobile-engineer",
    "android engineer": "mobile-engineer", "ios developer": "ios-engineer",
    "ios engineer": "ios-engineer", "react native developer": "mobile-engineer",
    "devops": "devops-engineer", "dev ops": "devops-engineer",
    "devops developer": "devops-engineer", "sre": "site-reliability-engineer",
    "site reliability engineer": "site-reliability-engineer",
    "platform engineer": "devops-engineer",
    "infrastructure engineer": "devops-engineer",
    "cloud engineer": "devops-engineer",
    "cyber security engineer": "security-engineer",
    "cybersecurity engineer": "security-engineer",
    "application security engineer": "security-engineer",
    "information security engineer": "security-engineer",
    "security analyst": "security-engineer",
    "penetration tester": "security-engineer",
    "qa": "qa-engineer", "quality assurance": "qa-engineer",
    "quality assurance engineer": "qa-engineer",
    "test engineer": "qa-engineer", "software tester": "qa-engineer",
    "automation tester": "qa-engineer", "sdet": "qa-engineer",
    "bi analyst": "business-intelligence",
    "business intelligence analyst": "business-intelligence",
    "machine learning": "machine-learning-engineer",
    "ml engineer": "machine-learning-engineer", "mlops engineer": "machine-learning-engineer",
    "ai engineer": "artificial-intelligence-engineer",
    "ai developer": "artificial-intelligence-engineer",
    "artificial intelligence": "artificial-intelligence-engineer",
    "ai": "artificial-intelligence-engineer",
    "computer vision engineer": "computer-vision",
    "program manager": "technical-program-manager",
    "technical program manager": "technical-program-manager",
    "delivery manager": "technical-program-manager",
    "product owner": "product-owner", "scrum master": "scrum-master",
    "solution architect": "solutions-engineer",
    "solutions architect": "solutions-engineer",
    "software architect": "solutions-engineer",
    "pre sales engineer": "sales-engineer", "presales engineer": "sales-engineer",
    "ui designer": "ui-ux-designer", "ux designer": "ui-ux-designer",
    "ui ux designer": "ui-ux-designer", "user experience designer": "ui-ux-designer",
    "user interface designer": "ui-ux-designer",
    "user researcher": "ux-researcher", "ux research": "ux-researcher",
    "growth marketing": "growth-marketer",
    "growth marketing manager": "growth-marketer",
    "growth manager": "growth-marketer",
    "product marketing": "product-marketing-manager",
    "content writer": "copywriter", "content marketer": "copywriter",
    "content marketing": "copywriter", "copy writer": "copywriter",
    "marketer": "marketing", "marketing specialist": "marketing",
    "account executive": "sales", "sales development representative": "sales",
    "sales representative": "sales", "sdr": "sales",
    "business development representative": "sales",
    "business development": "business-development-manager",
    "partnerships manager": "business-development-manager",
    "accountant": "finance", "accounting": "finance",
    "financial controller": "finance-manager", "controller": "finance-manager",
    "human resources": "hr-manager", "human resources manager": "hr-manager",
    "hr": "hr-manager", "talent acquisition": "recruiter",
    "talent acquisition specialist": "recruiter", "recruiting": "recruiter",
    "people ops": "people-operations",
    "administrative assistant": "admin", "receptionist": "admin",
    "operations": "operations-manager",
    "embedded engineer": "hardware-engineer",
    "game programmer": "game-developer", "unity developer": "game-developer",
    "web3 developer": "blockchain", "web3": "blockchain",
    "blockchain developer": "blockchain",
}

_WELLFOUND_ROLE_MODIFIERS = {
    "senior", "junior", "lead", "staff", "principal", "mid", "entry",
    "intern", "internship", "graduate", "trainee", "remote", "hybrid",
    "full", "part", "time", "fulltime", "parttime",
}
_WELLFOUND_PLURAL_TOKENS = {
    "engineers": "engineer", "developers": "developer", "designers": "designer",
    "managers": "manager", "analysts": "analyst", "scientists": "scientist",
    "architects": "architect", "recruiters": "recruiter", "writers": "writer",
    "researchers": "researcher", "testers": "tester", "consultants": "consultant",
    "specialists": "specialist", "coordinators": "coordinator",
    "assistants": "assistant", "directors": "director", "owners": "owner",
    "masters": "master", "programmers": "programmer", "technicians": "technician",
    "administrators": "administrator", "marketers": "marketer",
}
_WELLFOUND_FALLBACK_STOPWORDS = {
    "and", "or", "the", "for", "with", "of", "in", "at", "to", "a", "an",
    "de", "la", "el", "y", "en", "et", "und", "och", "og", "ja",
}
_WELLFOUND_FALLBACK_GENERIC_TOKENS = {
    "senior", "junior", "lead", "staff", "principal", "mid", "entry", "intern",
    "internship", "graduate", "trainee", "remote", "hybrid", "full", "part",
    "time", "level", "manager", "specialist", "coordinator", "assistant",
    "consultant", "engineer", "developer", "designer", "analyst", "scientist",
    "director", "representative", "officer", "associate", "i", "ii", "iii", "iv",
}

_WELLFOUND_PAGE_CACHE: dict[str, dict | None] = {}
_WELLFOUND_DETAIL_CACHE: dict[str, dict | None] = {}
_WELLFOUND_FETCH_FAILURES = 0
_WELLFOUND_FETCH_FAILURE_LIMIT = 4
_WELLFOUND_DETAIL_FAILURE_STOP = 2


def clear_wellfound_cache() -> None:
    """Reset Wellfound page caches and the per-run error circuit breaker."""
    global _WELLFOUND_FETCH_FAILURES
    _WELLFOUND_PAGE_CACHE.clear()
    _WELLFOUND_DETAIL_CACHE.clear()
    _WELLFOUND_FETCH_FAILURES = 0


def _wellfound_role_variants(term: str) -> list[str]:
    norm = normalize_key(term)
    tokens = norm.split()
    out: list[str] = []

    def add(parts) -> None:
        cand = " ".join(parts).strip()
        if cand and cand not in out:
            out.append(cand)

    add(tokens)
    # Strip surrounding seniority/remote/work-time qualifiers, but keep the
    # "full stack" and "part time" phrases intact while stripping the latter.
    cleaned = [t for t in tokens if t not in {"remote", "hybrid"}]
    edge_mods = _WELLFOUND_ROLE_MODIFIERS - {"full", "part", "time"}
    time_phrases = {("full", "time"), ("part", "time")}
    while cleaned:
        if len(cleaned) >= 2 and (cleaned[0], cleaned[1]) in time_phrases:
            cleaned = cleaned[2:]
        elif len(cleaned) >= 2 and (cleaned[-2], cleaned[-1]) in time_phrases:
            cleaned = cleaned[:-2]
        elif cleaned[0] in edge_mods:
            cleaned = cleaned[1:]
        elif cleaned[-1] in edge_mods:
            cleaned = cleaned[:-1]
        else:
            break
    add(cleaned)
    for base in list(out):
        add(_WELLFOUND_PLURAL_TOKENS.get(t, t) for t in base.split())
    return out


def wellfound_role_for_term(term: str) -> str | None:
    for cand in _wellfound_role_variants(term):
        if cand in WELLFOUND_ROLE_ALIASES:
            return WELLFOUND_ROLE_ALIASES[cand]
        slug = cand.replace(" ", "-")
        if slug in WELLFOUND_ROLE_SLUGS:
            return slug
    return None


def wellfound_country_slug(loc: LocationTarget) -> str:
    if loc.country_key == "uk":
        return "united-kingdom"
    return normalize_key(loc.country_name).replace(" ", "-")


def wellfound_location_slug(loc: LocationTarget) -> str:
    if loc.kind == "city" and loc.city:
        return normalize_key(loc.city).replace(" ", "-")
    return wellfound_country_slug(loc)


def _wellfound_get_html(url: str) -> str | None:
    global _WELLFOUND_FETCH_FAILURES
    if _WELLFOUND_FETCH_FAILURES >= _WELLFOUND_FETCH_FAILURE_LIMIT:
        return None
    html = polite_get(url)
    if not html:
        _WELLFOUND_FETCH_FAILURES += 1
        return None
    _WELLFOUND_FETCH_FAILURES = 0
    return html


def _wellfound_as_bool(v) -> bool:
    if isinstance(v, bool):
        return v
    return str(v or "").strip().lower() in {"true", "1", "yes", "y"}


def _wellfound_text_list(v) -> list[str]:
    if isinstance(v, str):
        vals = [v]
    elif isinstance(v, (list, tuple, set)):
        vals = list(v)
    else:
        vals = []
    out = []
    for item in vals:
        if isinstance(item, dict):
            item = (item.get("name") or item.get("displayName")
                    or item.get("title") or "")
        s = re.sub(r"\s+", " ", text(item)).strip()
        if s and s not in out:
            out.append(s)
    return out


def _wellfound_timestamp(raw: dict) -> float:
    for key in ("liveStartAt", "liveStartDate", "publishedAt", "createdAt"):
        if key not in raw:
            continue
        v = raw.get(key)
        if isinstance(v, bool) or v is None:
            continue
        if isinstance(v, (int, float)):
            try:
                ts = float(v)
            except (OverflowError, ValueError):
                continue
            if not math.isfinite(ts) or ts <= 0:
                continue
            return ts / 1000.0 if ts > 1e11 else ts
        s = str(v).strip()
        if re.fullmatch(r"\d+(?:\.\d+)?", s):
            ts = float(s)
            if not math.isfinite(ts) or ts <= 0:
                continue
            return ts / 1000.0 if ts > 1e11 else ts
        try:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            ts = dt.timestamp()
        except (OverflowError, OSError, ValueError):
            continue
        if not math.isfinite(ts) or ts <= 0:
            continue
        return ts
    return 0.0


def _wellfound_date_from_ts(ts: float) -> str:
    if not ts or ts <= 0:
        return ""
    try:
        return datetime.fromtimestamp(ts, timezone.utc).date().isoformat()
    except (OverflowError, OSError, ValueError):
        return ""


def _wellfound_company_from_ref(v, cache: dict) -> str:
    if isinstance(v, dict):
        if "__ref" in v:
            target = cache.get(v.get("__ref"))
            if isinstance(target, dict):
                return text(target.get("name")) or text(target.get("title"))
            return ""
        return text(v.get("name")) or text(v.get("companyName")) or text(v.get("title"))
    return text(v)


def _wellfound_job_url(raw: dict, jid: str, slug: str) -> str:
    for key in ("jobUrl", "url"):
        val = text(raw.get(key))
        if val.startswith(("http://", "https://")):
            return val
    if slug:
        slug = slug.strip("/")
        tail = slug if slug.startswith(f"{jid}-") else f"{jid}-{slug}"
        return f"{WELLFOUND_BASE_URL}/jobs/{tail}"
    return f"{WELLFOUND_BASE_URL}/jobs/{jid}"


def _wellfound_company_name_from_links(links) -> str:
    """Company label from a card's /company/ anchors (text, h2, or logo alt)."""
    for a in links:
        h2 = a.find("h2")
        if h2:
            cand = re.sub(r"\s+", " ", h2.get_text(" ", strip=True)).strip()
            if cand:
                return cand
    for a in links:
        cand = re.sub(r"\s+", " ", a.get_text(" ", strip=True)).strip()
        if cand:
            return cand
    for a in links:
        for img in a.find_all("img", alt=True):
            alt = re.sub(r"\s+", " ", str(img.get("alt") or "")).strip()
            alt = re.sub(r"\s+company\s+logo$", "", alt, flags=re.I).strip()
            if alt:
                return alt
    return ""


def _wellfound_cards_by_job_id(soup) -> dict[str, dict]:
    """Title and company from the server-rendered listing cards.

    Wellfound groups several roles from one employer on role/location pages
    (all company links in that card share a single /company/ slug), while
    /jobs rows show only a company logo whose alt text ends in \"company logo\".
    """
    cards: dict[str, dict] = {}
    for a in soup.find_all("a", href=True):
        href = str(a.get("href") or "")
        if not re.match(r"^/jobs/\d+(?:-[^/?#]+)?(?:[?#].*)?$", href):
            continue
        jid = re.match(r"^/jobs/(\d+)", href).group(1)
        title = re.sub(r"\s+", " ", a.get_text(" ", strip=True)).strip()
        company = ""
        node = a.parent
        for _ in range(8):
            if node is None:
                break
            company_links = node.select('a[href^="/company/"]')
            if company_links:
                slugs = {str(x.get("href") or "").split("?")[0].rstrip("/")
                         for x in company_links}
                slugs.discard("")
                if len(slugs) == 1:
                    company = _wellfound_company_name_from_links(company_links)
                break
            node = node.parent
        entry = cards.setdefault(jid, {"company": "", "title": ""})
        if company and not entry["company"]:
            entry["company"] = company
        if title and len(title) <= 250 and not entry["title"]:
            entry["title"] = title
    return cards


def _parse_wellfound_page(html: str) -> dict | None:
    soup = BeautifulSoup(html, "html.parser")
    tag = soup.find("script", id="__NEXT_DATA__")
    if not tag:
        return None
    raw_json = tag.string or tag.get_text()
    if not raw_json:
        return None
    try:
        data = json.loads(raw_json)
    except (json.JSONDecodeError, TypeError):
        return None
    props = data.get("props") if isinstance(data, dict) else None
    pp = props.get("pageProps") if isinstance(props, dict) else None
    if not isinstance(pp, dict):
        return None
    apollo = pp.get("apolloState")
    cache = apollo.get("data") if isinstance(apollo, dict) else None
    if not isinstance(cache, dict):
        cache = {}
    cards = _wellfound_cards_by_job_id(soup)
    jobs: list[dict] = []
    seen_ids: set[str] = set()
    for key, val in cache.items():
        if not isinstance(key, str) or not isinstance(val, dict):
            continue
        if not (key.startswith("JobListingSearchResult:") or key.startswith("JobListing:")):
            continue
        jid = text(val.get("id"))
        title = re.sub(r"\s+", " ", text(val.get("title"))).strip()
        if not jid or not title or jid in seen_ids:
            continue
        slug = text(val.get("slug"))
        card = cards.get(jid, {})
        company = (_wellfound_company_from_ref(val.get("startup"), cache)
                   or _wellfound_company_from_ref(val.get("company"), cache)
                   or card.get("company", ""))
        ts = _wellfound_timestamp(val)
        jobs.append({
            "id": jid,
            "title": title,
            "company": company,
            "primary_role": text(val.get("primaryRoleTitle")),
            "locations": _wellfound_text_list(val.get("locationNames")
                                               or val.get("locations")),
            "accepted": _wellfound_text_list(val.get("acceptedRemoteLocationNames")),
            "remote": _wellfound_as_bool(val.get("remote")),
            "ts": ts,
            "date_posted": _wellfound_date_from_ts(ts),
            "url": _wellfound_job_url(val, jid, slug),
        })
        seen_ids.add(jid)
    return {
        "role": text(pp.get("role")).strip().lower(),
        "location": text(pp.get("location")).strip().lower(),
        "jobs": jobs,
    }


def _wellfound_listing_page(url: str) -> dict | None:
    if url in _WELLFOUND_PAGE_CACHE:
        return _WELLFOUND_PAGE_CACHE[url]
    html = _wellfound_get_html(url)
    page = _parse_wellfound_page(html) if html else None
    _WELLFOUND_PAGE_CACHE[url] = page
    return page


def _wellfound_detail_posting(url: str) -> dict | None:
    if url in _WELLFOUND_DETAIL_CACHE:
        return _WELLFOUND_DETAIL_CACHE[url]
    html = _wellfound_get_html(url)
    posting = None
    if html:
        soup = BeautifulSoup(html, "html.parser")
        for candidate in iter_jobpostings(soup):
            if isinstance(candidate, dict) and (text(candidate.get("title"))
                                                or text(candidate.get("description"))):
                posting = candidate
                break
    _WELLFOUND_DETAIL_CACHE[url] = posting
    return posting


_WELLFOUND_COUNTRY_CITY_TOKENS: dict[str, set[str]] = {}


def _wellfound_country_city_tokens(loc: LocationTarget) -> set[str]:
    info = LOCATION_CATALOGUE[loc.country_key]
    tokens = _WELLFOUND_COUNTRY_CITY_TOKENS.get(loc.country_key)
    if tokens is None:
        tokens = set()
        for city in info.get("cities", []):
            for nm in (city, *CITY_LOCAL_ALIASES.get(city, [])):
                nk = normalize_key(nm)
                if nk:
                    tokens.add(nk)
        _WELLFOUND_COUNTRY_CITY_TOKENS[loc.country_key] = tokens
    return tokens


def _wellfound_country_tokens(loc: LocationTarget) -> set[str]:
    info = LOCATION_CATALOGUE[loc.country_key]
    return {normalize_key(x) for x in
            [loc.country_key, info["name"], *info.get("aliases", [])] if normalize_key(x)}


def _wellfound_place_parts(name: str) -> set[str]:
    """Normalised whole text plus comma/slash-separated place components.

    Component matching keeps \"New York City\" from matching York in the UK.
    """
    raw = str(name or "")
    parts: set[str] = set()
    for piece in re.split(r"[,/|()]", raw):
        nk = normalize_key(piece)
        if nk:
            parts.add(nk)
    whole = normalize_key(raw)
    if whole:
        parts.add(whole)
    return parts


def _wellfound_mentions_country(loc: LocationTarget, name: str) -> bool:
    """True only when the text explicitly names the target country."""
    hay = f" {normalize_key(name)} "
    if not hay.strip():
        return False
    return any(f" {t} " in hay for t in _wellfound_country_tokens(loc))


def _wellfound_matches_country_name(loc: LocationTarget, name: str) -> bool:
    """True when the text names the target country or one of its cities."""
    if _wellfound_mentions_country(loc, name):
        return True
    # Wellfound often lists only a city without a country (e.g. ["Berlin"]).
    return bool(_wellfound_place_parts(name) & _wellfound_country_city_tokens(loc))


# Remote scopes that cover every supported target country (all are European).
_WELLFOUND_REMOTE_AREA_NAMES = {
    "worldwide", "anywhere", "global", "everywhere", "remote",
    "europe", "european union", "eu", "eea", "european economic area",
}


def _wellfound_remote_area_matches(name: str) -> bool:
    return normalize_key(name) in _WELLFOUND_REMOTE_AREA_NAMES


def _wellfound_name_matches_loc(loc: LocationTarget, name: str,
                                allow_country_for_city: bool = False) -> bool:
    if loc.kind == "city" and loc.city:
        if not normalize_key(name):
            return False
        parts = _wellfound_place_parts(name)
        direct = set(_norm_names(loc.city, *CITY_LOCAL_ALIASES.get(loc.city, [])))
        if parts & direct:
            return True
        ring = ring_place_names(loc)
        hay = f" {normalize_key(name)} "
        if ring and (parts & ring) and not _mentions_other_country(loc, hay):
            return True
        if allow_country_for_city:
            # For a city target, a remote scope of "Germany" covers Berlin,
            # but a scope of "Munich" does not.
            return _wellfound_mentions_country(loc, name)
        return False
    return _wellfound_matches_country_name(loc, name)


def _wellfound_job_matches_location(loc: LocationTarget, job: dict,
                                    page_scoped: bool) -> bool:
    accepted = job.get("accepted") or []
    locations = job.get("locations") or []
    if job.get("remote"):
        if accepted:
            # A remote posting restricted to other countries is not relevant
            # to this target, even if it appears on a location page.
            return any(_wellfound_name_matches_loc(loc, nm, allow_country_for_city=True)
                       or _wellfound_remote_area_matches(nm)
                       for nm in accepted)
        if page_scoped:
            return True
        return any(_wellfound_name_matches_loc(loc, nm) for nm in locations)
    if page_scoped:
        return True
    return any(_wellfound_name_matches_loc(loc, nm) for nm in locations)


def _wellfound_display_location(loc: LocationTarget, location_names,
                                accepted_names=(), page_scoped: bool = False) -> str:
    names = _wellfound_text_list(location_names)
    accepted = _wellfound_text_list(accepted_names)
    all_names = [*names, *accepted]
    chosen = ""
    direct = set(_norm_names(loc.city, *CITY_LOCAL_ALIASES.get(loc.city, []))) if loc.city else set()
    if loc.kind == "city" and loc.city:
        for nm in all_names:
            if _wellfound_place_parts(nm) & direct:
                chosen = nm
                break
        if not chosen:
            ring = ring_place_names(loc)
            for nm in all_names:
                hay = f" {normalize_key(nm)} "
                if (ring and (_wellfound_place_parts(nm) & ring)
                        and not _mentions_other_country(loc, hay)):
                    chosen = nm
                    break
    else:
        city_tokens = _wellfound_country_city_tokens(loc)
        for nm in names:
            if _wellfound_place_parts(nm) & city_tokens:
                chosen = nm
                break
        if not chosen:
            for nm in names:
                if _wellfound_matches_country_name(loc, nm):
                    chosen = nm
                    break
    if not chosen and not page_scoped:
        # A remote posting accepted at country level may be headquartered in a
        # foreign city; label it by the target country instead of the HQ city.
        for nm in accepted:
            if _wellfound_mentions_country(loc, nm):
                chosen = nm
                break
    if not chosen and not page_scoped and accepted:
        # Remote scope is a broader region (e.g. Europe/Worldwide) or no
        # location matched; do not label it with a foreign HQ city.
        return loc.country_name
    if not chosen and not page_scoped and names:
        chosen = names[0]
    country_tokens = _wellfound_country_tokens(loc)
    if chosen:
        chosen = chosen.split(",")[0].strip()
    if not chosen or normalize_key(chosen) in country_tokens:
        if page_scoped and loc.kind == "city" and loc.city:
            return loc.display
        return loc.country_name
    return f"{chosen}, {loc.country_name}"


def _wellfound_fallback_title_matches(term: str, job: dict) -> bool:
    tokens = [t for t in normalize_key(term).split()
              if len(t) >= 2 and t not in _WELLFOUND_FALLBACK_STOPWORDS]
    if not tokens:
        return False
    specific = [t for t in tokens if t not in _WELLFOUND_FALLBACK_GENERIC_TOKENS]
    use = specific or tokens
    hay = f" {normalize_key(job.get('title', ''))} {normalize_key(job.get('primary_role', ''))} "
    return any(f" {t} " in hay for t in use)


def _wellfound_listing_summary(title: str, company: str, location: str) -> str:
    return (f"{title} at {company or 'a company'} in {location or 'the target location'}. "
            "Listing imported from Wellfound (wellfound.com); open the job URL for the "
            "full description.")


def _wellfound_posting_places(posting: dict) -> list[dict]:
    raw = posting.get("jobLocation")
    if isinstance(raw, dict):
        raw = [raw]
    places: list[dict] = []
    for loc_obj in raw if isinstance(raw, list) else []:
        if not isinstance(loc_obj, dict):
            continue
        addr = loc_obj.get("address") if isinstance(loc_obj.get("address"), dict) else loc_obj
        city = text(addr.get("addressLocality"))
        region = text(addr.get("addressRegion"))
        country = addr.get("addressCountry")
        if isinstance(country, dict):
            country = text(country.get("name"))
        else:
            country = text(country)
        if country:
            country = COUNTRY_CODE_TO_NAME.get(country.upper(), country)
        parts = [x for x in (city, region, country) if x]
        if not parts:
            nm = text(loc_obj.get("name"))
            if nm:
                parts = [nm]
        if parts:
            places.append({"city": city, "region": region, "country": country,
                           "text": ", ".join(parts)})
    return places


def _wellfound_place_display(place: dict, loc: LocationTarget) -> str:
    city, region, country = place["city"], place["region"], place["country"]
    if city and country:
        return f"{city}, {country}"
    if city:
        return f"{city}, {loc.country_name}" if _wellfound_name_matches_loc(loc, city) else city
    if country:
        return country
    if region:
        return region
    return loc.display


def _wellfound_detail_location(loc: LocationTarget, posting: dict, job: dict,
                               fallback_location: str) -> str:
    places = _wellfound_posting_places(posting)
    allow_country = bool(job.get("remote") and job.get("accepted"))
    for place in places:
        if _wellfound_name_matches_loc(loc, place["text"],
                                       allow_country_for_city=allow_country):
            return _wellfound_place_display(place, loc)
    return fallback_location


def _wellfound_record_from_detail(posting: dict, cand: dict, loc: LocationTarget,
                                  term: str) -> dict:
    title = text(posting.get("title")) or cand.get("title", "")
    org = posting.get("hiringOrganization")
    if isinstance(org, dict):
        company = text(org.get("name")) or cand.get("company", "")
    else:
        company = text(org) or cand.get("company", "")
    desc = html_to_text(text(posting.get("description")))
    benefits_raw = posting.get("jobBenefits")
    if isinstance(benefits_raw, (list, tuple)):
        benefits = "; ".join(text(x) for x in benefits_raw if text(x))
    else:
        benefits = html_to_text(text(benefits_raw))
    if benefits and benefits.lower() not in desc.lower():
        desc = (desc + "\n\nBenefits: " + benefits).strip()
    if not desc:
        desc = cand.get("fallback_description", "")
    location = _wellfound_detail_location(loc, posting, cand, cand["display_location"])
    date_posted = text(posting.get("datePosted"))[:10] or cand.get("date_posted", "")
    remote = bool(cand.get("remote")) or text(posting.get("jobLocationType")).upper() == "TELECOMMUTE"
    return make_record(
        source=WELLFOUND_SOURCE, title=title, company=company, location=location,
        date_posted=date_posted, job_url=cand["url"],
        is_remote="True" if remote else "", description=desc,
        search_term=term, search_location=loc.display,
    )


def _wellfound_record_from_listing(cand: dict, loc: LocationTarget, term: str) -> dict:
    return make_record(
        source=WELLFOUND_SOURCE, title=cand.get("title", ""),
        company=cand.get("company", ""), location=cand["display_location"],
        date_posted=cand.get("date_posted", ""), job_url=cand["url"],
        is_remote="True" if cand.get("remote") else "",
        description=cand.get("fallback_description", ""),
        search_term=term, search_location=loc.display,
    )


def _wellfound_resolve_page(loc: LocationTarget, role_slug: str | None):
    """Return (page, page_scoped_to_location, used_role_page)."""
    loc_slug = wellfound_location_slug(loc)
    country_slug = wellfound_country_slug(loc)
    if role_slug:
        url = f"{WELLFOUND_BASE_URL}/role/l/{role_slug}/{loc_slug}"
        page = _wellfound_listing_page(url)
        if page is not None and page.get("location", "") == loc_slug:
            return page, True, True
    url = f"{WELLFOUND_BASE_URL}/location/{loc_slug}"
    page = _wellfound_listing_page(url)
    if page is not None and page.get("location", "") == loc_slug:
        return page, True, False
    if loc.kind == "city" and country_slug and country_slug != loc_slug:
        url = f"{WELLFOUND_BASE_URL}/location/{country_slug}"
        page = _wellfound_listing_page(url)
        if page is not None and page.get("location", "") == country_slug:
            # Country page needs local city/ring filtering for this city target.
            return page, False, False
    page = _wellfound_listing_page(f"{WELLFOUND_BASE_URL}/jobs")
    if page is not None and page.get("jobs"):
        return page, False, False
    return None, False, False


def connect_wellfound(term: str, loc: LocationTarget, limit: int) -> list[dict]:
    try:
        max_results = int(limit)
    except (TypeError, ValueError):
        max_results = 0
    if max_results <= 0:
        return []
    role_slug = wellfound_role_for_term(term)
    page, page_scoped, used_role_page = _wellfound_resolve_page(loc, role_slug)
    if page is None or not page.get("jobs"):
        return []
    try:
        cutoff_ts = time.time() - max(float(HOURS_OLD), 0.0) * 3600.0
    except (TypeError, ValueError):
        cutoff_ts = time.time() - 720 * 3600.0
    candidates: list[dict] = []
    seen_urls: set[str] = set()
    for raw_job in page["jobs"]:
        ts = raw_job.get("ts") or 0.0
        if ts and ts < cutoff_ts:
            continue
        if not _wellfound_job_matches_location(loc, raw_job, page_scoped):
            continue
        if not used_role_page and not _wellfound_fallback_title_matches(term, raw_job):
            continue
        url = raw_job["url"]
        if url in seen_urls:
            continue
        job = dict(raw_job)
        job["display_location"] = _wellfound_display_location(
            loc, job.get("locations") or [], job.get("accepted") or [], page_scoped)
        job["fallback_description"] = _wellfound_listing_summary(
            job.get("title", ""), job.get("company", ""), job["display_location"])
        candidates.append(job)
        seen_urls.add(url)
    if not candidates:
        return []
    candidates.sort(key=lambda j: (j.get("ts") or 0.0), reverse=True)
    chosen = candidates[:max_results]
    try:
        detail_cap = max(int(WELLFOUND_MAX_DETAILS), 0)
    except (TypeError, ValueError):
        detail_cap = 0
    detail_budget = min(len(chosen), detail_cap)
    out: list[dict] = []
    detail_failed_streak = 0
    for idx, cand in enumerate(chosen):
        rec = None
        if idx < detail_budget and detail_failed_streak < _WELLFOUND_DETAIL_FAILURE_STOP:
            posting = _wellfound_detail_posting(cand["url"])
            if posting:
                detail_failed_streak = 0
                rec = _wellfound_record_from_detail(posting, cand, loc, term)
            else:
                detail_failed_streak += 1
        if rec is None:
            rec = _wellfound_record_from_listing(cand, loc, term)
        out.append(rec)
    return out


def collect_wellfound(records, stats, terms, loc: LocationTarget, results_wanted: int):
    clear_wellfound_cache()
    for term in terms:
        log.info("[wellfound] %s", term)
        t0 = time.time()
        new, err = [], ""
        try:
            new = connect_wellfound(term, loc, results_wanted)
        except Exception as exc:  # noqa: BLE001 - one broken source must not stop the run
            err = f"{type(exc).__name__}: {exc}"
            log.warning("  failed: %s", err)
        secs = time.time() - t0
        if not err:
            records.extend(new)
            log.info("  -> %d jobs", len(new))
        stats.append({"phase": "wellfound", "source": WELLFOUND_SOURCE, "term": term,
                      "location": loc.display, "count": len(new),
                      "seconds": round(secs, 1), "error": err, "warnings": 0})


# Pluggable local source registry: add ("Display name", function) for a country.
# A connector has signature (term: str, loc: LocationTarget, limit: int) -> list[dict]
# and returns records created with make_record(...).
LOCAL_CONNECTORS = {
    "finland": [("Jobly", connect_jobly)],
    "sweden": [("JobTech (Arbetsformedlingen)", connect_jobtech)],
    "norway": [("NAV Arbeidsplassen", connect_nav)],
    "switzerland": [("jobs.ch", connect_jobsch)],
}


def collect_local(records, stats, terms, loc: LocationTarget, results_wanted: int,
                  connectors=None):
    if connectors is None:  # default: all local boards registered for this country
        connectors = LOCAL_CONNECTORS.get(loc.country_key, [])
    if not connectors:
        return
    for term in terms:
        for name, func in connectors:
            log.info("[local] %s | %s", name, term)
            t0 = time.time()
            new, err = [], ""
            try:
                new = func(term, loc, results_wanted)
            except Exception as exc:  # noqa: BLE001 - one broken source must not stop the run
                err = f"{type(exc).__name__}: {exc}"
                log.warning("  failed: %s", err)
            secs = time.time() - t0
            if not err:
                records.extend(new)
                log.info("  -> %d jobs", len(new))
            stats.append({"phase": "local", "source": name, "term": term,
                          "location": loc.display, "count": len(new),
                          "seconds": round(secs, 1), "error": err, "warnings": 0})
            time.sleep(LOCAL_DELAY_SECONDS + random.uniform(0, 1))


def summarize_stats(stats: list[dict]) -> dict[str, dict]:
    grouped: dict[str, dict] = {}
    for s in stats:
        g = grouped.setdefault(s["source"], {
            "attempts": 0, "jobs": 0, "failed": 0, "skipped": 0,
            "errors": [], "seconds": 0.0,
        })
        g["attempts"] += 1
        g["seconds"] += float(s.get("seconds") or 0)
        if s.get("skipped"):
            g["skipped"] += 1
        elif s.get("error"):
            g["failed"] += 1
            if s["error"] not in g["errors"]:
                g["errors"].append(s["error"])
        else:
            g["jobs"] += int(s.get("count") or 0)
    return grouped


def stats_detail_line(g: dict) -> str:
    succeeded = g["attempts"] - g["failed"] - g["skipped"]
    parts = [f"{g['jobs']} jobs from {succeeded} successful quer{'y' if succeeded == 1 else 'ies'}"]
    if g["failed"]:
        parts.append(f"{g['failed']} failed")
    if g["skipped"]:
        parts.append(f"{g['skipped']} skipped")
    line = ", ".join(parts)
    if g["errors"]:
        line += " - " + "; ".join(g["errors"][:2])
    return line


def log_collection_summary(stats: list[dict]) -> None:
    grouped = summarize_stats(stats)
    if not grouped:
        return
    log.info("Collection summary by source:")
    for source, g in grouped.items():
        log.info("  %-28s %s", source, stats_detail_line(g))

# =============================================================================
# CLEANING, LANGUAGE, RELEVANCE
# =============================================================================

def url_key(url: str) -> str:
    p = urlparse(url)
    q = dict(parse_qsl(p.query))
    if "jk" in q:  # Indeed job id lives in the query string
        return f"{p.netloc}{p.path}?jk={q['jk']}".lower()
    return f"{p.netloc}{p.path}".rstrip("/").lower()


def allowed_languages(profile: Profile, target_languages=None) -> set[str] | None:
    """Languages a posting may use. None means no language filter at all.

    With the default config (ALLOWED_LANGUAGES=None) the result is English +
    the resume language(s) + the local language(s) of the target country, so
    translated terms in `target_languages` (e.g. Finnish/Swedish for Finland)
    are not thrown away by the language filter. Explicit config/--english-only/
    --all-languages still win."""
    if ALLOWED_LANGUAGES is None:
        # Resume language(s) plus English - works for any profession/locale.
        langs = {"en"} | set(profile.languages)
        for l in target_languages or []:
            code = str(l or "").strip().lower()
            if code and code != "en":
                langs.add(code)
        return langs
    allowed = set(ALLOWED_LANGUAGES)
    return allowed or None


def build_relevance_patterns(profile: Profile, terms: list[str],
                             target_languages=None, glossary=None) -> list[re.Pattern]:
    """Patterns that decide whether a posting is related to the resume(s) at all.
    Built only from the user's resumes (roles, keywords, skill phrases) and the
    confirmed search terms - no hardcoded profession keywords.

    When target_languages is given (e.g. ['fi', 'sv'] for Finland), glossary
    translations of the search terms are added as inflection-tolerant patterns
    so a posting written in the local language is recognised as relevant."""
    pages: list[tuple[str, bool]] = []
    seen_exact: set[str] = set()
    seen_loose: set[str] = set()

    def add(phrase: str | None, loose: bool = False) -> None:
        p = re.sub(r"\s+", " ", str(phrase or "")).strip().lower().strip(".,;:()[]")
        if len(p) < 3 or len(p) > 60 or p in seen_exact or p in seen_loose:
            return
        if loose and len(p) >= 5:
            seen_loose.add(p)
            pages.append((p, True))
        else:
            seen_exact.add(p)
            pages.append((p, False))

    for t in terms:
        add(t)
        if target_languages:
            for tr in translations_for(t, target_languages, glossary):
                add(tr, loose=True)
    for r in profile.roles:
        add(r)
    for k in profile.keywords[:25]:
        add(k)
    for rp in profile.resumes.values():
        for ph in rp.skill_phrases:
            add(ph)
        for skill in rp.known_skills:
            for alias in SKILLS.get(skill, []):
                add(alias)
    return [loose_phrase_regex(p) if loose else phrase_regex(p) for p, loose in pages]


def relevance(title: str, desc: str, patterns: list[re.Pattern]) -> int:
    title = title or ""
    desc = (desc or "")[:6000]
    t_hits = sum(1 for rx in patterns if rx.search(title))
    d_hits = sum(1 for rx in patterns if rx.search(desc))
    return 4 * t_hits + min(d_hits, 8)


# =============================================================================
# POST-PROCESSING
# =============================================================================

def postprocess(records, profile: Profile, relevance_patterns: list[re.Pattern] | None = None,
                target_languages=None):
    df = pd.DataFrame(records, columns=ALL_COLUMNS)
    log.info("Collected %d raw postings", len(df))
    if df.empty:
        return df
    df = df[(df["title"] != "") & (df["job_url"] != "")].copy()
    if df.empty:
        return df

    # 1. de-duplicate (keep the copy with the longest description)
    df["_dlen"] = df["description"].str.len()
    df = df.sort_values("_dlen", ascending=False, kind="stable")
    df["_urlkey"] = df["job_url"].map(url_key)
    df = df.drop_duplicates("_urlkey").copy()
    # Same title/company/location across sources: only de-duplicate when the
    # company is known (otherwise different employers with a missing name and
    # the same title/location would collapse into one).
    has_company = df["company"].str.strip().ne("")
    df["_ckey"] = (df["title"].str.lower() + "|" + df["company"].str.lower()
                   + "|" + df["location"].str.lower())
    df = df[~has_company | ~df["_ckey"].duplicated()].copy()
    df = df.drop(columns=["_dlen", "_urlkey", "_ckey"], errors="ignore")
    log.info("After de-duplication: %d", len(df))

    # 2. language (resume language(s) + English by default, plus target-country
    #    languages when translated terms are in use)
    df["language"] = [detect_language(f"{t}. {d}") for t, d in zip(df["title"], df["description"])]
    allowed = allowed_languages(profile, target_languages=target_languages)
    if allowed is not None:
        keep = df["language"].isin(allowed).to_numpy(dtype=bool, copy=True)
        if KEEP_UNKNOWN_LANGUAGE:
            keep |= (df["language"] == "unknown").to_numpy(dtype=bool)
        log.info("Allowed languages: %s%s -> dropped %d postings",
                 ", ".join(sorted(allowed)),
                 " (+ unknown)" if KEEP_UNKNOWN_LANGUAGE else "",
                 int((~keep).sum()))
        df = df[keep].copy()
    if df.empty:
        return df

    # 3. relevance to the resume(s)
    if relevance_patterns:
        df["relevance"] = [relevance(t, d, relevance_patterns)
                          for t, d in zip(df["title"], df["description"])]
    else:
        df["relevance"] = 1
    if DROP_IRRELEVANT and relevance_patterns:
        before = len(df)
        df = df[df["relevance"] > 0].copy()
        log.info("Dropped %d irrelevant postings", before - len(df))
    if df.empty:
        return df

    # 4. scam flags, Finnish-language requirement, seniority level
    results = [assess_scam(r) for r in df.to_dict("records")]
    df["scam_score"] = [s for s, _ in results]
    df["scam_flags"] = ["; ".join(f) for _, f in results]
    df["scam_label"] = df["scam_score"].map(scam_label)
    df["quality_flags"] = ["; ".join(company_plausibility(r))
                           for r in df.to_dict("records")]
    df["finnish_requirement"] = df["description"].map(finnish_requirement)
    is_rem = df["is_remote"] if "is_remote" in df.columns else [""] * len(df)
    df["remote_track"] = [detect_remote_track(t, d, r)
                          for t, d, r in zip(df["title"], df["description"], is_rem)]

    seniority = [detect_seniority(t, d) for t, d in zip(df["title"], df["description"])]
    df["seniority"] = [s for s, _ in seniority]
    df["seniority_basis"] = [b for _, b in seniority]
    if TARGET_LEVELS:
        keep = df["seniority"].map(
            lambda lab: lab == "Not specified" or any(l in TARGET_LEVELS for l in lab.split("/")))
        log.info("Dropped %d postings outside target levels", int((~keep).sum()))
        df = df[keep.to_numpy(dtype=bool)].copy()

    return df.sort_values("relevance", ascending=False, kind="stable").copy()


# =============================================================================
# RESUME MATCHING
# =============================================================================

_TFIDF_STOP = sorted({
    s for s in (set(ENGLISH_STOP_WORDS) | set(_MULTILINGUAL_STOP))
    if re.fullmatch(r"[^\W\d_]+", s)   # single tokens only: keeps sklearn quiet
})


def _skill_items(rp: ResumeProfile) -> set[str]:
    """Canonical skills + skill phrases extracted from this resume."""
    items = set(rp.known_skills)
    seen = {s.lower() for s in items}
    for phrase in rp.skill_phrases:
        k = phrase.lower()
        if k and k not in seen:
            seen.add(k)
            items.add(phrase)
    return items


def _dedupe_ci(values) -> list[str]:
    """Drop spelling/case variants (e.g. 'Threat modeling' + 'threat modelling')."""
    out: list[str] = []
    seen: set[str] = set()
    for v in values:
        k = re.sub(r"[\s\-_]+", " ", v.lower()).strip()
        k = k.replace("modelling", "modeling").replace("modelled", "modeled")
        if k and k not in seen:
            seen.add(k)
            out.append(v)
    return out


def _resume_phrase_patterns(rp: ResumeProfile) -> list[tuple[str, re.Pattern]]:
    """Skill phrases that are not already represented by a canonical skill."""
    known = {s.lower() for s in rp.known_skills}
    return [(p, rx) for p, rx in rp.phrase_patterns if p.lower() not in known]


def add_resume_matching(df, profile: Profile):
    """Adds match_score, best_resume, matched/missing skills and per-resume scores.

    Score = wording similarity (TF-IDF cosine) + skill coverage. For any
    profession, skills are the phrases auto-extracted from the resume; for
    tech resumes the optional built-in lexicon adds extra skill coverage.
    """
    df = df.copy()
    labels = list(profile.resumes)
    df["match_score"] = np.nan
    df["best_resume"] = ""
    df["matched_skills"] = ""
    df["missing_skills"] = ""
    if not labels or df.empty:
        return df

    n = len(labels)
    job_texts = [(t + ". ") * 3 + d[:8000] for t, d in zip(df["title"], df["description"])]

    # Wording similarity (TF-IDF cosine). No English-only stop-word list so
    # resumes/jobs in other languages work too.
    try:
        vec = TfidfVectorizer(stop_words=_TFIDF_STOP, ngram_range=(1, 2), sublinear_tf=True,
                              token_pattern=r"(?u)\b\w[\w+#.-]+\b")
        matrix = vec.fit_transform([rp.text for rp in profile.resumes.values()] + job_texts)
        sims = cosine_similarity(matrix[n:], matrix[:n])      # shape: (jobs, resumes)
    except ValueError:  # empty vocabulary (e.g. extremely short texts)
        sims = np.zeros((len(job_texts), n))
    top = float(np.nanmax(sims)) if sims.size else 0.0
    sim_norm = (sims / top) if top > 0 else np.zeros_like(sims)

    # Skills the posting mentions: built-in lexicon (only for resumes that
    # actually use it) + that resume's own skill phrases.
    builtin_job = [extract_skills(jt) for jt in job_texts]
    resume_items: dict[str, set[str]] = {}
    resume_extra: dict[str, list[tuple[str, re.Pattern]]] = {}
    for label in labels:
        rp = profile.resumes[label]
        resume_items[label] = _skill_items(rp)
        resume_extra[label] = _resume_phrase_patterns(rp)

    scores = np.zeros_like(sims)
    job_skills_at: dict[tuple[int, int], set[str]] = {}
    is_builtin_resume = {label: len(profile.resumes[label].known_skills) >= 2 for label in labels}
    for j, label in enumerate(labels):
        rp = profile.resumes[label]
        items = resume_items[label]
        # Activate the optional built-in lexicon only for resumes that use at
        # least two of its skills; otherwise a single generic hit (e.g.
        # "compliance" on an accountant CV) would inject unrelated tech skills.
        use_builtin = is_builtin_resume[label]
        extra = resume_extra[label]
        for i, jt in enumerate(job_texts):
            js: set[str] = set(builtin_job[i]) if use_builtin else set()
            for phrase, rx in extra:
                if rx.search(jt):
                    js.add(phrase)
            job_skills_at[(i, j)] = js
            if js:
                coverage = len(js & items) / len(js)
                scores[i, j] = 100 * (0.55 * sim_norm[i, j] + 0.45 * coverage)
            else:  # no recognised skills in the posting: wording similarity only
                scores[i, j] = 100 * 0.85 * sim_norm[i, j]

    best = scores.argmax(axis=1)
    df["match_score"] = scores.max(axis=1).round(0)
    df["best_resume"] = [labels[k] for k in best]
    for j, label in enumerate(labels):
        df[slug_col(label)] = scores[:, j].round(0)

    matched_col: list[str] = []
    missing_col: list[str] = []
    for i, k in enumerate(best):
        label = labels[k]
        js = job_skills_at[(i, k)]
        items = resume_items[label]
        matched = _dedupe_ci(sorted(js & items, key=str.lower))
        missing = _dedupe_ci(sorted((js - items) if is_builtin_resume[label] else set(), key=str.lower))
        matched_col.append(", ".join(matched[:12]))
        missing_col.append(", ".join(missing[:6]))
    df["matched_skills"] = matched_col
    df["missing_skills"] = missing_col

    return df.sort_values(["match_score", "relevance"], ascending=False, kind="stable")


# =============================================================================
# PERSISTENT APPLICATION TRACKER + GHOST-JOB DETECTION + HTML DASHBOARD
# =============================================================================

TRACKER_STATUSES = ("Saved", "Applied", "Interview", "Rejected")
TRACKER_STATUS_ALIASES = {
    "saved": "Saved", "save": "Saved",
    "applied": "Applied", "apply": "Applied",
    "interview": "Interview", "interviewing": "Interview",
    "rejected": "Rejected", "reject": "Rejected",
}
_STATUS_PHRASE = {
    "Saved": "you saved it",
    "Applied": "you applied",
    "Interview": "you have an interview",
    "Rejected": "you were rejected",
}
_GENERIC_COMPANY_KEYS = {normalize_key(c) for c in GENERIC_COMPANIES if c}


def _company_key(company: str) -> str:
    k = normalize_key(company)
    return "" if not k or k in _GENERIC_COMPANY_KEYS else k


def _normalize_existing_status(raw: str) -> str:
    s = text(raw)
    if not s:
        return ""
    return TRACKER_STATUS_ALIASES.get(s.lower(), s)


def tracker_path_for(output_dir: Path, override: str | None = None) -> Path:
    if override:
        return Path(override).expanduser().resolve()
    return Path(output_dir) / TRACKER_FILENAME


def _new_tracker() -> dict:
    return {"version": 1, "created_at": "", "updated_at": "", "entries": {}, "runs": []}


def load_tracker(path: Path) -> dict:
    """Load the persistent tracker JSON. Missing/corrupt files start a fresh tracker."""
    tracker = _new_tracker()
    try:
        raw = Path(path).read_text(encoding="utf-8")
    except FileNotFoundError:
        return tracker
    except OSError as exc:
        log.warning("Could not read tracker %s (%s) - starting fresh", path, exc)
        return tracker
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        log.warning("Tracker %s is not valid JSON (%s) - starting fresh", path, exc)
        return tracker
    if not isinstance(data, dict) or not isinstance(data.get("entries"), dict):
        log.warning("Tracker %s has an unexpected format - starting fresh", path)
        return tracker
    tracker.update(data)
    tracker.setdefault("runs", [])
    if not isinstance(tracker["runs"], list):
        tracker["runs"] = []
    for key, entry in list(tracker["entries"].items()):
        if not isinstance(entry, dict):
            tracker["entries"].pop(key, None)
            continue
        entry.setdefault("status", "")
        entry.setdefault("status_updated", "")
        entry.setdefault("status_history", [])
        entry.setdefault("seen_dates", [])
        entry.setdefault("url_keys", [entry["url_key"]] if entry.get("url_key") else [])
        entry.setdefault("urls", [entry["url"]] if entry.get("url") else [])
        entry.setdefault("times_seen", len(entry["seen_dates"]) or 1)
        entry.setdefault("first_seen", "")
        entry.setdefault("last_seen", "")
    return tracker


def save_tracker(path: Path, tracker: dict) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(tracker, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def _iso_now(now: datetime) -> str:
    return now.strftime("%Y-%m-%dT%H:%M:%S")


def _days_between(earlier_iso: str, now: datetime) -> int | None:
    raw = str(earlier_iso or "").strip()
    if not raw:
        return None
    try:
        return (now.date() - datetime.fromisoformat(raw[:19]).date()).days
    except ValueError:
        return None


def format_tracker_note(prev_last_seen: str, status: str, now: datetime) -> str:
    """'seen 6 days ago — you applied' style note for a previously seen job."""
    days = _days_between(prev_last_seen, now)
    if days is None:
        return ""
    if days <= 0:
        phrase = "seen earlier today"
    elif days == 1:
        phrase = "seen 1 day ago"
    else:
        phrase = f"seen {days} days ago"
    status = _normalize_existing_status(status)
    if status in _STATUS_PHRASE:
        phrase += f" — {_STATUS_PHRASE[status]}"
    return phrase


def tracker_url_key(rec) -> str:
    return url_key(text(rec.get("job_url")))


def tracker_content_key(rec) -> str:
    """Company + normalised title + city: stable across URLs and sources when known."""
    company = _company_key(text(rec.get("company")))
    if not company:
        return ""
    title = normalize_key(text(rec.get("title")))
    if not title:
        return ""
    location = text(rec.get("location"))
    city = normalize_key(location.split(",")[0]) if location else ""
    return f"{company}|{title}|{city}"


def _find_tracker_entry(tracker: dict, urlkey: str, content_key: str) -> str | None:
    entries = tracker.get("entries", {})
    if urlkey and urlkey in entries:
        return urlkey
    if content_key:
        for key, entry in entries.items():
            if isinstance(entry, dict) and entry.get("content_key") == content_key:
                return key
    return None


# --- Cloned-ad detection (MinHash + locality-sensitive banding) ---------------

_CLONE_PERM: tuple[np.ndarray, np.ndarray] | None = None


def _clone_permutations():
    global _CLONE_PERM
    if _CLONE_PERM is None:
        rng = np.random.default_rng(20240601)
        a = rng.integers(1, 2**30, size=CLONE_NUM_PERM, dtype=np.uint64)
        b = rng.integers(0, 2**30, size=CLONE_NUM_PERM, dtype=np.uint64)
        _CLONE_PERM = (a, b)
    return _CLONE_PERM


def _clone_text(desc: str) -> str:
    s = (desc or "").lower()
    s = re.sub(r"https?://\S+|www\.\S+|\S+@\S+", " ", s)
    return re.sub(r"\s+", " ", re.sub(r"[^\w]+", " ", s)).strip()


def _minhash_signature(words_text: str, shingle_k: int = 4) -> np.ndarray | None:
    words = words_text.split()
    if len(words) < max(15, shingle_k + 1):
        return None
    shingles = {" ".join(words[i:i + shingle_k]) for i in range(len(words) - shingle_k + 1)}
    if len(shingles) < 10:
        return None
    hashes = np.fromiter((zlib.crc32(sh.encode("utf-8")) for sh in shingles),
                         dtype=np.uint64, count=len(shingles))
    a, b = _clone_permutations()
    vals = (a[:, None] * hashes[None, :] + b[:, None]) % np.uint64(4294967311)
    return vals.min(axis=1)


def detect_cloned_ads(df) -> list[list[str]]:
    """Batch clone detection over descriptions (MinHash + banding).
    Flags descriptions that are (near-)identical across several employers."""
    n = len(df)
    flags: list[list[str]] = [[] for _ in range(n)]
    if n < CLONE_MIN_COMPANIES:
        return flags
    descs = df["description"].fillna("").astype(str).tolist()
    sigs: dict[int, np.ndarray] = {}
    for i, d in enumerate(descs):
        if len(d.strip()) < CLONE_MIN_DESC_CHARS:
            continue
        sig = _minhash_signature(_clone_text(d))
        if sig is not None:
            sigs[i] = sig
    if len(sigs) < CLONE_MIN_COMPANIES:
        return flags
    idxs = list(sigs)
    sig_mat = np.stack([sigs[i] for i in idxs])
    parent = {i: i for i in idxs}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(x, y):
        rx, ry = find(x), find(y)
        if rx != ry:
            parent[ry] = rx

    rows_per_band = max(1, CLONE_NUM_PERM // CLONE_BANDS)
    for band in range(CLONE_BANDS):
        chunk = sig_mat[:, band * rows_per_band:(band + 1) * rows_per_band]
        buckets: dict[bytes, list[int]] = defaultdict(list)
        for pos, row in enumerate(chunk):
            buckets[row.tobytes()].append(pos)
        for members in buckets.values():
            if len(members) < 2:
                continue
            for x in range(len(members)):
                for y in range(x + 1, len(members)):
                    a, b = members[x], members[y]
                    if float((sig_mat[a] == sig_mat[b]).mean()) >= CLONE_SIMILARITY:
                        union(idxs[a], idxs[b])
    clusters: dict[int, list[int]] = defaultdict(list)
    for i in idxs:
        clusters[find(i)].append(i)
    companies = [_company_key(c) for c in df["company"].fillna("").astype(str).tolist()]
    for members in clusters.values():
        if len(members) < 2:
            continue
        distinct = {companies[i] for i in members if companies[i]}
        if len(distinct) >= CLONE_MIN_COMPANIES:
            msg = f"job farm: same ad posted under {len(distinct)} different company names"
            for i in members:
                flags[i].append(msg)
        elif len(members) >= 4 and len(distinct) >= 2:
            msg = (f"cloned ad: same description posted {len(members)} times "
                   f"across {len(distinct)} companies")
            for i in members:
                flags[i].append(msg)
    return flags


def add_tracker_and_ghost_signals(df, tracker: dict, now: datetime, track: bool = True):
    """Ghost-job signals (cloned ads, repeat reposts) + persistent tracker state.

    Always adds `ghost_flags`. With track=True also adds `is_new`,
    `tracker_status`, `tracker_note`, `tracker_key`, `first_seen` and updates
    tracker entries/runs in place. Returns (df, summary)."""
    df = df.copy()
    n = len(df)
    clone_flags = detect_cloned_ads(df) if n else []
    repost_flags: list[list[str]] = [[] for _ in range(n)]
    summary = {
        "enabled": bool(track), "had_prior": False, "new": 0, "returning": 0,
        "entries": len(tracker.get("entries", {})),
        "repost_flagged": 0, "cloned_flagged": sum(1 for f in clone_flags if f), "total": n,
    }
    if track:
        now_iso = _iso_now(now)
        today = now.date().isoformat()
        entries = tracker.setdefault("entries", {})
        had_prior = bool(tracker.get("runs")) or bool(entries)
        summary["had_prior"] = had_prior
        created_this_run: set[str] = set()
        url_col, new_col, first_col, key_col = [], [], [], []
        status_col: list[str] = []
        note_col: list[str] = []
        n_new = n_returning = 0
        for i, rec in enumerate(df.to_dict("records")):
            uk, ck = tracker_url_key(rec), tracker_content_key(rec)
            url = text(rec.get("job_url"))
            ekey = _find_tracker_entry(tracker, uk, ck)
            if ekey is None:
                base = uk or ck or f"{normalize_key(rec.get('title'))}|{normalize_key(rec.get('company'))}"
                ekey = base or f"job-{i + 1}"
                suffix = 2
                while ekey in entries:
                    ekey = f"{base}#{suffix}"
                    suffix += 1
                entries[ekey] = {
                    "key": ekey, "url_key": uk, "url_keys": [uk] if uk else [],
                    "content_key": ck, "url": url, "urls": [url] if url else [],
                    "title": text(rec.get("title")), "company": text(rec.get("company")),
                    "location": text(rec.get("location")), "source": text(rec.get("source")),
                    "first_seen": now_iso, "last_seen": now_iso, "last_seen_before": "",
                    "seen_dates": [today], "times_seen": 1, "runs_seen": 1,
                    "status": "", "status_updated": "", "status_history": [],
                    "url_changes": 0,
                }
                created_this_run.add(ekey)
                n_new += 1
            elif ekey in created_this_run:
                # Another posting of a role first recorded earlier in this same run.
                entry = entries[ekey]
                if uk and uk not in entry["url_keys"]:
                    entry["url_keys"].append(uk)
                if url and url not in entry["urls"]:
                    entry["urls"].append(url)
                n_new += 1
            else:
                entry = entries[ekey]
                entry.setdefault("url_keys", [])
                entry.setdefault("urls", [])
                entry.setdefault("seen_dates", [])
                prev_last = entry.get("last_seen", "")
                if uk and uk not in entry["url_keys"]:
                    entry["url_keys"].append(uk)
                if url and url not in entry["urls"]:
                    entry["urls"].append(url)
                entry["urls"] = entry["urls"][:20]
                if today not in entry["seen_dates"]:
                    entry["seen_dates"].append(today)
                entry["times_seen"] = len(entry["seen_dates"]) or int(entry.get("times_seen") or 1)
                entry["runs_seen"] = int(entry.get("runs_seen") or 0) + 1
                entry["last_seen_before"] = prev_last
                entry["last_seen"] = now_iso
                entry["url_changes"] = max(0, len(entry["url_keys"]) - 1)
                entry["content_key"] = entry.get("content_key") or ck
                if not entry.get("first_seen"):
                    entry["first_seen"] = now_iso
                entry["title"] = entry.get("title") or text(rec.get("title"))
                entry["company"] = entry.get("company") or text(rec.get("company"))
                entry["location"] = entry.get("location") or text(rec.get("location"))
                entry["url"] = entry.get("url") or url
                entry["source"] = text(rec.get("source")) or entry.get("source", "")
                n_returning += 1
                # -- repost signal: same role/company/city resurfacing over time
                age_days = max(0, _days_between(entry.get("first_seen", ""), now) or 0)
                n_urls = len(entry.get("url_keys", []))
                if n_urls >= 2 and age_days >= GHOST_REPOST_MIN_AGE_DAYS:
                    repost_flags[i].append(
                        f"likely repost: same role/company/city with {n_urls} different URLs "
                        f"over {age_days} days")
                elif (int(entry.get("times_seen") or 1) >= GHOST_REPOST_MIN_SEEN_DAYS
                      and age_days >= GHOST_STANDING_MIN_AGE_DAYS):
                    repost_flags[i].append(
                        f"likely repost: standing ad seen on {entry['times_seen']} days "
                        f"over {age_days} days")
            entry = entries[ekey]
            is_fresh = ekey in created_this_run
            status = _normalize_existing_status(entry.get("status"))
            entry["status"] = status
            status_col.append(status)
            note_col.append("" if is_fresh else format_tracker_note(
                entry.get("last_seen_before", ""), status, now))
            new_col.append("NEW" if (had_prior and is_fresh) else "")
            first_col.append(str(entry.get("first_seen", ""))[:10])
            key_col.append(ekey)
        df["tracker_key"] = key_col
        df["tracker_status"] = status_col
        df["tracker_note"] = note_col
        df["is_new"] = new_col
        df["first_seen"] = first_col
        runs = tracker.setdefault("runs", [])
        runs.append({"at": now_iso, "jobs": n, "new": n_new, "keys": key_col})
        tracker["runs"] = runs[-100:]
        tracker["version"] = 1
        tracker["updated_at"] = now_iso
        if not tracker.get("created_at"):
            tracker["created_at"] = now_iso
        summary.update({"new": n_new, "returning": n_returning, "entries": len(entries)})
    else:
        # Neutral identity for the dashboard when the tracker is off (no file writes).
        df["tracker_key"] = [tracker_url_key(r) or tracker_content_key(r)
                             for r in df.to_dict("records")]
    df["ghost_flags"] = [
        "; ".join(dict.fromkeys(f for f in [*clone_flags[i], *repost_flags[i]] if f))
        for i in range(n)
    ]
    summary["repost_flagged"] = sum(1 for f in repost_flags if f)
    return df, summary


def parse_mark_spec(spec: str) -> tuple[str, str]:
    raw = (spec or "").strip()
    m = re.match(r"^([A-Za-z]+)\s*[:=]\s*(.+)$", raw)
    if not m:
        raise SystemExit(f"--mark expects STATUS:MATCH (e.g. applied:Acme), got {spec!r}. "
                         "Statuses: saved, applied, interview, rejected, clear.")
    word, needle = m.group(1).strip().lower(), m.group(2).strip()
    if word in {"clear", "none", "reset", "untracked"}:
        status = ""
    elif word in TRACKER_STATUS_ALIASES:
        status = TRACKER_STATUS_ALIASES[word]
    else:
        raise SystemExit(f"Unknown tracker status {m.group(1)!r}. "
                         "Choose from: saved, applied, interview, rejected, clear.")
    if not needle:
        raise SystemExit(f"--mark needs something to match after the status: {spec!r}")
    return status, needle


def mark_tracker(tracker: dict, spec: str, now: datetime | None = None):
    """Update status on tracker entries matching STATUS:MATCH (substring of
    URL/title/company/location/key). Returns [(entry_key, old, new, label)]."""
    status, needle = parse_mark_spec(spec)
    now_iso = _iso_now(now or datetime.now())
    needle_l = needle.lower()
    changed = []
    for key, entry in tracker.get("entries", {}).items():
        if not isinstance(entry, dict):
            continue
        hay = " ".join(str(x or "") for x in [
            key, entry.get("url", ""), *entry.get("urls", []), entry.get("title", ""),
            entry.get("company", ""), entry.get("location", ""),
        ]).lower()
        if needle_l not in hay:
            continue
        old = _normalize_existing_status(entry.get("status"))
        entry["status"] = status
        entry["status_updated"] = now_iso
        history = entry.setdefault("status_history", [])
        history.append({"status": status or "cleared", "at": now_iso})
        entry["status_history"] = history[-50:]
        changed.append((key, old, status, f"{entry.get('title', '')} @ {entry.get('company', '')}".strip()))
    if changed:
        tracker["updated_at"] = now_iso
    return changed


# --- HTML dashboard ----------------------------------------------------------

def _dash_num(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return round(f, 1) if np.isfinite(f) else None


def _json_for_script(obj) -> str:
    return (json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
            .replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026"))


def build_dashboard_payload(df, labels, meta_lines=None):
    jobs = []
    for i, r in enumerate(df.to_dict("records"), 1):
        scores = {label: _dash_num(r.get(slug_col(label))) for label in labels}
        jobs.append({
            "rank": i,
            "key": text(r.get("tracker_key")),
            "title": text(r.get("title")), "company": text(r.get("company")),
            "location": text(r.get("location")), "source": text(r.get("source")),
            "url": text(r.get("job_url")), "date_posted": text(r.get("date_posted")),
            "first_seen": text(r.get("first_seen")), "salary": text(r.get("salary")),
            "seniority": text(r.get("seniority")), "seniority_basis": text(r.get("seniority_basis")),
            "match": _dash_num(r.get("match_score")), "apply": _dash_num(r.get("apply_score")),
            "scores": scores, "best": text(r.get("best_resume")),
            "matched": text(r.get("matched_skills")), "missing": text(r.get("missing_skills")),
            "scam_label": text(r.get("scam_label")), "scam_flags": text(r.get("scam_flags")),
            "ghost_flags": text(r.get("ghost_flags")), "quality_flags": text(r.get("quality_flags")),
            "is_new": text(r.get("is_new")) == "NEW", "status": text(r.get("tracker_status")),
            "note": text(r.get("tracker_note")), "finnish": text(r.get("finnish_requirement")),
            "remote": text(r.get("remote_track")), "distance_km": _dash_num(r.get("distance_km")),
            "description": text(r.get("description"))[:5000],
        })
    meta = {"generated": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "labels": list(labels), "lines": list(meta_lines or [])}
    return jobs, meta


def write_dashboard(df, labels, stamp, output_dir, tracker, tracker_path,
                    meta_lines=None, tracker_enabled=True):
    """Write a single self-contained, offline HTML dashboard (no server, no CDN)."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    jobs, meta = build_dashboard_payload(df, labels, meta_lines)
    meta.update({"stamp": stamp, "tracker_path": str(tracker_path) if tracker_path else "",
                 "tracked": bool(tracker_enabled)})
    snapshot = tracker if isinstance(tracker, dict) and tracker.get("entries") is not None else {}
    html = (_DASHBOARD_TEMPLATE
            .replace("/*__JOBS__*/[]", _json_for_script(jobs))
            .replace("/*__TRACKER__*/{}", _json_for_script(snapshot))
            .replace("/*__META__*/{}", _json_for_script(meta))
            .replace("/*__LABELS__*/[]", _json_for_script(list(labels))))
    path = out_dir / f"jobs_dashboard_{stamp}.html"
    path.write_text(html, encoding="utf-8")
    return path


_DASHBOARD_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Job Hunt Dashboard</title>
<style>
:root {
  color-scheme: light;
  --bg:#f2f4f8; --bg-grad:radial-gradient(1100px 480px at 12% -8%, rgba(99,102,241,.13), transparent 60%), radial-gradient(900px 420px at 100% 0%, rgba(13,148,136,.10), transparent 55%);
  --panel:#ffffff; --panel-2:#f8fafc; --panel-3:#eef2f7;
  --text:#0f172a; --text-2:#334155; --muted:#64748b; --faint:#94a3b8;
  --border:#e2e8f0; --border-strong:#cbd5e1;
  --accent:#4f46e5; --accent-2:#4338ca; --accent-soft:#eef2ff; --accent-border:#c7d2fe; --on-accent:#ffffff;
  --good:#047857; --good-soft:#ecfdf5; --good-border:#a7f3d0;
  --warn:#b45309; --warn-soft:#fffbeb; --warn-border:#fde68a;
  --bad:#be123c; --bad-soft:#fff1f2; --bad-border:#fecdd3;
  --purple:#6d28d9; --purple-soft:#f5f3ff; --purple-border:#ddd6fe;
  --teal:#0f766e; --teal-soft:#f0fdfa; --teal-border:#99f6e4;
  --ring-track:#e2e8f0;
  --shadow-sm:0 1px 2px rgba(15,23,42,.05);
  --shadow:0 1px 2px rgba(15,23,42,.04), 0 12px 32px -20px rgba(15,23,42,.28);
  --radius:16px; --radius-sm:10px;
}
:root[data-theme="dark"] {
  color-scheme: dark;
  --bg:#0a0f1c; --bg-grad:radial-gradient(1100px 480px at 12% -8%, rgba(99,102,241,.22), transparent 60%), radial-gradient(900px 420px at 100% 0%, rgba(20,184,166,.14), transparent 55%);
  --panel:#101a2c; --panel-2:#0c1525; --panel-3:#18233a;
  --text:#e6ecf5; --text-2:#cbd5e1; --muted:#94a3b8; --faint:#64748b;
  --border:#1f2c44; --border-strong:#33456b;
  --accent:#818cf8; --accent-2:#6366f1; --accent-soft:rgba(99,102,241,.16); --accent-border:rgba(129,140,248,.34); --on-accent:#0a0f1c;
  --good:#34d399; --good-soft:rgba(16,185,129,.13); --good-border:rgba(52,211,153,.30);
  --warn:#fbbf24; --warn-soft:rgba(245,158,11,.12); --warn-border:rgba(251,191,36,.28);
  --bad:#fb7185; --bad-soft:rgba(244,63,94,.13); --bad-border:rgba(251,113,133,.30);
  --purple:#c4b5fd; --purple-soft:rgba(139,92,246,.15); --purple-border:rgba(196,181,253,.30);
  --teal:#5eead4; --teal-soft:rgba(20,184,166,.13); --teal-border:rgba(94,234,212,.28);
  --ring-track:#22314e;
  --shadow-sm:0 1px 2px rgba(0,0,0,.4);
  --shadow:0 1px 2px rgba(0,0,0,.35), 0 18px 44px -24px rgba(0,0,0,.8);
}
* { box-sizing:border-box; }
html, body { margin:0; padding:0; }
body {
  min-height:100vh;
  background-color:var(--bg); background-image:var(--bg-grad); background-repeat:no-repeat; background-attachment:fixed;
  color:var(--text);
  font:14px/1.55 ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
  -webkit-font-smoothing:antialiased; text-rendering:optimizeLegibility;
}
a { color:var(--accent); }
[hidden] { display:none !important; }
.wrap { max-width:1200px; margin:0 auto; padding:0 22px; }
::selection { background:var(--accent); color:var(--on-accent); }

/* ---------- header ---------- */
.topbar {
  position:sticky; top:0; z-index:20;
  background:var(--panel);
  background:color-mix(in srgb, var(--panel) 88%, transparent);
  -webkit-backdrop-filter:blur(14px); backdrop-filter:blur(14px);
  border-bottom:1px solid var(--border);
  box-shadow:0 10px 30px -24px rgba(15,23,42,.35);
}
.topbar-in { display:flex; align-items:center; gap:16px; padding:12px 0; flex-wrap:wrap; }
.brand { display:flex; align-items:center; gap:11px; min-width:0; flex:1 1 320px; }
.brand-mark {
  flex-shrink:0; width:36px; height:36px; border-radius:10px;
  display:grid; place-items:center;
  background:linear-gradient(135deg, #4f46e5 0%, #7c3aed 55%, #0d9488 130%);
  color:#fff; font-weight:800; font-size:12px; letter-spacing:.04em;
  box-shadow:0 6px 16px -8px rgba(79,70,229,.65), inset 0 1px 0 rgba(255,255,255,.25);
}
.brand-text { min-width:0; flex:1; }
h1 { margin:0; font-size:17.5px; line-height:1.2; font-weight:750; letter-spacing:-.02em; }
.h1-sub { color:var(--muted); font-weight:550; margin-left:2px; }
.tagline { margin-top:2px; color:var(--muted); font-size:11.5px; line-height:1.35; }
.meta { display:flex; flex-wrap:wrap; gap:6px; margin-bottom:12px; }
.meta:empty { display:none; }
.meta-chip {
  display:inline-flex; align-items:baseline; gap:5px; max-width:100%;
  background:var(--panel); border:1px solid var(--border); border-radius:8px;
  padding:3px 9px; font-size:11.5px; line-height:1.5; box-shadow:var(--shadow-sm);
}
.meta-chip .k { font-size:9px; font-weight:700; letter-spacing:.07em; text-transform:uppercase; color:var(--muted); white-space:nowrap; }
.meta-chip .v { color:var(--text-2); overflow-wrap:anywhere; }
.top-actions { display:flex; gap:8px; flex-wrap:wrap; align-items:center; flex-shrink:0; }
.btn {
  display:inline-flex; align-items:center; justify-content:center; gap:6px;
  height:36px; padding:0 13px; border-radius:10px;
  border:1px solid var(--border); background:var(--panel); color:var(--text-2);
  font:inherit; font-size:12.5px; font-weight:600; line-height:1; white-space:nowrap;
  cursor:pointer; text-decoration:none;
  transition:background .15s ease, border-color .15s ease, color .15s ease, transform .05s ease;
}
.btn:hover { border-color:var(--border-strong); color:var(--text); background:var(--panel-2); }
.btn:active { transform:translateY(1px); }
.btn.primary { background:var(--accent); border-color:var(--accent); color:var(--on-accent); box-shadow:0 6px 16px -10px var(--accent); }
.btn.primary:hover { background:var(--accent-2); border-color:var(--accent-2); color:var(--on-accent); }
.btn.ghost { background:transparent; }
.btn.ghost:hover { background:var(--panel-2); }
.btn.open-link { color:var(--accent); border-color:var(--accent-border); background:var(--accent-soft); font-weight:650; }
.btn.open-link:hover { background:var(--accent); border-color:var(--accent); color:var(--on-accent); }
.btn:focus-visible, .status-btn:focus-visible, input:focus-visible, select:focus-visible {
  outline:none; box-shadow:0 0 0 3px var(--accent-soft); border-color:var(--accent);
}

/* ---------- main / notice ---------- */
main { padding-top:18px; padding-bottom:56px; }
.sync-note {
  display:flex; align-items:flex-start; gap:9px;
  margin-bottom:14px; padding:9px 13px;
  background:var(--panel); border:1px solid var(--border); border-radius:11px;
  color:var(--muted); font-size:12px; line-height:1.5; box-shadow:var(--shadow-sm);
  overflow-wrap:anywhere; word-break:break-word;
}
.sync-note::before {
  content:"i"; flex-shrink:0; width:17px; height:17px; margin-top:1px; border-radius:50%;
  display:grid; place-items:center; background:var(--accent-soft); color:var(--accent);
  border:1px solid var(--accent-border); font-size:10.5px; font-weight:800; font-style:italic;
}
.sync-note:empty { display:none; }

/* ---------- stats ---------- */
.stats { display:grid; grid-template-columns:repeat(8, minmax(0, 1fr)); gap:10px; margin-bottom:14px; }
.stat {
  min-width:0; position:relative;
  display:flex; flex-direction:column; gap:3px;
  background:var(--panel); border:1px solid var(--border); border-radius:12px;
  padding:11px 13px 10px; box-shadow:var(--shadow-sm); overflow:hidden;
}
.stat.showing { grid-column:span 2; }
.stat::after { content:""; position:absolute; left:0; top:0; bottom:0; width:3px; background:var(--border); opacity:.9; }
.stat-k { display:flex; align-items:center; gap:6px; font-size:10px; font-weight:700; letter-spacing:.075em; text-transform:uppercase; color:var(--muted); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.stat-k::before { content:""; width:6px; height:6px; border-radius:50%; background:currentColor; opacity:.55; flex-shrink:0; }
.stat-v { font-size:22px; font-weight:750; line-height:1.12; letter-spacing:-.02em; font-variant-numeric:tabular-nums; color:var(--text); }
.stat-v small { font-size:11.5px; font-weight:600; color:var(--muted); letter-spacing:0; }
.stat.showing .stat-k { color:var(--text-2); }
.stat.showing .stat-v { color:var(--text); }
.stat.showing::after { background:var(--border-strong); }
.stat.new .stat-k { color:var(--accent); }
.stat.new::after { background:var(--accent); }
.stat.saved .stat-k { color:var(--teal); }
.stat.saved::after { background:var(--teal); }
.stat.applied .stat-k { color:var(--good); }
.stat.applied::after { background:var(--good); }
.stat.interview .stat-k { color:var(--purple); }
.stat.interview::after { background:var(--purple); }
.stat.rejected .stat-k { color:var(--bad); }
.stat.rejected::after { background:var(--bad); }
.stat.flagged .stat-k { color:var(--warn); }
.stat.flagged::after { background:var(--warn); }
.stat.new .stat-v { color:var(--accent); }
.stat.saved .stat-v { color:var(--teal); }
.stat.applied .stat-v { color:var(--good); }
.stat.interview .stat-v { color:var(--purple); }
.stat.rejected .stat-v { color:var(--bad); }
.stat.flagged .stat-v { color:var(--warn); }

/* ---------- toolbar ---------- */
.panel { background:var(--panel); border:1px solid var(--border); border-radius:var(--radius); box-shadow:var(--shadow); }
.toolbar { padding:14px 15px 15px; display:flex; flex-direction:column; gap:12px; }
.search-box { position:relative; }
.search-box svg { position:absolute; left:14px; top:50%; transform:translateY(-50%); color:var(--faint); pointer-events:none; }
.search-box input {
  width:100%; height:42px; padding:0 14px 0 40px;
  border:1px solid var(--border); border-radius:11px;
  background:var(--panel-2); color:var(--text); font:inherit; font-size:13.5px;
  transition:border-color .15s ease, background .15s ease;
}
.search-box input::placeholder { color:var(--faint); }
.search-box input:focus { outline:none; border-color:var(--accent); background:var(--panel); box-shadow:0 0 0 3px var(--accent-soft); }
.filter-grid { display:grid; grid-template-columns:repeat(7, minmax(0, 1fr)) auto; gap:10px; align-items:end; }
.field { display:flex; flex-direction:column; gap:4px; min-width:0; }
.field-label { font-size:10px; font-weight:700; letter-spacing:.075em; text-transform:uppercase; color:var(--muted); padding-left:2px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.select-wrap { position:relative; display:block; }
.select-wrap::after {
  content:""; position:absolute; right:13px; top:50%; width:6px; height:6px;
  border-right:1.8px solid var(--muted); border-bottom:1.8px solid var(--muted);
  transform:translateY(-70%) rotate(45deg); pointer-events:none;
}
.select-wrap select {
  width:100%; height:38px; padding:0 30px 0 11px;
  -webkit-appearance:none; appearance:none;
  border:1px solid var(--border); border-radius:9px;
  background:var(--panel-2); color:var(--text); font:inherit; font-size:12.5px; font-weight:550;
  cursor:pointer; text-overflow:ellipsis;
  transition:border-color .15s ease, background .15s ease;
}
.select-wrap select:hover { border-color:var(--border-strong); }
.select-wrap select:focus { outline:none; border-color:var(--accent); background:var(--panel); box-shadow:0 0 0 3px var(--accent-soft); }
.reset-btn { height:38px; padding:0 14px; }

/* ---------- job cards ---------- */
.cards { display:flex; flex-direction:column; gap:14px; margin-top:16px; }
.card {
  position:relative; background:var(--panel); border:1px solid var(--border);
  border-radius:var(--radius); padding:18px 20px 13px; box-shadow:var(--shadow);
  transition:border-color .15s ease, box-shadow .15s ease;
}
.card:hover { border-color:var(--border-strong); }
.card::before { content:""; position:absolute; left:-1px; top:18px; bottom:18px; width:3px; border-radius:0 3px 3px 0; background:transparent; }
.card.is-new::before { background:var(--accent); }
.card.flagged::before { background:var(--bad); }
.card-head { display:flex; align-items:flex-start; justify-content:space-between; gap:18px; }
.head-text { min-width:0; flex:1; }
.title-row { display:flex; align-items:baseline; gap:9px; min-width:0; }
.rank { flex-shrink:0; font-size:11.5px; font-weight:650; color:var(--faint); font-variant-numeric:tabular-nums; letter-spacing:.02em; }
.job-title-h { margin:0; min-width:0; font:inherit; letter-spacing:inherit; }
.job-title { margin:0; font-size:17.5px; font-weight:720; line-height:1.32; letter-spacing:-.015em; overflow-wrap:anywhere; }
a.job-title { color:var(--text); text-decoration:none; }
a.job-title:hover { color:var(--accent); }
a.job-title .ext { display:inline-block; margin-left:5px; font-size:12px; color:var(--faint); transform:translateY(-1px); }
a.job-title:hover .ext { color:var(--accent); }
.job-meta { display:flex; flex-wrap:wrap; align-items:center; gap:3px 8px; margin-top:6px; color:var(--muted); font-size:12.5px; line-height:1.5; }
.m-company { color:var(--text-2); font-weight:650; }
.m-company.missing { color:var(--faint); font-weight:500; font-style:italic; }
.m-muted { color:var(--muted); }
.dot { color:var(--faint); }
.src-pill {
  display:inline-flex; align-items:center; height:19px; padding:0 8px;
  background:var(--panel-3); border:1px solid var(--border); border-radius:999px;
  font-size:10.5px; font-weight:650; letter-spacing:.02em; color:var(--text-2); text-transform:capitalize;
}
.badges { display:flex; flex-wrap:wrap; gap:6px; margin-top:11px; }
.badge {
  display:inline-flex; align-items:center; height:22px; padding:0 9px;
  border-radius:999px; border:1px solid transparent;
  font-size:10.5px; font-weight:700; letter-spacing:.02em; white-space:nowrap;
}
.badge.new { background:var(--accent); color:var(--on-accent); letter-spacing:.07em; }
.badge.bad { background:var(--bad-soft); color:var(--bad); border-color:var(--bad-border); }
.badge.warn { background:var(--warn-soft); color:var(--warn); border-color:var(--warn-border); }
.badge.purple { background:var(--purple-soft); color:var(--purple); border-color:var(--purple-border); }
.badge.teal { background:var(--teal-soft); color:var(--teal); border-color:var(--teal-border); }
.badge.info { background:var(--accent-soft); color:var(--accent); border-color:var(--accent-border); }
.badge.neutral { background:var(--panel-3); color:var(--muted); border-color:var(--border); }
.badge.status { background:var(--panel-3); color:var(--text-2); border-color:var(--border); }
.badge.status.saved { background:var(--teal-soft); color:var(--teal); border-color:var(--teal-border); }
.badge.status.applied { background:var(--good-soft); color:var(--good); border-color:var(--good-border); }
.badge.status.interview { background:var(--purple-soft); color:var(--purple); border-color:var(--purple-border); }
.badge.status.rejected { background:var(--bad-soft); color:var(--bad); border-color:var(--bad-border); }

/* score rings */
.scores { display:flex; align-items:flex-start; gap:14px; flex-shrink:0; padding-top:2px; }
.score-box { display:flex; flex-direction:column; align-items:center; gap:5px; min-width:58px; }
.score-box .ring {
  --ring-color:var(--accent); --p:0;
  position:relative; width:56px; height:56px; border-radius:50%;
  display:grid; place-items:center;
  background:conic-gradient(var(--ring-color) calc(var(--p) * 1%), var(--ring-track) 0);
}
.score-box.apply .ring { width:62px; height:62px; }
.score-box.apply .ring::before { inset:5px; }
.score-box .ring::before { content:""; position:absolute; inset:4px; border-radius:50%; background:var(--panel); }
.score-box .ring .n { position:relative; z-index:1; font-size:18px; font-weight:750; line-height:1; letter-spacing:-.03em; font-variant-numeric:tabular-nums; color:var(--text); }
.score-box.apply.hi .ring { --ring-color:var(--good); }
.score-box.apply.mid .ring { --ring-color:var(--warn); }
.score-box.apply.low .ring { --ring-color:var(--bad); }
.score-box.match .ring { --ring-color:var(--accent); width:48px; height:48px; }
.score-box.match .ring .n { font-size:15px; }
.score-box.match .ring::before { inset:4px; }
.score-box .l { font-size:9.5px; font-weight:700; letter-spacing:.075em; text-transform:uppercase; color:var(--muted); white-space:nowrap; }
.score-box.apply .l { color:var(--text-2); }

/* cv bars + skills */
.cv-bars { display:flex; flex-direction:column; gap:5px; margin-top:14px; padding:10px 12px; background:var(--panel-2); border:1px solid var(--border); border-radius:11px; }
.cv-row { display:flex; align-items:center; gap:10px; font-size:12px; min-height:18px; }
.cv-name { flex-shrink:0; width:170px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; color:var(--muted); font-weight:550; }
.best-tag { display:inline-block; margin-left:5px; padding:0 5px; border-radius:4px; background:var(--good-soft); color:var(--good); border:1px solid var(--good-border); font-size:9px; font-weight:750; letter-spacing:.06em; text-transform:uppercase; vertical-align:1px; }
.bar { flex:1; height:6px; background:var(--ring-track); border-radius:999px; overflow:hidden; }
.bar i { display:block; height:100%; background:var(--accent); border-radius:999px; }
.cv-row.best .cv-name { color:var(--text); font-weight:650; }
.cv-row.best .bar i { background:var(--good); }
.cv-val { width:30px; flex-shrink:0; text-align:right; font-variant-numeric:tabular-nums; font-weight:600; color:var(--muted); }
.skills { display:flex; flex-direction:column; gap:6px; margin-top:11px; }
.skill-line { display:flex; flex-wrap:wrap; align-items:center; gap:5px; font-size:12px; }
.skill-line .lab { flex-shrink:0; width:62px; color:var(--muted); font-size:9.5px; font-weight:700; letter-spacing:.07em; text-transform:uppercase; }
.chips { display:flex; flex-wrap:wrap; gap:5px; }
.chip { display:inline-flex; align-items:center; padding:2px 8px; border-radius:6px; border:1px solid var(--border); background:var(--panel-3); color:var(--text-2); font-size:11.5px; font-weight:550; line-height:1.4; }
.chip.match { background:var(--good-soft); color:var(--good); border-color:var(--good-border); }
.chip.gap { background:var(--warn-soft); color:var(--warn); border-color:var(--warn-border); }

/* flags, description, note */
.flags-list { display:flex; flex-direction:column; gap:6px; margin-top:12px; }
.flag-line { font-size:12px; line-height:1.5; padding:8px 11px; border-radius:10px; border:1px solid var(--border); background:var(--panel-2); color:var(--text-2); overflow-wrap:anywhere; }
.flag-line b { font-weight:750; }
.flag-line.bad { background:var(--bad-soft); border-color:var(--bad-border); color:var(--bad); }
.flag-line.warn { background:var(--warn-soft); border-color:var(--warn-border); color:var(--warn); }
.flag-line.purple { background:var(--purple-soft); border-color:var(--purple-border); color:var(--purple); }
.desc { margin-top:12px; padding:12px 14px; background:var(--panel-2); border:1px solid var(--border); border-radius:12px; color:var(--text-2); font-size:12.5px; line-height:1.6; white-space:pre-wrap; word-break:break-word; max-height:320px; overflow:auto; }
.desc.clamped { display:none; }
.tracker-note { display:inline-flex; align-items:center; margin-top:10px; padding:4px 10px; border-radius:8px; background:var(--teal-soft); border:1px solid var(--teal-border); color:var(--teal); font-size:12px; font-weight:600; }

/* card footer */
.card-foot { display:flex; flex-wrap:wrap; align-items:center; gap:8px; margin-top:14px; padding-top:12px; border-top:1px solid var(--border); }
.status-group { display:flex; flex-wrap:wrap; align-items:center; gap:6px; }
.status-group::before { content:"Track"; margin-right:2px; font-size:9.5px; font-weight:700; letter-spacing:.075em; text-transform:uppercase; color:var(--muted); }
.status-btn {
  display:inline-flex; align-items:center; gap:6px; height:28px; padding:0 11px;
  border:1px solid var(--border); border-radius:999px; background:var(--panel);
  color:var(--muted); font:inherit; font-size:11.5px; font-weight:600; line-height:1; cursor:pointer;
  transition:background .15s ease, border-color .15s ease, color .15s ease;
}
.status-btn:hover { border-color:var(--border-strong); color:var(--text); background:var(--panel-2); }
.status-btn::before { content:""; width:6px; height:6px; border-radius:50%; background:currentColor; opacity:.5; }
.status-btn.active { font-weight:700; }
.status-btn.active::before { opacity:1; }
.status-btn.active.saved { background:var(--teal-soft); color:var(--teal); border-color:var(--teal-border); }
.status-btn.active.applied { background:var(--good-soft); color:var(--good); border-color:var(--good-border); }
.status-btn.active.interview { background:var(--purple-soft); color:var(--purple); border-color:var(--purple-border); }
.status-btn.active.rejected { background:var(--bad-soft); color:var(--bad); border-color:var(--bad-border); }
.status-btn.clear { border-style:dashed; color:var(--muted); }
.status-btn.clear::before { display:none; }
.spacer { flex:1; }
.card-foot .btn { height:30px; padding:0 11px; font-size:11.5px; border-radius:9px; }

/* empty + footer + toast */
.empty { margin-top:16px; padding:54px 20px; text-align:center; background:var(--panel); border:1px dashed var(--border-strong); border-radius:var(--radius); color:var(--muted); }
.empty-title { margin-top:10px; font-size:15px; font-weight:700; color:var(--text-2); }
.empty-sub { margin-top:4px; font-size:12.5px; }
.empty-glyph { width:42px; height:42px; margin:0 auto; border-radius:12px; display:grid; place-items:center; background:var(--panel-3); color:var(--muted); }
.footer { margin-top:26px; text-align:center; color:var(--faint); font-size:11.5px; }
.toast {
  position:fixed; left:50%; bottom:22px; transform:translateX(-50%); z-index:50;
  max-width:min(620px, calc(100vw - 32px)); padding:10px 16px; border-radius:999px;
  background:#0f172a; color:#f8fafc; font-size:12.5px; font-weight:550; text-align:center;
  box-shadow:0 14px 34px -10px rgba(0,0,0,.45); border:1px solid rgba(255,255,255,.08);
}
:root[data-theme="dark"] .toast { background:#e2e8f0; color:#0f172a; border-color:transparent; }

/* responsive */
@media (max-width:1060px) {
  .filter-grid { grid-template-columns:repeat(4, minmax(0, 1fr)); }
  .stats { grid-template-columns:repeat(4, minmax(0, 1fr)); }
}
@media (max-width:760px) {
  .wrap { padding:0 15px; }
  .topbar { position:static; }
  .topbar-in { padding:10px 0; gap:10px; }
  .top-actions { width:100%; }
  .top-actions .btn { flex:1 1 auto; }
  .stats { gap:8px; }
  .stat { padding:9px 11px 8px; }
  .card { padding:15px 15px 12px; }
  .card-head { flex-direction:column; gap:12px; }
  .scores { padding-top:0; }
  .cv-name { width:110px; }
  main { padding-top:14px; }
}
@media (max-width:520px) {
  .filter-grid { grid-template-columns:repeat(2, minmax(0, 1fr)); }
  .stats { grid-template-columns:repeat(2, minmax(0, 1fr)); }
  .card-foot .spacer { display:none; }
}
@media print {
  body { background:#fff; }
  .topbar { position:static; backdrop-filter:none; }
  .toolbar, .top-actions, .sync-note, .status-group, .card-foot .btn, .toast { display:none !important; }
  .card { box-shadow:none; break-inside:avoid; }
}
</style>
</head>
<body>
<script>
(function () {
  try {
    var t = localStorage.getItem("jobhunt-theme");
    if (!t) t = (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) ? "dark" : "light";
    document.documentElement.dataset.theme = t;
  } catch (e) {}
})();
</script>
<header class="topbar">
  <div class="wrap topbar-in">
    <div class="brand">
      <div class="brand-mark" aria-hidden="true">JH</div>
      <div class="brand-text">
        <h1>Job Hunt <span class="h1-sub">Dashboard</span></h1>
        <div class="tagline">Resume-matched jobs, ranked by worth your time</div>
      </div>
    </div>
    <div class="top-actions">
      <button id="theme-toggle" class="btn ghost" type="button" title="Toggle dark mode">Dark mode</button>
      <button id="copy-tracker" class="btn" type="button">Copy JSON</button>
      <button id="download-tracker" class="btn primary" type="button">Download tracker JSON</button>
    </div>
  </div>
</header>
<main class="wrap">
  <div id="meta" class="meta" aria-label="Run details"></div>
  <div id="tracker-hint" class="sync-note"></div>
  <section class="stats" id="stats" aria-label="Overview"></section>
  <section class="panel toolbar" aria-label="Filters">
    <div class="search-box">
      <svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="11" cy="11" r="7"></circle><path d="m20 20-3.2-3.2"></path></svg>
      <input id="q" type="search" placeholder="Search title, company, skills or description..." autocomplete="off" aria-label="Search jobs">
    </div>
    <div class="filter-grid">
      <label class="field"><span class="field-label">Source</span><span class="select-wrap"><select id="source" title="Source"><option value="all">All sources</option></select></span></label>
      <label class="field"><span class="field-label">Min score</span><span class="select-wrap"><select id="min-score" title="Minimum score">
        <option value="0">Any score</option>
        <option value="50">Score 50+</option>
        <option value="60">Score 60+</option>
        <option value="70">Score 70+</option>
        <option value="80">Score 80+</option>
        <option value="90">Score 90+</option>
      </select></span></label>
      <label class="field"><span class="field-label">Seniority</span><span class="select-wrap"><select id="seniority" title="Seniority">
        <option value="all">Any seniority</option>
        <option value="Junior">Junior</option>
        <option value="Mid">Mid</option>
        <option value="Senior">Senior</option>
        <option value="Not specified">Not specified</option>
      </select></span></label>
      <label class="field"><span class="field-label">App status</span><span class="select-wrap"><select id="status" title="Application status">
        <option value="all">Any status</option>
        <option value="untracked">Untracked</option>
        <option value="new">New since last run</option>
        <option value="Saved">Saved</option>
        <option value="Applied">Applied</option>
        <option value="Interview">Interview</option>
        <option value="Rejected">Rejected</option>
      </select></span></label>
      <label class="field"><span class="field-label">Work mode</span><span class="select-wrap"><select id="remote" title="Remote track">
        <option value="all">Any work mode</option>
        <option value="Remote">Remote</option>
        <option value="Hybrid">Hybrid</option>
        <option value="On-site">On-site / not stated</option>
      </select></span></label>
      <label class="field"><span class="field-label">Quality flags</span><span class="select-wrap"><select id="flags" title="Quality flags">
        <option value="all">All jobs</option>
        <option value="hide">Hide flagged</option>
        <option value="only">Flagged only</option>
      </select></span></label>
      <label class="field"><span class="field-label">Sort by</span><span class="select-wrap"><select id="sort" title="Sort">
        <option value="score">Worth your time</option>
        <option value="match">Match score</option>
        <option value="newest">Newest first</option>
        <option value="relevance">Relevance</option>
      </select></span></label>
      <button id="reset" class="btn reset-btn" type="button">Reset filters</button>
    </div>
  </section>
  <section id="cards" class="cards" aria-label="Jobs"></section>
  <div id="empty" class="empty" hidden>
    <div class="empty-glyph" aria-hidden="true"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><circle cx="11" cy="11" r="7"></circle><path d="m20 20-3.2-3.2"></path></svg></div>
    <div class="empty-title">No jobs match the current filters.</div>
    <div class="empty-sub">Try clearing the filters or widening the minimum score.</div>
  </div>
  <footer class="footer" id="footer"></footer>
  <div id="toast" class="toast" role="status" hidden></div>
</main>
<script>
const JOBS = /*__JOBS__*/[];
const TRACKER = /*__TRACKER__*/{};
const META = /*__META__*/{};
const LABELS = /*__LABELS__*/[];
</script>
<script>
(function () {
  "use strict";
  const STATUSES = ["Saved", "Applied", "Interview", "Rejected"];
  const OVERRIDE_KEY = "jobhunt-tracker-v1";
  const THEME_KEY = "jobhunt-theme";

  const escapeHtml = function (s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  };
  const norm = function (s) { return String(s == null ? "" : s).toLowerCase(); };
  const numOr = function (v, d) {
    const n = Number(v);
    return (v === null || v === undefined || v === "" || !isFinite(n)) ? d : n;
  };

  function isFlagged(job) {
    return !!(job.scam_label || job.ghost_flags || job.quality_flags);
  }
  function effectiveScore(job) {
    const v = (job.apply !== null && job.apply !== undefined) ? job.apply : job.match;
    return (v === null || v === undefined) ? -1 : Number(v);
  }
  function jobMatches(job, st, statusOf) {
    const q = norm(st.q).trim();
    if (q) {
      const hay = norm([job.title, job.company, job.location, job.matched, job.missing, job.description].join(" "));
      const tokens = q.split(/\s+/).filter(Boolean);
      if (tokens.some(function (tok) { return hay.indexOf(tok) === -1; })) return false;
    }
    if (st.source && st.source !== "all" && job.source !== st.source) return false;
    if (st.seniority && st.seniority !== "all") {
      const parts = String(job.seniority || "").split("/");
      if (st.seniority === "Not specified") {
        if (parts.some(function (p) { return p && p !== "Not specified"; })) return false;
      } else if (parts.indexOf(st.seniority) === -1) return false;
    }
    if (st.remote && st.remote !== "all" && (job.remote || "On-site") !== st.remote) return false;
    if (st.flags === "hide" && isFlagged(job)) return false;
    if (st.flags === "only" && !isFlagged(job)) return false;
    const minScore = Number(st.minScore || 0);
    if (minScore > 0) {
      const sc = (job.apply !== null && job.apply !== undefined) ? job.apply : job.match;
      if (sc === null || sc === undefined || Number(sc) < minScore) return false;
    }
    if (st.status && st.status !== "all") {
      const cur = statusOf ? statusOf(job) : (job.status || "");
      if (st.status === "new") { if (!job.is_new) return false; }
      else if (st.status === "untracked") { if (cur) return false; }
      else if (cur !== st.status) return false;
    }
    return true;
  }
  function sortJobs(jobs, sort) {
    const arr = jobs.slice();
    const cmp = function (a, b) {
      if (sort === "match") return numOr(b.match, -1) - numOr(a.match, -1) || effectiveScore(b) - effectiveScore(a) || (a.rank - b.rank);
      if (sort === "newest") return String(b.date_posted || "").localeCompare(String(a.date_posted || "")) || effectiveScore(b) - effectiveScore(a) || (a.rank - b.rank);
      if (sort === "relevance") return numOr(b.relevance, -1) - numOr(a.relevance, -1) || numOr(b.match, -1) - numOr(a.match, -1) || (a.rank - b.rank);
      return effectiveScore(b) - effectiveScore(a) || numOr(b.match, -1) - numOr(a.match, -1) || (a.rank - b.rank);
    };
    arr.sort(cmp);
    return arr;
  }
  function makeStatusUpdate(trk, job, wanted, at) {
    const entries = trk.entries || (trk.entries = {});
    const curEntry = entries[job.key];
    const cur = (curEntry && curEntry.status) || "";
    const next = wanted === "" ? "" : (cur === wanted ? "" : wanted);
    let e = curEntry;
    if (!e) {
      e = entries[job.key] = {
        key: job.key, url_key: job.key, title: job.title, company: job.company,
        url: job.url, location: job.location, status: "", status_updated: "",
        status_history: [], seen_dates: [], url_keys: job.key ? [job.key] : [],
        urls: job.url ? [job.url] : [], times_seen: 1, first_seen: at
      };
    }
    e.status = next;
    e.status_updated = at;
    if (!Array.isArray(e.status_history)) e.status_history = [];
    e.status_history.push({ status: next || "cleared", at: at });
    if (e.status_history.length > 50) e.status_history = e.status_history.slice(-50);
    trk.updated_at = at;
    return next;
  }
  function applyFilters(jobs, st, statusOf) {
    return sortJobs(jobs.filter(function (j) { return jobMatches(j, st, statusOf); }), st.sort || "score");
  }

  const api = { escapeHtml: escapeHtml, norm: norm, isFlagged: isFlagged, effectiveScore: effectiveScore,
    jobMatches: jobMatches, sortJobs: sortJobs, applyFilters: applyFilters, makeStatusUpdate: makeStatusUpdate,
    STATUSES: STATUSES, OVERRIDE_KEY: OVERRIDE_KEY, THEME_KEY: THEME_KEY };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  if (typeof globalThis !== "undefined") globalThis.__jobhunt = api;
  if (typeof document === "undefined") return;

  // ---- browser UI -------------------------------------------------------
  const state = { q: "", source: "all", minScore: "0", seniority: "all", status: "all",
                  remote: "all", flags: "all", sort: "score" };
  const trackerState = { version: TRACKER.version || 1, entries: {}, runs: TRACKER.runs || [],
                         updated_at: TRACKER.updated_at || "" };
  Object.keys(TRACKER.entries || {}).forEach(function (k) {
    trackerState.entries[k] = JSON.parse(JSON.stringify(TRACKER.entries[k]));
  });
  const jobByKey = {};
  JOBS.forEach(function (j) { if (!(j.key in jobByKey)) jobByKey[j.key] = j; });
  if (!trackerState.created_at && TRACKER.created_at) trackerState.created_at = TRACKER.created_at;

  let overrides = {};
  try { overrides = JSON.parse(localStorage.getItem(OVERRIDE_KEY) || "{}") || {}; } catch (e) { overrides = {}; }
  Object.keys(overrides).forEach(function (key) {
    const ov = overrides[key], e = trackerState.entries[key];
    if (!e || !ov) return;
    if (!e.status_updated || String(ov.at || "") > String(e.status_updated || "")) {
      e.status = ov.status || "";
      e.status_updated = ov.at || "";
    }
  });

  function saveOverrides() {
    try { localStorage.setItem(OVERRIDE_KEY, JSON.stringify(overrides)); } catch (e) {}
  }
  function statusOf(job) {
    const e = trackerState.entries[job.key];
    return e ? (e.status || "") : (job.status || "");
  }
  function nowIso() { return new Date().toISOString().replace(/\.\d{3}Z$/, "Z"); }

  function $(id) { return document.getElementById(id); }
  let toastTimer = null;
  function showToast(msg) {
    const t = $("toast");
    if (!t) return;
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.hidden = true; }, 6000);
  }
  function setStatus(job, wanted) {
    const at = nowIso();
    const next = makeStatusUpdate(trackerState, job, wanted, at);
    overrides[job.key] = { status: next, at: at };
    saveOverrides();
    render();
    showToast(next ? ("Marked as " + next + ". Remember to download the tracker JSON to sync it with the next run.")
                   : "Status cleared.");
  }
  function downloadJSON(obj, filename) {
    try {
      const blob = new Blob([JSON.stringify(obj, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
      return true;
    } catch (e) { return false; }
  }
  function copyJSON() {
    trackerState.updated_at = nowIso();
    const txt = JSON.stringify(trackerState, null, 2);
    const fallback = function () {
      try {
        const ta = document.createElement("textarea");
        ta.value = txt;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand("copy");
        ta.remove();
        showToast(ok ? "Tracker JSON copied to clipboard." : "Copy failed - use Download tracker JSON.");
      } catch (e) { showToast("Copy failed - use Download tracker JSON."); }
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(txt).then(function () { showToast("Tracker JSON copied to clipboard."); }, fallback);
    } else { fallback(); }
  }
  function applyTheme(theme) {
    document.documentElement.dataset.theme = theme;
    try { localStorage.setItem(THEME_KEY, theme); } catch (e) {}
    const b = $("theme-toggle");
    if (b) b.textContent = theme === "dark" ? "Light mode" : "Dark mode";
  }
  function toggleTheme() {
    applyTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark");
  }

  function chips(csv, cls) {
    return String(csv || "").split(/\s*,\s*/).filter(Boolean).map(function (s) {
      return '<span class="chip ' + cls + '">' + escapeHtml(s) + '</span>';
    }).join("");
  }
  function scoreRing(value, label, cls, title) {
    const v = Math.max(0, Math.min(100, Math.round(Number(value))));
    const tone = cls === "apply" ? (v >= 65 ? " hi" : (v >= 45 ? " mid" : " low")) : "";
    return '<div class="score-box ' + cls + tone + '" title="' + escapeHtml(title) + '">' +
      '<div class="ring" style="--p:' + v + '"><span class="n">' + v + '</span></div>' +
      '<div class="l">' + label + '</div></div>';
  }
  function cardHtml(job) {
    const cur = statusOf(job);
    const url = /^https?:\/\//i.test(job.url || "") ? job.url : "";
    const titleInner = escapeHtml(job.title || "(untitled)");
    const titleHtml = url
      ? '<a class="job-title" href="' + escapeHtml(url) + '" target="_blank" rel="noopener noreferrer">' + titleInner + '<span class="ext" aria-hidden="true">↗</span></a>'
      : '<span class="job-title">' + titleInner + '</span>';

    const metaBits = [];
    metaBits.push(job.company
      ? '<span class="m-company">' + escapeHtml(job.company) + '</span>'
      : '<span class="m-company missing">No company</span>');
    if (job.location) metaBits.push('<span>' + escapeHtml(job.location) + '</span>');
    if (job.source) metaBits.push('<span class="src-pill">' + escapeHtml(job.source) + '</span>');
    if (job.date_posted) metaBits.push('<span>Posted ' + escapeHtml(job.date_posted) + '</span>');
    if (job.first_seen) metaBits.push('<span class="m-muted">First seen ' + escapeHtml(job.first_seen) + '</span>');
    if (job.salary) metaBits.push('<span>' + escapeHtml(job.salary) + '</span>');
    if (job.seniority && job.seniority !== "Not specified") metaBits.push('<span>Level: ' + escapeHtml(job.seniority) + '</span>');
    const metaHtml = '<div class="job-meta">' + metaBits.join('<span class="dot" aria-hidden="true">·</span>') + '</div>';

    const badges = [];
    if (job.is_new) badges.push('<span class="badge new">NEW</span>');
    if (cur) badges.push('<span class="badge status ' + cur.toLowerCase() + '">' + escapeHtml(cur) + '</span>');
    if (job.scam_label === "POTENTIALLY SCAM") badges.push('<span class="badge bad" title="' + escapeHtml(job.scam_flags) + '">' + escapeHtml(job.scam_label) + '</span>');
    else if (job.scam_label === "SUSPICIOUS") badges.push('<span class="badge warn" title="' + escapeHtml(job.scam_flags) + '">' + escapeHtml(job.scam_label) + '</span>');
    if (job.ghost_flags) badges.push('<span class="badge purple" title="' + escapeHtml(job.ghost_flags) + '">Ghost-job signal</span>');
    if (job.quality_flags) badges.push('<span class="badge warn" title="' + escapeHtml(job.quality_flags) + '">Quality note</span>');
    if (job.remote === "Remote") badges.push('<span class="badge teal">Remote</span>');
    else if (job.remote === "Hybrid") badges.push('<span class="badge info">Hybrid</span>');
    if (job.distance_km !== null && job.distance_km !== undefined) badges.push('<span class="badge neutral">~' + escapeHtml(String(Math.round(job.distance_km))) + ' km</span>');
    if (job.finnish) badges.push('<span class="badge neutral">' + escapeHtml(job.finnish) + '</span>');

    const boxes = [];
    if (job.apply !== null && job.apply !== undefined) boxes.push(scoreRing(job.apply, "apply score", "apply", "Worth your time: match score, freshness, description richness and trust signals combined"));
    if (job.match !== null && job.match !== undefined) boxes.push(scoreRing(job.match, "match", "match", "Resume match score"));
    if (!boxes.length && job.relevance !== null && job.relevance !== undefined) boxes.push(scoreRing(job.relevance, "relevance", "", "Relevance score"));

    let cvHtml = "";
    if (LABELS && LABELS.length) {
      cvHtml = '<div class="cv-bars" aria-label="Resume match scores">' + LABELS.map(function (lab) {
        const sc = job.scores ? job.scores[lab] : null;
        const has = sc !== null && sc !== undefined;
        const val = has ? Math.max(0, Math.min(100, Number(sc))) : 0;
        const isBest = job.best === lab;
        return '<div class="cv-row' + (isBest ? ' best' : '') + '"><span class="cv-name" title="' + escapeHtml(lab) + '">' + escapeHtml(lab) + (isBest ? '<span class="best-tag">best</span>' : '') + '</span><div class="bar"><i style="width:' + val + '%"></i></div><span class="cv-val">' + (has ? Math.round(val) : '-') + '</span></div>';
      }).join("") + '</div>';
    }
    let skillHtml = "";
    if (job.matched) skillHtml += '<div class="skill-line"><span class="lab">Matches</span><span class="chips">' + chips(job.matched, "match") + '</span></div>';
    if (job.missing) skillHtml += '<div class="skill-line"><span class="lab">Gaps</span><span class="chips">' + chips(job.missing, "gap") + '</span></div>';
    let flagHtml = "";
    if (job.scam_flags) flagHtml += '<div class="flag-line bad"><b>' + escapeHtml(job.scam_label || "Flagged") + ':</b> ' + escapeHtml(job.scam_flags) + '</div>';
    if (job.ghost_flags) flagHtml += '<div class="flag-line purple"><b>Ghost:</b> ' + escapeHtml(job.ghost_flags) + '</div>';
    if (job.quality_flags) flagHtml += '<div class="flag-line warn"><b>Quality:</b> ' + escapeHtml(job.quality_flags) + '</div>';
    const statusBtns = STATUSES.map(function (s) {
      return '<button type="button" class="status-btn ' + s.toLowerCase() + (cur === s ? ' active' : '') + '" data-key="' + escapeHtml(job.key) + '" data-status="' + s + '" aria-pressed="' + (cur === s ? 'true' : 'false') + '" title="Mark this job as ' + s + '">' + s + '</button>';
    }).join("");
    const descHtml = job.description ? '<div class="desc clamped">' + escapeHtml(job.description) + '</div>' : "";
    const noteHtml = job.note ? '<div class="tracker-note">' + escapeHtml(job.note) + '</div>' : "";
    const clearBtn = cur ? '<button type="button" class="status-btn clear" data-key="' + escapeHtml(job.key) + '" data-status="__clear__" title="Clear status">Clear</button>' : '';
    const descBtn = job.description ? '<button type="button" class="btn ghost desc-toggle" aria-expanded="false">Show description</button>' : '';
    const openBtn = url ? '<a class="btn open-link" href="' + escapeHtml(url) + '" target="_blank" rel="noopener noreferrer">Open posting ↗</a>' : '';
    return '<article class="card' + (isFlagged(job) ? ' flagged' : '') + (job.is_new ? ' is-new' : '') + '" data-key="' + escapeHtml(job.key) + '">' +
      '<div class="card-head"><div class="head-text">' +
      '<div class="title-row"><span class="rank">#' + escapeHtml(String(job.rank || "")) + '</span><h2 class="job-title-h">' + titleHtml + '</h2></div>' +
      metaHtml +
      (badges.length ? '<div class="badges">' + badges.join("") + '</div>' : '') +
      '</div><div class="scores">' + boxes.join("") + '</div></div>' +
      cvHtml +
      (skillHtml ? '<div class="skills">' + skillHtml + '</div>' : '') +
      (flagHtml ? '<div class="flags-list">' + flagHtml + '</div>' : '') +
      descHtml + noteHtml +
      '<div class="card-foot"><div class="status-group" role="group" aria-label="Application status">' + statusBtns + '</div><span class="spacer"></span>' +
      clearBtn + descBtn + openBtn + '</div></article>';
  }

  function render() {
    const shown = applyFilters(JOBS, state, statusOf);
    const counts = { new: 0, flagged: 0 };
    STATUSES.forEach(function (s) { counts[s.toLowerCase()] = 0; });
    JOBS.forEach(function (j) {
      if (j.is_new) counts.new++;
      if (isFlagged(j)) counts.flagged++;
      const s = statusOf(j);
      if (s && counts[s.toLowerCase()] !== undefined) counts[s.toLowerCase()]++;
    });
    $("stats").innerHTML =
      '<div class="stat showing"><span class="stat-k">Showing</span><span class="stat-v">' + shown.length + ' <small>of ' + JOBS.length + '</small></span></div>' +
      '<div class="stat new"><span class="stat-k">New</span><span class="stat-v">' + counts.new + '</span></div>' +
      '<div class="stat saved"><span class="stat-k">Saved</span><span class="stat-v">' + counts.saved + '</span></div>' +
      '<div class="stat applied"><span class="stat-k">Applied</span><span class="stat-v">' + counts.applied + '</span></div>' +
      '<div class="stat interview"><span class="stat-k">Interview</span><span class="stat-v">' + counts.interview + '</span></div>' +
      '<div class="stat rejected"><span class="stat-k">Rejected</span><span class="stat-v">' + counts.rejected + '</span></div>' +
      '<div class="stat flagged"><span class="stat-k">Flagged</span><span class="stat-v">' + counts.flagged + '</span></div>';
    $("cards").innerHTML = shown.map(cardHtml).join("");
    $("empty").hidden = shown.length > 0;
  }
  function resetFilters() {
    state.q = ""; state.source = "all"; state.minScore = "0"; state.seniority = "all";
    state.status = "all"; state.remote = "all"; state.flags = "all"; state.sort = "score";
    $("q").value = ""; $("source").value = "all"; $("min-score").value = "0";
    $("seniority").value = "all"; $("status").value = "all"; $("remote").value = "all";
    $("flags").value = "all"; $("sort").value = "score";
    render();
  }

  function metaChips() {
    const parts = [];
    if (META.generated) parts.push({ k: "Generated", v: META.generated });
    (META.lines || []).forEach(function (line) {
      const s = String(line == null ? "" : line).trim();
      if (!s) return;
      const idx = s.indexOf(":");
      if (idx > 0) parts.push({ k: s.slice(0, idx).trim(), v: s.slice(idx + 1).trim() });
      else parts.push({ k: "", v: s });
    });
    return parts.map(function (p) {
      return '<span class="meta-chip">' +
        (p.k ? '<span class="k">' + escapeHtml(p.k) + '</span>' : '') +
        '<span class="v">' + escapeHtml(p.v) + '</span></span>';
    }).join("");
  }

  function init() {
    const sources = [];
    JOBS.forEach(function (j) { if (j.source && sources.indexOf(j.source) === -1) sources.push(j.source); });
    sources.sort();
    const srcSel = $("source");
    sources.forEach(function (s) {
      const opt = document.createElement("option");
      opt.value = s; opt.textContent = s; srcSel.appendChild(opt);
    });
    $("meta").innerHTML = metaChips();
    const curTheme = document.documentElement.dataset.theme || "light";
    $("theme-toggle").textContent = curTheme === "dark" ? "Light mode" : "Dark mode";
    if (META.tracked) {
      $("tracker-hint").textContent = "Mark jobs below as you go - changes stay in this browser. When done, click 'Download tracker JSON' and save it to " +
        (META.tracker_path || "job_tracker.json") + " before the next run.";
    } else {
      $("tracker-hint").textContent = "Persistent tracker is off for this run (--no-tracker). You can still mark jobs here and download job_tracker.json.";
    }
    $("footer").textContent = "Job Hunt Dashboard  ·  " + JOBS.length + " jobs  ·  run " + (META.stamp || "");
    $("q").addEventListener("input", function (e) { state.q = e.target.value; render(); });
    [["source", "source"], ["min-score", "minScore"], ["seniority", "seniority"], ["status", "status"],
     ["remote", "remote"], ["flags", "flags"], ["sort", "sort"]].forEach(function (pair) {
      const el = $(pair[0]);
      if (!el) return;
      el.addEventListener("change", function (e) { state[pair[1]] = e.target.value; render(); });
    });
    $("reset").addEventListener("click", resetFilters);
    $("cards").addEventListener("click", function (ev) {
      const btn = ev.target.closest("[data-status]");
      if (btn) {
        const job = jobByKey[btn.getAttribute("data-key")];
        if (job) {
          const ds = btn.getAttribute("data-status");
          setStatus(job, ds === "__clear__" ? "" : ds);
        }
        return;
      }
      const tog = ev.target.closest(".desc-toggle");
      if (tog) {
        const card = tog.closest(".card");
        const desc = card ? card.querySelector(".desc") : null;
        if (desc) {
          const hidden = desc.classList.toggle("clamped");
          tog.textContent = hidden ? "Show description" : "Hide description";
          tog.setAttribute("aria-expanded", hidden ? "false" : "true");
        }
      }
    });
    $("download-tracker").addEventListener("click", function () {
      trackerState.updated_at = nowIso();
      const ok = downloadJSON(trackerState, "job_tracker.json");
      showToast(ok ? ("Downloaded job_tracker.json - save it to: " + (META.tracker_path || "your output folder"))
                   : "Download failed - use Copy JSON instead.");
    });
    $("copy-tracker").addEventListener("click", copyJSON);
    $("theme-toggle").addEventListener("click", toggleTheme);
    render();
  }
  init();
})();
</script>
</body>
</html>
"""


# =============================================================================
# EXPORT: Excel, CSV, text report, terminal output
# =============================================================================

ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

COLUMN_WIDTHS = {
    "match_score": 11, "seniority": 14, "seniority_basis": 26,
    "best_resume": 24, "scam_label": 19, "title": 45, "company": 25,
    "location": 24, "job_url": 55, "matched_skills": 40, "missing_skills": 35,
    "scam_score": 10, "scam_flags": 35, "source": 12, "date_posted": 13, "salary": 18,
    "is_remote": 10, "finnish_requirement": 24, "relevance": 10, "language": 9,
    "emails": 22, "search_term": 22, "search_location": 18, "description": 70,
    "is_new": 8, "tracker_status": 14, "tracker_note": 32, "ghost_flags": 38,
    "first_seen": 12, "remote_track": 11, "distance_km": 11,
    "apply_score": 11, "quality_flags": 42,
}


def ordered_columns(df, labels):
    has = bool(labels)
    cols: list[str] = []
    if has:
        cols += ["match_score", "best_resume"]
    cols += ["apply_score", "is_new", "tracker_status", "tracker_note", "scam_label",
             "quality_flags", "ghost_flags", "title", "seniority", "company", "location",
             "job_url"]
    if has:
        cols += ["matched_skills", "missing_skills"] + [slug_col(l) for l in labels]
    cols += ["scam_score", "scam_flags", "source", "date_posted", "first_seen", "salary",
             "is_remote", "remote_track", "distance_km", "finnish_requirement",
             "seniority_basis", "relevance", "language",
             "emails", "search_term", "search_location", "description"]
    return [c for c in cols if c in df.columns]


def _clean_cell(v):
    if isinstance(v, str):
        return re.sub(r"\s+", " ", ILLEGAL_XLSX_CHARS.sub("", v)).strip()[:32000]
    return v


def _style_header_row(ws, row_idx: int, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(vertical="center")


def _write_sheet(writer, df_sheet, sheet_name):
    df_x = df_sheet.copy()
    for col in df_x.columns:
        df_x[col] = df_x[col].map(_clean_cell)
    df_x.to_excel(writer, index=False, sheet_name=sheet_name)
    ws = writer.sheets[sheet_name]
    headers = [c.value for c in ws[1]]
    for idx, name in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(idx)].width = COLUMN_WIDTHS.get(name, 16)
    _style_header_row(ws, 1, len(headers))
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    url_i = headers.index("job_url")
    label_i = headers.index("scam_label")
    red = PatternFill("solid", fgColor="F8CBAD")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = 18   # one line per job, never stretched
        url_cell = row[url_i]
        if url_cell.value:
            url_cell.hyperlink = str(url_cell.value)
            url_cell.style = "Hyperlink"
        label = row[label_i].value
        fill = red if label == "POTENTIALLY SCAM" else yellow if label == "SUSPICIOUS" else None
        for cell in row:
            cell.alignment = Alignment(wrap_text=False, vertical="center")
            if fill:
                cell.fill = fill


def _write_info_sheet(writer, info_rows, source_rows) -> None:
    """Human-readable summary of the run and per-source diagnostics."""
    ws = writer.book.create_sheet("search_info")
    ws["A1"] = "SEARCH RUN SUMMARY"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E78")
    row = 3
    for key, value in info_rows:
        a = ws.cell(row=row, column=1, value=str(key))
        a.font = Font(bold=True)
        a.alignment = Alignment(vertical="top")
        b = ws.cell(row=row, column=2, value=_clean_cell(value))
        b.alignment = Alignment(wrap_text=True, vertical="top")
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="SOURCE DIAGNOSTICS").font = Font(bold=True, size=12, color="1F4E78")
    row += 1
    headers = ["source", "jobs collected", "queries ok", "queries failed",
               "queries skipped", "seconds", "errors"]
    for col, head in enumerate(headers, 1):
        ws.cell(row=row, column=col, value=head)
    _style_header_row(ws, row, len(headers))
    ws.row_dimensions[row].height = 22
    row += 1
    if not source_rows:
        ws.cell(row=row, column=1, value="No source queries were recorded.")
        row += 1
    for src, jobs, ok, failed, skipped, seconds, errors in source_rows:
        values = [src, jobs, ok, failed, skipped, seconds, errors]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.alignment = Alignment(wrap_text=(col == len(values)), vertical="top")
        row += 1

    widths = {"A": 30, "B": 62, "C": 14, "D": 14, "E": 14, "F": 10, "G": 62}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A3"


def export(df, labels, stamp, info_rows=None, source_rows=None, output_dir=None,
           extra_sheets=None):
    out_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    cols = ordered_columns(df, labels)
    full = df[cols].copy()

    # Excel (formatted, clickable links) - jobs + best matches + run summary
    xlsx_path = out_dir / f"jobs_{stamp}.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        _write_sheet(writer, full, "jobs")
        if labels:
            _write_sheet(writer, full.head(TOP_N_EXCEL_SHEET), "top_matches")
        _write_info_sheet(writer, info_rows or [], source_rows or [])
        for sheet_name, sheet_df in (extra_sheets or []):
            if isinstance(sheet_df, pd.DataFrame):
                sheet_full = sheet_df[[c for c in cols if c in sheet_df.columns]].copy()
            else:
                sheet_full = full.head(0).copy()
            _write_sheet(writer, sheet_full, sheet_name)

    # Full CSV
    csv_full = full.copy()
    csv_full["description"] = csv_full["description"].str.slice(0, 20000)
    full_path = out_dir / f"jobs_full_{stamp}.csv"
    csv_full.to_csv(full_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_NONNUMERIC)

    # Slim shortlist CSV (easy to skim, upload to an LLM, or share)
    slim_cols = [c for c in ["match_score", "best_resume", "apply_score", "is_new",
                             "tracker_status", "tracker_note", "title", "seniority",
                             "company", "location", "source", "date_posted", "first_seen",
                             "job_url", "salary", "remote_track", "distance_km",
                             "finnish_requirement", "scam_label", "scam_flags",
                             "quality_flags", "ghost_flags", "relevance", "language",
                             "matched_skills", "missing_skills", "description"]
                 if c in full.columns]
    slim = full[slim_cols].copy()
    slim["description"] = slim["description"].str.slice(0, 2500)
    slim_path = out_dir / f"jobs_shortlist_{stamp}.csv"
    slim.to_csv(slim_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_NONNUMERIC)
    return xlsx_path, full_path, slim_path


def build_report(df, labels, top_n, meta_lines=None, loc=None):
    has = bool(labels)
    lines = ["=" * 78]
    shown = min(top_n, len(df))
    lines.append(f"TOP {shown} JOBS" + (" FOR YOUR RESUMES" if has else " (by keyword relevance)"))
    if meta_lines:
        lines.extend(meta_lines)
    lines.append("Ctrl+Click a link to open it in your browser.")
    lines.append("=" * 78)
    city = getattr(loc, "city", None) if loc is not None else None
    for i, r in enumerate(df.head(top_n).to_dict("records"), 1):
        score = f"{r['match_score']:.0f}/100" if has else f"relevance {r['relevance']}"
        lines.append(f"\n{i:>2}. [{score}] {r['title']}")
        lines.append(f"    {r['company']} | {r['location']} | {r['source']} | posted {r['date_posted']}")
        commute = []
        if r.get("remote_track") and r.get("remote_track") != "On-site":
            commute.append(f"Work mode: {r['remote_track']}")
        dist = r.get("distance_km")
        if dist is not None and pd.notna(dist):
            commute.append(f"~{float(dist):g} km" + (f" from {city}" if city else ""))
        if commute:
            lines.append("    " + " | ".join(commute))
        if r["seniority"] != "Not specified":
            lines.append(f"    Level: {r['seniority']} ({r['seniority_basis']})")
        if has:
            per = " | ".join(f"{l}: {r[slug_col(l)]:.0f}" for l in labels)
            lines.append(f"    Use CV: {r['best_resume']}   ({per})")
            if r["matched_skills"]:
                lines.append(f"    Matches: {r['matched_skills']}")
            if r["missing_skills"]:
                lines.append(f"    Gaps   : {r['missing_skills']}")
        apply_sc = r.get("apply_score")
        if apply_sc is not None and pd.notna(apply_sc):
            lines.append(f"    Worth your time: {float(apply_sc):.0f}/100")
        if r["finnish_requirement"]:
            lines.append(f"    Finnish: {r['finnish_requirement']}")
        if r["scam_label"]:
            lines.append(f"    !! {r['scam_label']}: {r['scam_flags']}")
        if r.get("ghost_flags"):
            lines.append(f"    !! Ghost-job signal: {r['ghost_flags']}")
        if r.get("quality_flags"):
            lines.append(f"    !! Quality note: {r['quality_flags']}")
        lines.append(f"    {r['job_url']}")

    if "remote_track" in df.columns:
        rem = df[df["remote_track"].isin(["Remote", "Hybrid"])]
        if len(rem):
            n_remote = int((rem["remote_track"] == "Remote").sum())
            lines.append("\n" + "=" * 78)
            lines.append(f"REMOTE-ELIGIBLE JOBS ({n_remote} remote, {len(rem) - n_remote} hybrid)")
            lines.append("=" * 78)
            for r in rem.to_dict("records"):
                sc = f"{r['match_score']:.0f}/100" if has else f"relevance {r['relevance']}"
                lines.append(f"\n[{r['remote_track']} | {sc}] {r['title']} - {r['company']}")
                lines.append(f"    {r['location']} | {r['source']} | posted {r['date_posted']}")
                lines.append(f"    {r['job_url']}")

    flagged = df[df["scam_label"] != ""]
    if len(flagged):
        lines.append("\n" + "=" * 78)
        lines.append(f"FLAGGED JOBS TO INVESTIGATE ({len(flagged)})")
        lines.append("=" * 78)
        for r in flagged.to_dict("records"):
            lines.append(f"\n[{r['scam_label']}] {r['title']} - {r['company']}")
            lines.append(f"    Why: {r['scam_flags']}")
            lines.append(f"    {r['job_url']}")

    if "quality_flags" in df.columns:
        quality = df[df["quality_flags"].fillna("") != ""]
        if len(quality):
            lines.append("\n" + "=" * 78)
            lines.append(f"QUALITY / COMPANY PLAUSIBILITY NOTES ({len(quality)})")
            lines.append("=" * 78)
            for r in quality.to_dict("records"):
                lines.append(f"\n{r['title']} - {r['company'] or '(no company)'}")
                lines.append(f"    Why: {r['quality_flags']}")
                lines.append(f"    {r['job_url']}")
    return "\n".join(lines)


# =============================================================================
# CLI / RUN SUMMARY
# =============================================================================

JOBSPY_SITE_CHOICES = {"indeed", "linkedin", "google", "glassdoor"}


def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="test_search.py",
        description=("Resume-driven job search across JobSpy sites, local job boards "
                     "and Wellfound."),
    )
    p.add_argument("--resume", action="append", metavar="PATH_OR_LABEL",
                   help="Resume file or label to use. Repeatable or comma-separated. "
                        "Skips the resume picker.")
    p.add_argument("--location", metavar="CITY_OR_COUNTRY",
                   help="City (e.g. 'Helsinki') or country (e.g. 'Switzerland'). Skips the location prompt.")
    p.add_argument("--terms", metavar="TERM1,TERM2",
                   help="Comma-separated search terms. Skips role confirmation.")
    p.add_argument("--sites", metavar="SITE1,SITE2",
                   help="JobSpy sites to use (indeed, linkedin, google, glassdoor). "
                        "Use 'none' to skip JobSpy, or 'all' for the defaults.")
    p.add_argument("--no-local", action="store_true", help="Skip local job-board connectors.")
    p.add_argument("--no-wellfound", action="store_true",
                   help="Skip Wellfound (wellfound.com) startup job pages.")
    p.add_argument("--results", type=int, default=RESULTS_PER_SEARCH, metavar="N",
                   help=f"Results wanted per term per source (default {RESULTS_PER_SEARCH}).")
    p.add_argument("--hours", type=int, default=HOURS_OLD, metavar="N",
                   help=f"Only jobs from the last N hours (default {HOURS_OLD}).")
    p.add_argument("--output-dir", default=str(OUTPUT_DIR), metavar="DIR",
                   help=f"Where reports are written (default {OUTPUT_DIR}).")
    lang = p.add_mutually_exclusive_group()
    lang.add_argument("--all-languages", action="store_true",
                      help="Keep postings in every language (default: resume language(s) + English).")
    lang.add_argument("--english-only", action="store_true", help="Keep English postings only.")
    p.add_argument("--tracker", metavar="PATH",
                   help=f"Tracker JSON path (default: <output-dir>/{TRACKER_FILENAME}).")
    p.add_argument("--no-tracker", action="store_true",
                   help="Do not read or update the persistent application tracker.")
    p.add_argument("--mark", action="append", metavar="STATUS:MATCH",
                   help="Update the tracker without searching: set saved/applied/interview/"
                        "rejected/clear on entries whose URL, title or company matches. Repeatable.")
    p.add_argument("--within", metavar="KM",
                   help="City targets only: widen the search to a commute ring of KM around the "
                        "city (e.g. --within 30 adds Espoo/Vantaa for Helsinki) and drop postings "
                        "known to be farther away (remote jobs are kept).")
    p.add_argument("--no-translate", action="store_true",
                   help="Do not auto-translate search terms or accept local-language postings "
                        "via the built-in SEARCH_GLOSSARY.")
    p.add_argument("--translations", metavar="PATH",
                   help="JSON file with extra search-term translations, e.g. "
                        "{\"registered nurse\": {\"fi\": \"sairaanhoitaja\"}}.")
    p.add_argument("--list-locations", nargs="?", const="", metavar="FILTER",
                   help="Show supported countries/cities (optionally for one country) and exit.")
    return p.parse_args(argv)


def parse_sites_arg(raw: str | None) -> list[str] | None:
    if raw is None:
        return None
    value = raw.strip().lower()
    if value in {"", "none", "off", "disabled"}:
        return []
    if value == "all":
        return list(ENABLED_JOBSPY_SITES)
    out: list[str] = []
    for part in re.split(r"[,;\s]+", value):
        if not part:
            continue
        if part in {"none", "off", "disabled"}:
            return []
        if part == "all":
            for site in ENABLED_JOBSPY_SITES:
                if site not in out:
                    out.append(site)
            continue
        if part not in JOBSPY_SITE_CHOICES:
            raise SystemExit(f"Unknown JobSpy site {part!r}. "
                             f"Choose from {', '.join(sorted(JOBSPY_SITE_CHOICES))}, or 'none'.")
        if part not in out:
            out.append(part)
    return out


def _flatten_resume_args(values: list[str] | None) -> list[str] | None:
    if not values:
        return None
    out: list[str] = []
    for value in values:
        out.extend(part.strip() for part in value.split(",") if part.strip())
    return out or None


def build_search_info(profile: Profile, terms: list[str], loc: LocationTarget,
                      sites: list[str], local_names: list[str], stats: list[dict],
                      raw_count: int, df, generated_at: str, target_languages=None,
                      translated_map=None, query_terms=None, translation_note: str = "",
                      wellfound_enabled: bool = True):
    allowed = allowed_languages(profile, target_languages=target_languages)
    if allowed is None:
        lang_text = "all languages"
    else:
        lang_text = ", ".join(sorted(allowed)) + (" (+ unknown)" if KEEP_UNKNOWN_LANGUAGE else "")
    if loc.kind != "city":
        scope_text = "nationwide"
    elif loc.within_km:
        scope_text = "city + commute ring"
    else:
        scope_text = "city only"
    info_rows = [
        ("Generated", generated_at),
        ("Resume(s) used", ", ".join(profile.resumes)),
        ("Resume language(s)", ", ".join(sorted(profile.languages)) or "unknown"),
        ("Language filter", lang_text),
        ("Location", f"{loc.display_ext} ({scope_text})"),
        ("Search terms", ", ".join(terms)),
    ]
    if query_terms and list(query_terms) != list(terms):
        info_rows.append(("Query terms (incl. translations)", ", ".join(query_terms)))
    if translated_map:
        info_rows.append(("Translated terms", format_term_translations(translated_map)))
    if translation_note:
        info_rows.append(("Term translation", translation_note))
    if loc.within_km:
        info_rows.append(("Commute ring", f"within {loc.within_km:g} km of {loc.city}; "
                                          f"{len(ring_place_names(loc))} known place names matched; "
                                          "remote jobs kept even outside the ring"))
    info_rows += [
        ("Inferred roles", ", ".join(profile.roles[:MAX_INFERRED_TERMS])),
        ("JobSpy sites planned", ", ".join(sites) or "none"),
        ("Local sources planned", ", ".join(local_names) or "none"),
        ("Wellfound planned", "enabled" if wellfound_enabled else "disabled"),
        ("Postings collected", raw_count),
        ("Postings after de-duplication / filters", len(df)),
        ("Potentially scam", int((df["scam_label"] == "POTENTIALLY SCAM").sum())),
        ("Suspicious", int((df["scam_label"] == "SUSPICIOUS").sum())),
    ]
    if "quality_flags" in df.columns:
        info_rows.append(("Company plausibility notes",
                          int((df["quality_flags"].fillna("") != "").sum())))
    if "remote_track" in df.columns:
        n_rem = int((df["remote_track"] == "Remote").sum())
        n_hyb = int((df["remote_track"] == "Hybrid").sum())
        info_rows.append(("Remote-eligible postings", f"{n_rem} remote, {n_hyb} hybrid"
                                                      + (" (see remote_jobs sheet)" if n_rem else "")))
    if "apply_score" in df.columns and len(df):
        vals = pd.to_numeric(df["apply_score"], errors="coerce").dropna()
        if len(vals):
            info_rows.append(("Worth-your-time score",
                              f"median {vals.median():.0f}/100; "
                              f"{int((vals >= 60).sum())} of {len(vals)} at 60+"))
    source_rows = []
    for source, g in summarize_stats(stats).items():
        succeeded = g["attempts"] - g["failed"] - g["skipped"]
        source_rows.append((source, g["jobs"], succeeded, g["failed"], g["skipped"],
                            round(g["seconds"], 1), "; ".join(g["errors"])))
    return info_rows, source_rows


# =============================================================================
# MAIN
# =============================================================================

def main(argv=None):
    global HOURS_OLD, RESULTS_PER_SEARCH, OUTPUT_DIR, ALLOWED_LANGUAGES
    args = parse_args(argv)

    if args.list_locations is not None:
        print_catalogue(args.list_locations or None)
        return
    if args.results < 1:
        raise SystemExit("--results must be at least 1.")
    if args.hours < 1:
        raise SystemExit("--hours must be at least 1.")
    within_km = parse_within_arg(args.within) if args.within is not None else None
    HOURS_OLD = args.hours
    RESULTS_PER_SEARCH = args.results
    OUTPUT_DIR = Path(args.output_dir).expanduser().resolve()
    tracker_path = tracker_path_for(OUTPUT_DIR, args.tracker)
    tracker_on = not args.no_tracker
    translate_on = bool(TRANSLATE_SEARCH_TERMS) and not args.no_translate

    # Tracker shortcut: --mark STATUS:MATCH updates saved statuses and exits (no search).
    if args.mark:
        if not tracker_path.is_file():
            raise SystemExit(f"No tracker file yet at {tracker_path} - run a search first.")
        tracker = load_tracker(tracker_path)
        changed = []
        for spec in args.mark:
            found = mark_tracker(tracker, spec)
            if not found:
                print(f"No tracker entries matched {spec!r}.")
            changed.extend(found)
        if changed:
            save_tracker(tracker_path, tracker)
            print(f"Updated {len(changed)} tracker entr{'y' if len(changed) == 1 else 'ies'} "
                  f"in {tracker_path}:")
            for _key, old, new, label in changed:
                print(f"  {label}: {old or '-'} -> {new or 'cleared'}")
            return None
        return 1

    if args.all_languages:
        ALLOWED_LANGUAGES = set()
    elif args.english_only:
        ALLOWED_LANGUAGES = {"en"}
    else:
        ALLOWED_LANGUAGES = DEFAULT_ALLOWED_LANGUAGES

    # Optional user glossary (validated before any prompts / scraping)
    custom_glossary = load_translations_file(args.translations) if args.translations else None
    glossary = (merge_glossaries(custom_glossary, builtin_glossary())
                if custom_glossary else builtin_glossary())

    # 1. Resume(s) first, so problems show up before the long scrape
    resumes = choose_resumes(_flatten_resume_args(args.resume))
    labels = list(resumes)

    # 2. Analyse resume(s), confirm search terms, ask for location
    profile = analyze_resumes(resumes)
    print_profile_summary(profile)
    base_terms = choose_search_terms(profile, args.terms)
    loc = choose_location(args.location)
    if within_km is not None:
        if loc.kind != "city" or not loc.city:
            raise SystemExit("--within KM needs a city location (e.g. --location Helsinki "
                             "--within 30); country searches are already nationwide.")
        loc.within_km = within_km

    # 2b. Multilingual terms: local-language translations for the target country
    target_langs = target_languages_for(loc) if translate_on else []
    if target_langs:
        query_terms, translated_map = expand_search_terms(base_terms, target_langs,
                                                          glossary=glossary)
    else:
        query_terms, translated_map = list(base_terms), {}
    if translated_map:
        log.info("Translated search terms (%s): %s", ", ".join(target_langs),
                 format_term_translations(translated_map))

    # 3. Plan sources for this location
    sites_override = parse_sites_arg(args.sites)
    jobspy_sites = jobspy_sites_for(loc, sites_override)
    if sites_override:
        dropped = [s for s in sites_override if s not in jobspy_sites]
        if dropped:
            log.warning("Not available for %s with JobSpy: %s", loc.country_name, ", ".join(dropped))
    local_connectors = [] if args.no_local else LOCAL_CONNECTORS.get(loc.country_key, [])
    local_names = [name for name, _fn in local_connectors]
    wellfound_on = not args.no_wellfound
    if not jobspy_sites and not local_connectors and not wellfound_on:
        log.error("No job sources are available for %s with the current settings.", loc.display)
        return 1
    n_searches = len(query_terms) * len(jobspy_sites)
    if loc.within_km:
        log.info("Commute ring: within %g km of %s (ring place names also match local boards)",
                 loc.within_km, loc.city)
    log.info("Target: %s | terms: %s", loc.display_ext, ", ".join(query_terms))
    log.info("Sources: JobSpy=%s (%d searches) | local=%s | Wellfound=%s",
             ", ".join(jobspy_sites) or "none", n_searches,
             ", ".join(local_names) or "none", "on" if wellfound_on else "off")
    log.info("Press Ctrl+C at any time to stop and keep what was collected.")

    # 4. Collect
    records: list[dict] = []
    stats: list[dict] = []
    try:
        collect_jobspy(records, stats, query_terms, loc, RESULTS_PER_SEARCH, jobspy_sites)
        collect_local(records, stats, query_terms, loc, RESULTS_PER_SEARCH, local_connectors)
        if wellfound_on:
            collect_wellfound(records, stats, query_terms, loc, RESULTS_PER_SEARCH)
    except KeyboardInterrupt:
        log.warning("Interrupted - processing what was collected so far.")
    log_collection_summary(stats)

    if not records:
        log.error("Nothing was collected. Check your internet connection or try other "
                  "sites/terms, or check the source diagnostics above.")
        return 1

    # 5. Clean, score, match
    relevance_patterns = build_relevance_patterns(profile, base_terms,
                                                  target_languages=target_langs,
                                                  glossary=glossary)
    df = postprocess(records, profile, relevance_patterns, target_languages=target_langs)
    if df.empty:
        log.error("Everything was filtered out. Try --all-languages, fewer terms, "
                  "a broader location, or edit the filter settings at the top of the file.")
        return 1
    df = apply_commute_filter(df, loc)
    if df.empty:
        log.error("No postings left inside the %g km commute ring around %s. "
                  "Try a larger --within or a different location.", loc.within_km, loc.city)
        return 1
    df = add_resume_matching(df, profile)

    # 5b. Persistent tracker + ghost-job signals
    now = datetime.now()
    tracker = load_tracker(tracker_path) if tracker_on else _new_tracker()
    df, tracker_summary = add_tracker_and_ghost_signals(df, tracker, now, track=tracker_on)
    if tracker_on:
        save_tracker(tracker_path, tracker)
    # 5c. "Worth your time" apply score (match + freshness + richness + trust)
    df = add_apply_scores(df, now)

    # 6. Export
    stamp = now.strftime("%Y%m%d_%H%M%S")
    info_rows, source_rows = build_search_info(
        profile, base_terms, loc, jobspy_sites, local_names, stats, len(records), df,
        generated_at=now.strftime("%Y-%m-%d %H:%M:%S"),
        target_languages=target_langs, translated_map=translated_map,
        query_terms=query_terms,
        translation_note=("" if translate_on else "off (--no-translate)"),
        wellfound_enabled=wellfound_on,
    )
    dashboard_path = OUTPUT_DIR / f"jobs_dashboard_{stamp}.html"
    info_rows.append(("Dashboard", str(dashboard_path)))
    if tracker_on:
        state_text = ("first tracked run - %d entries recorded" % tracker_summary["entries"]
                      if not tracker_summary["had_prior"] else
                      f"{tracker_summary['returning']} seen before, {tracker_summary['new']} new this run")
        info_rows += [
            ("Tracker file", str(tracker_path)),
            ("Tracker state", state_text),
            ("Ghost-job signals", f"{tracker_summary['repost_flagged']} likely repost(s), "
                                  f"{tracker_summary['cloned_flagged']} cloned-ad flag(s)"),
        ]
    else:
        info_rows.append(("Ghost-job signals", f"{tracker_summary['cloned_flagged']} cloned-ad "
                                               "flag(s) (tracker off)"))

    scope_label = ("nationwide" if loc.kind != "city"
                   else "city + commute ring" if loc.within_km else "city only")
    meta_lines = [
        f"Resume(s): {', '.join(labels)}",
        f"Location : {loc.display_ext} ({scope_label})",
        f"Terms    : {', '.join(base_terms)}",
    ]
    if translated_map:
        meta_lines.append(f"Translated: {format_term_translations(translated_map)}")
    if loc.within_km:
        meta_lines.append(f"Commute  : within {loc.within_km:g} km of {loc.city} (remote jobs kept)")
    extra_sheets = []
    if tracker_on and tracker_summary.get("had_prior") and "is_new" in df.columns:
        extra_sheets.append(("new_since_last_run", df[df["is_new"] == "NEW"]))
    if "remote_track" in df.columns:
        remote_df = df[df["remote_track"] == "Remote"]
        if len(remote_df):
            extra_sheets.append(("remote_jobs", remote_df))
    xlsx_path, full_path, slim_path = export(df, labels, stamp, info_rows, source_rows,
                                             OUTPUT_DIR, extra_sheets=extra_sheets)
    dashboard_path = write_dashboard(
        df, labels, stamp, OUTPUT_DIR,
        tracker if tracker_on else _new_tracker(), tracker_path,
        meta_lines=meta_lines, tracker_enabled=tracker_on,
    )
    report = build_report(df, labels, TOP_N_TERMINAL, meta_lines=meta_lines, loc=loc)
    report_path = OUTPUT_DIR / f"top_matches_{stamp}.txt"
    report_path.write_text(report, encoding="utf-8")
    print("\n" + report)

    print("\n" + "=" * 78)
    print(f"Jobs kept          : {len(df)} (from {len(records)} raw postings)")
    print(f"POTENTIALLY SCAM   : {(df['scam_label'] == 'POTENTIALLY SCAM').sum()}")
    print(f"SUSPICIOUS         : {(df['scam_label'] == 'SUSPICIOUS').sum()}")
    ghost_count = int((df["ghost_flags"].fillna("") != "").sum()) if "ghost_flags" in df.columns else 0
    if ghost_count:
        print(f"Ghost-job signals  : {ghost_count}")
    if "remote_track" in df.columns:
        n_rem = int((df["remote_track"] == "Remote").sum())
        n_hyb = int((df["remote_track"] == "Hybrid").sum())
        if n_rem or n_hyb:
            print(f"Remote / hybrid    : {n_rem} remote, {n_hyb} hybrid")
    if "apply_score" in df.columns:
        print(f"Apply-ready (60+)  : {int((df['apply_score'] >= 60).sum())} of {len(df)}")
    if tracker_on:
        note = ("first tracked run" if not tracker_summary["had_prior"]
                else f"{tracker_summary['new']} new, {tracker_summary['returning']} seen before")
        print(f"Tracker            : {tracker_path} ({note})")
    print("By level:")
    print(df["seniority"].value_counts().to_string())
    print("By source:")
    print(df["source"].value_counts().to_string())
    grouped = summarize_stats(stats)
    if grouped:
        print("Collection by source:")
        for source, g in grouped.items():
            print(f"  {source:<28} {stats_detail_line(g)}")
    print(f"\nExcel (open this) : {xlsx_path}")
    print(f"Dashboard (HTML)  : {dashboard_path}")
    print(f"Text report       : {report_path}")
    print(f"Full CSV          : {full_path}")
    print(f"Shortlist CSV     : {slim_path}")
    print("=" * 78)
    return None


if __name__ == "__main__":
    raise SystemExit(main() or 0)
