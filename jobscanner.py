# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5", "python-docx>=1.1"]
# ///
"""Email a digest of new Canadian internships and new-grad tech roles.

  uv run jobscanner.py            fetch, email new roles, remember them
  uv run jobscanner.py --dry-run  write preview.html; send and remember nothing

GitHub Actions runs this twice a day (.github/workflows/digest.yml). Environment variables:
  JOBSCANNER_EMAIL     Gmail address to send from and to
  GMAIL_APP_PASSWORD   app password for that address
  RESUME_TEXT          optional resume text, used when there is no resume file here
"""
import argparse
import html
import json
import os
import re
import smtplib
import ssl
import sys
import time
import tomllib
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import parse_qsl, quote, urlencode, urlsplit, urlunsplit

ROOT = Path(__file__).resolve().parent
SEEN_FILE = ROOT / "seen.json"
JOBS_PER_EMAIL = 80  # Gmail clips messages over about 100 KB

SIMPLIFY = {
    "Internship": "https://raw.githubusercontent.com/SimplifyJobs/Summer2027-Internships/dev/.github/scripts/listings.json",
    "New grad": "https://raw.githubusercontent.com/SimplifyJobs/New-Grad-Positions/dev/.github/scripts/listings.json",
}

CANADA = re.compile(
    r"\b(canada|canadian|ontario|british columbia|alberta|manitoba|saskatchewan|nova scotia|"
    r"new brunswick|newfoundland|qu[eé]bec|toronto|vancouver|montr[eé]al|ottawa|kanata|waterloo|"
    r"kitchener|mississauga|markham|burnaby|calgary|edmonton|winnipeg|regina|saskatoon|halifax)\b", re.I)
PROVINCE = re.compile(r",\s*(ON|BC|QC|AB|MB|SK|NS|NB|NL|PE|PEI)\b")
# Waterloo, IA; Vancouver, WA; Ontario, CA
US_STATE = re.compile(
    r",\s*(A[LKZR]|C[AOT]|D[CE]|FL|GA|HI|I[DLNA]|K[SY]|LA|M[EDAINSOT]|N[EVHJMYCD]|O[HKR]|PA|RI|"
    r"S[CD]|T[NX]|UT|V[TA]|W[AVIY]|Washington|California|Iowa|USA|United States)\b")
INTERN = re.compile(r"\b(intern|interns|internship|co-?op|stage|stagiaire|student)\b", re.I)
EARLY = re.compile(r"\b(new[- ]?grad(uate)?|graduate|graduation|junior|jr|entry[- ]level|"
                   r"early[- ](career|talent)|university|campus)\b", re.I)
SENIOR = re.compile(r"\b(senior|sr|staff|principal|lead|manager|director|intermediate|head|vp)\b", re.I)
TECH = re.compile(r"\b(software|developer|engineer|engineering|data|machine learning|ml|ai|security|"
                  r"cybersecurity|cloud|devops|sre|web|mobile|ios|android|firmware|embedded|research|"
                  r"quant|quantitative|product|qa|it|technology|technical|programmer|d[ée]veloppeur)\b", re.I)
SOFTWAREISH = re.compile(r"\b(software|firmware|embedded|developer|programmer)\b", re.I)
PROFILE_LINK = re.compile(r"https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[\w%\-]+", re.I)

# Skills looked for in the resume, then in each posting.
SKILLS = """Python Java JavaScript TypeScript C++ C# Golang Rust Kotlin Swift Scala Ruby PHP MATLAB SQL
PostgreSQL MySQL MongoDB Redis SQLite React Angular Vue Svelte Next.js Node.js Express Django Flask
FastAPI Spring .NET Rails HTML CSS Tailwind GraphQL REST AWS Azure GCP Docker Kubernetes Terraform
Linux Bash Git Jenkins Kafka Spark Hadoop Airflow Snowflake dbt Pandas NumPy PyTorch TensorFlow
Keras OpenCV NLP LLM Tableau Figma Selenium Jest Unity OpenGL CUDA Verilog ROS Android iOS
Excel""".split() + ["Power BI", "scikit-learn", "machine learning", "deep learning",
                    "computer vision", "data structures", "distributed systems", "CI/CD"]


@dataclass
class Job:
    company: str
    title: str
    url: str
    locations: list[str]
    kind: str
    posted: float = 0
    terms: str = ""
    deadline: str = ""
    description: str = ""
    skills: list[str] = field(default_factory=list)
    interests: list[str] = field(default_factory=list)

    @property
    def key(self) -> str:
        return job_key(self.url)

    @property
    def strong(self) -> bool:
        return bool(self.interests) or len(self.skills) >= 3


def job_key(url: str) -> str:
    """Identity of a posting, so the same job from two sources matches."""
    p = urlsplit(url)
    query = parse_qsl(p.query)
    gh_id = dict(query).get("gh_jid")
    if not gh_id and "greenhouse.io" in p.netloc:
        m = re.search(r"/jobs/(\d+)", p.path)
        gh_id = m and m[1]
    if gh_id:
        return f"greenhouse:{gh_id}"
    noise = re.compile(r"^(utm_.*|ref|source|src|nl|fr|gh_src|lever-source)$", re.I)
    query = [(k, v) for k, v in query if not noise.match(k)]
    path = re.sub(r"/(apply|application)/?$", "", p.path).rstrip("/")
    return urlunsplit(("", p.netloc.lower(), path, urlencode(query), "")).lstrip("/")


def in_canada(location: str) -> bool:
    if re.search(r"\bcanada\b", location, re.I):
        return True
    if PROVINCE.search(location):
        return True
    return bool(CANADA.search(location)) and not US_STATE.search(location)


def fetch(url: str, tries: int = 3, timeout: int = 40) -> bytes:
    for attempt in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; job-digest)"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except Exception:
            if attempt == tries - 1:
                raise
            time.sleep(5 * (attempt + 1))  # also covers Wi-Fi reconnecting after wake


def strip_html(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html.unescape(html.unescape(s or "")))).strip()


def iso(s: str | None) -> float:
    try:
        return datetime.fromisoformat((s or "").replace("Z", "+00:00")).timestamp()
    except ValueError:
        return 0


# ---------- sources ----------

def from_simplify(kind: str, url: str) -> list[Job]:
    jobs = []
    for x in json.loads(fetch(url)):
        locations = [l for l in x["locations"] if in_canada(l)]
        if not (x["active"] and x.get("is_visible", True) and locations):
            continue
        if x.get("category") == "Hardware" and not SOFTWAREISH.search(x["title"]):
            continue
        terms = ", ".join(t for t in x.get("terms") or [] if t != "N/A")
        jobs.append(Job(x["company_name"], x["title"], x["url"], locations, kind, x["date_posted"], terms))
    return jobs


def from_board(system: str, slug: str) -> list[Job]:
    jobs = []
    if system == "greenhouse":
        base = f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs?content=true"
        for j in json.loads(fetch(base))["jobs"]:
            jobs.append(Job(j.get("company_name") or slug.title(), j["title"], j["absolute_url"],
                            [(j.get("location") or {}).get("name") or ""], "",
                            iso(j.get("first_published")), deadline=(j.get("application_deadline") or "")[:10],
                            description=strip_html(j.get("content"))))
    elif system == "lever":
        for j in json.loads(fetch(f"https://api.lever.co/v0/postings/{slug}?mode=json")):
            c = j.get("categories") or {}
            text = " ".join([j.get("descriptionPlain") or ""] + [l.get("content", "") for l in j.get("lists") or []])
            jobs.append(Job(slug.title(), j["text"], j["hostedUrl"],
                            c.get("allLocations") or [c.get("location") or ""], "",
                            (j.get("createdAt") or 0) / 1000, description=strip_html(text)))
    elif system == "ashby":
        for j in json.loads(fetch(f"https://api.ashbyhq.com/posting-api/job-board/{slug}"))["jobs"]:
            if not j.get("isListed", True):
                continue
            country = ((j.get("address") or {}).get("postalAddress") or {}).get("addressCountry") or ""
            first = j.get("location") or ""
            if country and country.lower() not in first.lower():
                first = f"{first}, {country}"
            jobs.append(Job(slug.title(), j["title"], j["jobUrl"],
                            [first] + [s["location"] for s in j.get("secondaryLocations") or []], "",
                            iso(j.get("publishedAt")), description=j.get("descriptionPlain") or ""))
    else:
        raise ValueError(f"unknown board system {system!r}")

    kept = []
    for job in jobs:
        job.locations = [l for l in job.locations if in_canada(l)]
        is_intern = INTERN.search(job.title)
        if job.locations and TECH.search(job.title) and (is_intern or EARLY.search(job.title)):
            job.kind = "Internship" if is_intern else "New grad"
            kept.append(job)
    return kept


def collect(boards: dict[str, list[str]]) -> tuple[list[Job], list[str], int]:
    tasks = [(f"Simplify {k}", from_simplify, (k, u)) for k, u in SIMPLIFY.items()]
    tasks += [(f"{system}/{slug}", from_board, (system, slug)) for system, slugs in boards.items() for slug in slugs]
    jobs, failed = [], []
    with ThreadPoolExecutor(10) as pool:
        futures = [(name, pool.submit(fn, *args)) for name, fn, args in tasks]
        for name, future in futures:
            try:
                jobs += future.result()
            except Exception as e:
                failed.append(f"{name} ({type(e).__name__}: {e})")
    return jobs, failed, len(tasks)


def add_description(job: Job) -> None:
    """Simplify has no descriptions; most career sites publish one in page metadata."""
    if job.description:
        return
    try:
        page = fetch(job.url, tries=1, timeout=15).decode("utf-8", "replace")
    except Exception:
        return  # ranking falls back to the title
    parts = re.findall(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', page, re.S | re.I)
    parts += re.findall(r'<meta[^>]+(?:og:)?description["\'][^>]*content="([^"]*)"', page, re.I)
    job.description = strip_html(" ".join(parts))


# ---------- matching ----------

def has_term(term: str, text: str) -> bool:
    return bool(re.search(rf"(?<![\w+#.]){re.escape(term)}(?![\w+#])", text, re.I))


def read_resume() -> str:
    for path in sorted(ROOT.glob("resume.*")):
        suffix = path.suffix.lower()
        if suffix == ".pdf":
            from pypdf import PdfReader
            return "\n".join(p.extract_text() or "" for p in PdfReader(path).pages)
        if suffix == ".docx":
            from docx import Document
            doc = Document(path)
            cells = [c.text for t in doc.tables for r in t.rows for c in r.cells]
            return "\n".join([p.text for p in doc.paragraphs] + cells)
        if suffix in (".txt", ".md"):
            return path.read_text()
    return os.environ.get("RESUME_TEXT", "")


def wanted(job: Job, exclude: list[str]) -> bool:
    if any(has_term(term, job.title) for term in exclude):
        return False
    return not SENIOR.search(job.title) or bool(INTERN.search(job.title) or EARLY.search(job.title))


def rank(jobs: list[Job], skills: list[str], interests: list[str]) -> list[Job]:
    for job in jobs:
        job.interests = [i for i in interests if has_term(i, job.title)]
        job.skills = [s for s in skills if has_term(s, f"{job.title} {job.description}")]
    return sorted(jobs, key=lambda j: (-(3 * len(j.interests) + len(j.skills)), -j.posted))


# ---------- email ----------

def linkedin_links(job: Job) -> list[tuple[str, str]]:
    named = list(dict.fromkeys(PROFILE_LINK.findall(job.description)))[:2]
    people = "https://www.linkedin.com/search/results/people/?keywords="
    recruiter = "university recruiter" if job.kind == "Internship" else "technical recruiter"
    return [("Profile linked in posting", u) for u in named] + [
        ("Find recruiters", people + quote(f"{job.company} {recruiter} Canada")),
        ("Find hiring managers", people + quote(f"{job.company} engineering manager Canada")),
    ]


def link(label: str, url: str, style: str = "color:#0a58ca") -> str:
    if urlsplit(url).scheme not in ("http", "https"):
        return html.escape(label)
    return f'<a href="{html.escape(url, quote=True)}" style="{style}">{html.escape(label)}</a>'


def render_job(job: Job) -> str:
    places = ", ".join(job.locations[:3]) + (f" +{len(job.locations) - 3} more" if len(job.locations) > 3 else "")
    facts = [places, job.terms, f"posted {datetime.fromtimestamp(job.posted):%b %-d}" if job.posted else "",
             f"apply by {job.deadline}" if job.deadline else ""]
    matches = job.interests + [s for s in job.skills if s not in job.interests]
    button = "background:#0a58ca;color:#fff;padding:5px 12px;border-radius:4px;text-decoration:none"
    people = " &middot; ".join(link(label, url) for label, url in linkedin_links(job))
    return f"""<div style="border-bottom:1px solid #ddd;padding:12px 0">
<div style="font-size:16px"><b>{html.escape(job.company)}</b>: {html.escape(job.title)}</div>
<div style="color:#555;margin:3px 0">{html.escape(" | ".join(f for f in facts if f))}</div>
{f'<div style="color:#555;margin:3px 0">Matches: {html.escape(", ".join(matches[:10]))}</div>' if matches else ""}
<div style="margin-top:8px">{link("Apply", job.url, button)} &nbsp; LinkedIn: {people}</div></div>"""


def render(jobs: list[Job], notes: list[str]) -> str:
    out = ['<div style="font-family:Arial,sans-serif;font-size:14px;max-width:700px;color:#222">']
    if not jobs:
        out.append("<p>No new roles since the last digest.</p>")
    for heading, strong in (("Best matches", True), ("Other new roles", False)):
        for kind in ("Internship", "New grad"):
            group = [j for j in jobs if j.strong == strong and j.kind == kind]
            if group:
                out.append(f"<h2 style='margin:24px 0 4px'>{heading}: {kind.lower()} ({len(group)})</h2>")
                out += map(render_job, group)
    out += [f'<p style="color:#777;font-size:12px">{html.escape(n)}</p>' for n in notes]
    return "\n".join(out) + "</div>"


def send(messages: list[tuple[str, str]]) -> None:
    address = os.environ.get("JOBSCANNER_EMAIL", "").strip()
    password = re.sub(r"\s", "", os.environ.get("GMAIL_APP_PASSWORD", ""))
    if not (address and password):
        sys.exit("JOBSCANNER_EMAIL and GMAIL_APP_PASSWORD must both be set (as repository secrets on GitHub).")
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ssl.create_default_context(), timeout=60) as smtp:
        smtp.login(address, password)
        for subject, body in messages:
            msg = EmailMessage()
            msg["From"] = msg["To"] = address
            msg["Subject"] = subject
            msg.set_content("This digest is HTML. Open it in a client that displays HTML email.")
            msg.add_alternative(body, subtype="html")
            smtp.send_message(msg)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true", help="write preview.html instead of emailing")
    args = parser.parse_args()
    config = tomllib.loads((ROOT / "config.toml").read_text())

    resume = read_resume()
    skills = [s for s in SKILLS if has_term(s, resume)]
    skills = list(dict.fromkeys(skills + config["extra_skills"]))

    found, failed, source_count = collect(config["boards"])
    first_run = not SEEN_FILE.exists()
    seen = {} if first_run else json.loads(SEEN_FILE.read_text())
    cutoff = time.time() - config["first_run_days"] * 86400 if first_run else 0

    new, keys, lookalikes = [], set(), set()
    for job in found:
        # The same opening can appear under two URLs; show it once.
        lookalike = (job.company.lower(), job.title.lower(), tuple(sorted(job.locations)))
        if job.key in seen or job.key in keys or lookalike in lookalikes:
            continue
        if job.posted >= cutoff and wanted(job, config["exclude_titles"]):
            keys.add(job.key)
            lookalikes.add(lookalike)
            new.append(job)

    with ThreadPoolExecutor(10) as pool:
        list(pool.map(add_description, new))
    new = rank(new, skills, config["interests"])

    notes = [f"Checked {source_count - len(failed)} of {source_count} sources."]
    if failed:
        notes.append("Could not read: " + "; ".join(failed))
    if not resume:
        notes.append("No resume found, so ranking uses only the interests in config.toml. "
                     "Add your resume text as the RESUME_TEXT secret.")
    if first_run:
        notes.append(f"First digest: covers the last {config['first_run_days']} days. Later ones list only new roles.")

    now = datetime.now()
    part = "Morning" if now.hour < 12 else "Evening"
    count = f"{len(new)} new role{'' if len(new) == 1 else 's'}" if new else "no new roles"
    subject = f"{part} job digest: {count} in Canada ({now:%b %-d})"

    print(f"{now:%Y-%m-%d %H:%M} {subject}; {sum(j.strong for j in new)} best matches; "
          f"{sum(len(j.description) > 300 for j in new)} with descriptions; "
          f"{len(skills)} skills; failed: {failed or 'none'}")
    if args.dry_run:
        (ROOT / "preview.html").write_text(f"<!DOCTYPE html><meta charset=utf-8><title>{html.escape(subject)}</title>{render(new, notes)}")
        print("Wrote preview.html. Nothing sent.")
        return
    # Best matches first, so a long digest leads with them.
    ordered = sorted(new, key=lambda j: not j.strong)
    parts = [ordered[i:i + JOBS_PER_EMAIL] for i in range(0, len(ordered), JOBS_PER_EMAIL)] or [[]]
    send([(subject + (f", part {n} of {len(parts)}" if len(parts) > 1 else ""), render(p, notes))
          for n, p in enumerate(parts, 1)])
    # Saved only after a successful send, so a failed email is retried next time.
    stamp = now.isoformat(timespec="seconds")
    seen.update({job.key: stamp for job in found if job.key not in seen})
    tmp = SEEN_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(seen, indent=0))
    tmp.replace(SEEN_FILE)


if __name__ == "__main__":
    main()
