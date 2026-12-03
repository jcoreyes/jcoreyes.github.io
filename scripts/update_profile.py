"""Use the public Word CV to update the website, build the PDF, or prepare LinkedIn copy."""

import argparse
from html import escape
from pathlib import Path
import shutil
import subprocess
import tempfile
from urllib.parse import urlsplit

from docx import Document
from docx.text.hyperlink import Hyperlink

ROOT = Path(__file__).resolve().parents[1]
CV = ROOT / "data" / "Academic_CV_John_Co_Reyes.docx"
HOME = ROOT / "index.html"
LINKEDIN = ROOT / "data" / "LinkedIn_Profile.txt"


def section(paragraphs, title):
    start = next(i for i, p in enumerate(paragraphs) if p.text == title)
    end = next(i for i in range(start + 1, len(paragraphs))
               if paragraphs[i].style.name == "CV Section")
    return paragraphs[start + 1:end]


def html_paragraph(paragraph):
    pieces = []
    for item in paragraph.iter_inner_content():
        label = escape(item.text)
        if isinstance(item, Hyperlink):
            target = urlsplit(item.url)
            if target.scheme not in ("http", "https"):
                raise ValueError(f"Expected a public web link for {item.text!r}")
            href = item.url
            if target.netloc == "jcoreyes.github.io":
                href = target.geturl().split(target.netloc, 1)[1].lstrip("/") or "index.html"
            label = f'<a href="{escape(href, quote=True)}">{label}</a>'
        pieces.append(label)
    return "<p>" + "".join(pieces) + "</p>"


def replace_region(source, name, lines):
    indent = " " * 8
    opening, closing = f"<!-- cv-{name} -->", f"<!-- /cv-{name} -->"
    if source.count(opening) != 1 or source.count(closing) != 1:
        raise ValueError(f"Missing or duplicate {name} markers in {HOME.name}")
    before, remainder = source.split(opening)
    _, after = remainder.split(closing)
    return before + opening + "\n" + "".join(indent + line + "\n" for line in lines) + indent + closing + after


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true", help="check the homepage against the Word master")
    mode.add_argument("--linkedin", action="store_true", help="print text for the LinkedIn profile editor")
    args = parser.parse_args()
    paragraphs = Document(CV).paragraphs
    bio = section(paragraphs, "RESEARCH PROFILE")
    experience = section(paragraphs, "RESEARCH EXPERIENCE")

    headline = next(p.text for p in paragraphs if p.style.name == "CV Subtitle")
    fields = ["HEADLINE", " ".join(headline.split()), "", "ABOUT",
              "\n\n".join(p.text for p in bio), "", "EXPERIENCE"]
    for p in experience:
        if p.style.name == "CV Role":
            fields.append("")
        fields.append(p.text.replace("  ", " "))
    linkedin = "\n".join(fields) + "\n"
    if args.linkedin:
        print(linkedin, end="")
        return

    job = experience[0]
    employer, rest = job.text.split("·", 1)
    title, _ = rest.split("|", 1)
    employer = employer.strip()
    company_link = next((h.url for h in job.hyperlinks if h.text == employer), None)
    company = escape(employer)
    if company_link:
        company = f'<a href="{escape(company_link, quote=True)}">{company}</a>'
    role = f'<p class="role">{escape(title.strip())} at {company}</p>'
    source = HOME.read_text(encoding="utf-8")
    updated = replace_region(source, "role", [role])
    updated = replace_region(updated, "bio", [html_paragraph(p) for p in bio])
    if args.check:
        if source != updated:
            raise SystemExit("The homepage differs from the Word CV. Run scripts/update_profile.py.")
        if not LINKEDIN.exists() or LINKEDIN.read_text(encoding="utf-8") != linkedin:
            raise SystemExit("The LinkedIn copy differs from the Word CV. Run scripts/update_profile.py.")
        print("The homepage role, research profile, and LinkedIn copy match the Word CV.")
        return

    with tempfile.TemporaryDirectory() as folder:
        work = Path(folder)
        subprocess.run(["soffice", "-env:UserInstallation=" + (work / "office").as_uri(),
                        "--headless", "--convert-to", "pdf", "--outdir", str(work), str(CV)], check=True)
        rendered = work / CV.with_suffix(".pdf").name
        if not rendered.is_file():
            raise SystemExit("LibreOffice did not produce the public PDF.")
        shutil.copyfile(rendered, CV.with_suffix(".pdf"))
    if updated != source:
        HOME.write_text(updated, encoding="utf-8")
    LINKEDIN.write_text(linkedin, encoding="utf-8")


if __name__ == "__main__":
    main()
