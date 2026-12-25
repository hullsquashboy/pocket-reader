#!/usr/bin/env python3
r"""
jw_study_to_docx.py  -  the engine behind Meeting Workbook & Watchtower Builder
----------------------------------------------------------------------
Scrape a Watchtower Study article - or a week of the Life and Ministry
Meeting Workbook - from jw.org and save it as a Word (.docx) file laid out
like your own documents. The kind of page is recognised automatically.

Meeting Workbook weeks get: the blue date bar with the Bible reading linked,
the KH Attendants / AV Video / Platform / Microphones lines, the coloured
section bars, each part in bold with a red " -", scriptures, songs, th, lmd
and wcg references linked to your own files, the pictures, and the video
questions indented.

Watchtower Study articles get:

  * Bold title line  "DECEMBER 7-13, 2026 - Article Title"
  * Song lines with the song number linked to the local song file
  * Theme scripture (italic quote, book name written out in capitals)
  * "BOX" link that jumps to the review box, and a FOCUS section
  * Study questions in green, each bookmarked as par_N
  * Numbered paragraphs, one blank line after each
  * Pictures: description line, the picture full width, caption line
  * Scriptures written out in full ("2 Tim. 3:1, 2" -> "2Timothy 3:1, 2")
    with every verse linked to  <BIBLE_DIR>\<Book>.htm#chpt_<chapter>_<verse>
  * Page colour #EEECE1 (change PAGE_COLOUR below)
  * Footnote letters linked to bookmarks a, b, c ... at the end
  * The review box ("HOW WOULD YOU ANSWER?") shaded and bordered, each
    question ending " - par N" linked to its section, plus a "Return" link

Normally you use it through the Meeting Workbook & Watchtower Builder window. It also
works from Command Prompt:
  py jw_study_to_docx.py <article URL>
  py jw_study_to_docx.py <issue URL>              (every study article in the issue)
  py jw_study_to_docx.py --html saved_page.html   (a page you saved yourself)

Options
  --out FOLDER      where to save the .docx files (default: current folder)
  --out-mwb FOLDER  where to save Meeting Workbook weeks (default: --out)
  --no-links        leave scriptures and songs as plain text (no hyperlinks)
  --bible-dir DIR   folder holding Genesis.htm ... Revelation.htm
  --song-dir DIR    folder holding the song files 1.htm, 2.htm ...
  --progress        print machine-readable progress lines (used by the window)
  --pdf             also download the PDF of each magazine / workbook issue
  --epub            also download the EPUB of each issue
  --month 2027-03   make the month page "March 2027.htm" linking each week's
                    meeting and Watchtower pages (with --month-dir, --out, --out-mwb)

Requires:  py -m pip install requests beautifulsoup4 python-docx
"""

ENGINE_VERSION = "5.4"

import argparse
import calendar
import datetime as dt
import html as htmlmod
import io
import ntpath
import os
import re
import sys
from pathlib import Path
from urllib.parse import urljoin

try:
    import requests
    from bs4 import BeautifulSoup, NavigableString, Tag
    from docx import Document
    from docx.enum.text import WD_LINE_SPACING
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor, Twips
except ImportError as _exc:           # the window offers to install these
    print(f"MISSING\t{_exc.name}", flush=True)
    sys.exit(3)

# ---------------------------------------------------------------- settings --
BIBLE_DIR = r"W:\SkyDrive\Docs\Theocratic\Bible 2013\Bible Books"
SONG_DIR = r"W:\SkyDrive\Docs\Theocratic\Bible 2013\Books\Sing Out Joyfully to Jehovah"

QUESTION_COLOUR = RGBColor(0x00, 0xB0, 0x50)   # green
BOX_FILL = "FBD4B4"                            # light orange shading
BENEFIT_FILL = "DBE5F1"                        # light blue: "Benefit From the Book of ..." (books)
BLANK_LINES_BEFORE_FOOTNOTES = 7
FONT_NAME, FONT_SIZE = "Calibri", 11
PAGE_COLOUR = "EEECE1"                         # page background (None = white)

# ---- Life and Ministry Meeting Workbook layout
MWB_ROLES = ["KH Attendants", "AV Video", "Platform", "Microphones"]
MWB_DATE_FILL = "45B0E1"                       # the date bar
MWB_SECTION_FILLS = {"teal": "95B3D7", "gold": "ED7D31", "red": "C65911", "maroon": "C65911"}
DASH_COLOUR = RGBColor(0xFF, 0x00, 0x00)       # the red " -" after each part
# Folders inside your Books folder (the folder that holds the songs folder)
TH_FOLDER = "Apply Yourself to Reading and Teaching"    # ...\<this>\<this>.htm#STUDY5
LMD_FOLDER = "Love People—Make Disciples"           # ...\<this>\lesson 3.htm#point_4
WCG_FOLDER = "Walk Courageously With God"                # ...\<this>\28.htm
LFF_FOLDER = "Enjoy Life Forever—Introductory Bible Lessons"  # ...\<this>\lesson 46.htm#lesson_46_1
ABBREVIATIONS_FILE = "Abbreviations Of Publication Titles.htm"

# Book names exactly as your .htm files are named (numbered books have no space)
BOOKS = [
    None, "Genesis", "Exodus", "Leviticus", "Numbers", "Deuteronomy", "Joshua",
    "Judges", "Ruth", "1Samuel", "2Samuel", "1Kings", "2Kings", "1Chronicles",
    "2Chronicles", "Ezra", "Nehemiah", "Esther", "Job", "Psalms", "Proverbs",
    "Ecclesiastes", "Song of Solomon", "Isaiah", "Jeremiah", "Lamentations",
    "Ezekiel", "Daniel", "Hosea", "Joel", "Amos", "Obadiah", "Jonah", "Micah",
    "Nahum", "Habakkuk", "Zephaniah", "Haggai", "Zechariah", "Malachi",
    "Matthew", "Mark", "Luke", "John", "Acts", "Romans", "1Corinthians",
    "2Corinthians", "Galatians", "Ephesians", "Philippians", "Colossians",
    "1Thessalonians", "2Thessalonians", "1Timothy", "2Timothy", "Titus",
    "Philemon", "Hebrews", "James", "1Peter", "2Peter", "1John", "2John",
    "3John", "Jude", "Revelation",
]
ONE_CHAPTER_BOOKS = {31, 57, 63, 64, 65}   # Obadiah, Philemon, 2 John, 3 John, Jude
# where your Bible page's file name differs from the book's name
BOOK_FILES = {"Song of Solomon": "THE SONG OF SOLOMON"}

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/131.0 Safari/537.36"),
    "Accept-Language": "en-GB,en;q=0.9",
}


# ---------------------------------------------------------------- progress --
class Reporter:
    """Prints progress. With machine=True the window reads these lines:
         PROGRESS <pct>\t<text>     LOG <text>     SAVED\t<path>"""

    def __init__(self, machine=False):
        self.machine = machine
        self.lo, self.hi = 0, 100          # the slice of the bar for this article
        self.olo, self.ohi = 0, 100        # the slice for this address, when several are given

    def _out(self, line):
        print(line, flush=True)

    def step(self, frac, text):
        pct = self.lo + (self.hi - self.lo) * max(0.0, min(1.0, frac))
        pct = int(self.olo + (self.ohi - self.olo) * pct / 100)
        if self.machine:
            self._out(f"PROGRESS\t{pct}\t{text}")
        else:
            self._out(f"  {pct:3d}%  {text}")

    def log(self, text):
        self._out(f"LOG\t{text}" if self.machine else text)

    def saved(self, path, title="", url=""):
        self._out(f"SAVED\t{path}\t{title}\t{url}" if self.machine else f"Saved: {path}")


QUIET = Reporter(False)
QUIET.step = lambda *a: None
QUIET.log = lambda *a: None
QUIET.saved = lambda *a: None


# ------------------------------------------------------------- utilities --
def clean(text):
    """Remove zero-width spaces and turn non-breaking spaces into spaces."""
    return text.replace("\u200b", "").replace("\xa0", " ")


def file_url(folder, filename):
    path = folder.rstrip("\\/") + "\\" + filename
    return "file:///" + path.replace(" ", "%20")


# ---- your own publications (the Book links tab) ---------------------------
def ref_values(text):
    """What a reference like 'gwt book 26 ¶1-6' or 'box 26-A' offers to a
    pattern: {n} 26, {nn} 26 (two digits), {n2} the second number, {p} the
    paragraph after ¶, {x} the letter in 26-A, {Book}/{BOOK} the Bible book
    numbered {n} (Ezekiel / EZEKIEL)."""
    t = clean(text)
    v = {}
    nums = re.findall(r"\d+", t)
    if nums:
        v["n"], v["nn"] = str(int(nums[0])), f"{int(nums[0]):02d}"
        if 1 <= int(nums[0]) <= 66:
            v["Book"], v["BOOK"] = BOOKS[int(nums[0])], BOOKS[int(nums[0])].upper()
    if len(nums) > 1:
        v["n2"] = str(int(nums[1]))
    m = re.search(r"¶\s*(\d+)", t)
    if m:
        v["p"] = m.group(1)
    m = re.search(r"\d+-([A-Za-z])\b", t)
    if m:
        v["x"] = m.group(1).upper()
    return v


def fill_pattern(pattern, values):
    """'BIBLE BOOK {n} - {Book}.htm' -> 'BIBLE BOOK 26 - Ezekiel.htm'; None
    when the reference doesn't have one of the {..} values."""
    missing = []
    out = re.sub(r"\{(\w+)\}", lambda m: values.get(m.group(1)) or missing.append(1) or "", pattern)
    return None if missing else out.strip()


def pick_bookmark(alternatives, values, anchors):
    """Try 'BOX_{n}{x}* | par_{p}' left to right. '*' at the end means any
    bookmark starting so. A paragraph that has no bookmark of its own uses the
    one before it (par_2 -> par_1, as ¶1-2 share one question)."""
    for alt in [a.strip() for a in alternatives.split("|") if a.strip()]:
        want = fill_pattern(alt, values)
        if not want:
            continue
        if not anchors:                       # page not readable: best guess
            return want.rstrip("*")
        if want.endswith("*"):
            hit = next((x for x in sorted(anchors) if x.upper().startswith(want[:-1].upper())), None)
            if hit:
                return hit
            continue
        if want in anchors:
            return want
        if "{p}" in alt and values.get("p"):
            for q in range(int(values["p"]) - 1, 0, -1):
                earlier = fill_pattern(alt, dict(values, p=str(q)))
                if earlier in anchors:
                    return earlier
    return None


def load_rules(path):
    """The Book links rows saved by the window (settings.json 'bookLinks')."""
    import json
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except Exception:
        return []
    rows = data.get("bookLinks", []) if isinstance(data, dict) else data
    return [r for r in rows if isinstance(r, dict)]


def doc_name(title):
    """File name (without extension) as you name your documents, e.g.
    'March 1-7' or 'APRIL 5-11, 2027 - “I Will Restore You”'. Spaces and
    punctuation are kept; only the characters Windows doesn't allow in names
    (\\ / : * ? " < > |) are left out."""
    name = re.sub(r'[\\/:*?"<>|]', "", clean(title))
    return " ".join(name.split()).strip(" .") or "Untitled"


def book_name(title):
    """A book chapter's file name: as doc_name, without curly double quotes -
    Word reads “ ” in a link's address as the end of the address."""
    return doc_name(title.replace("\u201c", "").replace("\u201d", ""))


def safe_filename(title):
    return doc_name(title) + ".docx"


# ------------------------------------------------------ Word construction --
class DocBuilder:
    def __init__(self, links=True, bible_dir=BIBLE_DIR, song_dir=SONG_DIR,
                 margins=(426, 424, 426, 567), workbook=False, rules=None):
        self.links = links
        self.bible_dir = bible_dir
        self.song_dir = song_dir
        self.margins = margins            # top, right, bottom, left in twips
        self.workbook = workbook          # link th / lmd / wcg references
        self.book_refs = False            # Create a Book: put the book name before bare "1:2"
        # your own publications from the Book links tab: {code: {folder, file, bookmark}}
        self.rules = {r["code"].strip().lower(): r for r in (rules or [])
                      if r.get("code") and r.get("file")}
        self.doc = Document()
        self._bm_id = 0
        self._setup()

    def _setup(self):
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Twips(11906), Twips(16838)   # A4
        top, right, bottom, left = self.margins
        sec.top_margin, sec.bottom_margin = Twips(top), Twips(bottom)
        sec.left_margin, sec.right_margin = Twips(left), Twips(right)
        normal = self.doc.styles["Normal"]
        normal.font.name, normal.font.size = FONT_NAME, Pt(FONT_SIZE)
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
        pf = normal.paragraph_format
        pf.space_after, pf.space_before = Pt(0), Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        if PAGE_COLOUR:
            self._page_colour(PAGE_COLOUR)
        # a "Hyperlink" character style (blue, underlined)
        if "Hyperlink" not in [s.name for s in self.doc.styles]:
            from docx.enum.style import WD_STYLE_TYPE
            st = self.doc.styles.add_style("Hyperlink", WD_STYLE_TYPE.CHARACTER)
            st.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
            st.font.underline = True
            st.hidden = False
            st.unhide_when_used = True

    def _page_colour(self, colour):
        """Page colour, as Design > Page Color in Word."""
        bg = OxmlElement("w:background")
        bg.set(qn("w:color"), colour)
        self.doc.element.insert(0, bg)               # must be first in the document
        settings = self.doc.settings.element
        show = OxmlElement("w:displayBackgroundShape")
        before = ("w:writeProtection", "w:view", "w:zoom", "w:removePersonalInformation",
                  "w:removeDateAndTime", "w:doNotDisplayPageBoundaries")
        idx = 0
        for i, child in enumerate(settings):
            if child.tag in [qn(t) for t in before]:
                idx = i + 1
        settings.insert(idx, show)

    @property
    def text_width(self):
        s = self.doc.sections[0]
        return s.page_width - s.left_margin - s.right_margin

    # paragraphs -------------------------------------------------------------
    def para(self, boxed=False, fill=None):
        p = self.doc.add_paragraph()
        if boxed:
            self._box_format(p, fill)
        return p

    def blank(self, boxed=False, fill=None):
        return self.para(boxed, fill)

    def _box_format(self, p, fill=None):
        pPr = p._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        for side, space in (("top", 1), ("left", 4), ("bottom", 1), ("right", 4)):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:space"), str(space))
            e.set(qn("w:color"), "auto")
            bdr.append(e)
        pPr.append(bdr)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill or BOX_FILL)
        pPr.append(shd)

    def bookmark(self, p, name):
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(self._bm_id))
        start.set(qn("w:name"), name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(self._bm_id))
        self._bm_id += 1
        pPr = p._p.pPr
        idx = 1 if pPr is not None else 0
        p._p.insert(idx, start)
        p._p.insert(idx + 1, end)

    # runs -------------------------------------------------------------------
    def run(self, p, text, bold=False, italic=False, colour=None):
        if not text:
            return
        r = p.add_run(text)
        r.bold = bold or None
        r.italic = italic or None
        if colour:
            r.font.color.rgb = colour

    def link(self, p, text, url=None, anchor=None, bold=False, italic=False,
             colour=None, underline=True):
        """Hyperlink to an external file (url, optional anchor) or to a
        bookmark inside this document (anchor only)."""
        h = OxmlElement("w:hyperlink")
        if url:
            rid = p.part.relate_to(url, RT.HYPERLINK, is_external=True)
            h.set(qn("r:id"), rid)
        if anchor:
            h.set(qn("w:anchor"), anchor)
        h.set(qn("w:history"), "1")
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rs = OxmlElement("w:rStyle")
        rs.set(qn("w:val"), "Hyperlink")
        rPr.append(rs)
        if bold:
            rPr.append(OxmlElement("w:b"))
        if italic:
            rPr.append(OxmlElement("w:i"))
        if colour:
            c = OxmlElement("w:color")
            c.set(qn("w:val"), colour)
            rPr.append(c)
        if not underline:
            u = OxmlElement("w:u")
            u.set(qn("w:val"), "none")
            rPr.append(u)
        r.append(rPr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        h.append(r)
        p._p.append(h)

    def picture(self, p, data, alt, scale=1.0):
        if data[:600].lstrip().startswith((b"<svg", b"<?xml")) and b"<svg" in data[:2000]:
            return self.svg_picture(p, data, alt, scale)
        run = p.add_run()
        shape = run.add_picture(io.BytesIO(data), width=int(self.text_width * scale))
        shape._inline.docPr.set("descr", alt)

    def svg_picture(self, p, data, alt, scale=1.0):
        """An SVG picture (jw.org's page scans are only offered as SVG), put in
        the way Word 365 does it: the SVG itself, with a plain PNG stand-in of
        the same shape for programs that can't show SVG."""
        import struct
        import zlib
        from docx.opc.constants import RELATIONSHIP_TYPE as RT_
        from docx.opc.packuri import PackURI
        from docx.opc.part import Part
        from docx.oxml import parse_xml
        head = data[:3000].decode("utf-8", errors="replace")
        w = h = None
        m = re.search(r'viewBox="\s*[-\d.]+[ ,]+[-\d.]+[ ,]+([\d.]+)[ ,]+([\d.]+)', head)
        if m:
            w, h = float(m.group(1)), float(m.group(2))
        else:
            mw = re.search(r'\bwidth="([\d.]+)', head)
            mh = re.search(r'\bheight="([\d.]+)', head)
            if mw and mh:
                w, h = float(mw.group(1)), float(mh.group(1))
        w, h = (w or 4.0), (h or 3.0)
        # the stand-in: a light grey PNG with the SVG's proportions
        pw = 200
        ph = max(1, round(pw * h / w))
        raw = b"".join(b"\x00" + b"\xee" * pw for _ in range(ph))
        def chunk(kind, body):
            return (struct.pack(">I", len(body)) + kind + body
                    + struct.pack(">I", zlib.crc32(kind + body) & 0xFFFFFFFF))
        png = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", pw, ph, 8, 0, 0, 0, 0))
               + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
        run = p.add_run()
        shape = run.add_picture(io.BytesIO(png), width=int(self.text_width * scale))
        shape._inline.docPr.set("descr", alt)
        # the SVG itself
        doc_part = self.doc.part
        partname = doc_part.package.next_partname("/word/media/image%d.svg")
        svg_part = Part(PackURI(partname), "image/svg+xml", data, doc_part.package)
        rid = doc_part.relate_to(svg_part, RT_.IMAGE)
        blip = shape._inline.graphic.graphicData.pic.blipFill.blip
        blip.append(parse_xml(
            '<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
            '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            f'r:embed="{rid}"/></a:ext></a:extLst>'))

    # scriptures -------------------------------------------------------------
    def scripture(self, p, a, bold=False, italic=False, upper=False):
        """Write a jw.org Bible link with the book name spelled out and each
        verse linked to the local Bible file."""
        text = clean(a.get_text())
        bold = bold or a.find(["strong", "b"]) is not None
        italic = italic or a.find(["em", "i"]) is not None
        # jw.org codes each verse as BBCCCVVV; books 1-9 (Genesis to 1 Samuel)
        # come without the leading zero, e.g. 5008006 = Deuteronomy 8:6
        target = (a.get("data-targetverses") or "").split("-")[0]
        if not re.fullmatch(r"\d{7,8}", target):
            self.run(p, text, bold, italic)
            return
        target = target.zfill(8)
        book_no, chapter = int(target[:2]), int(target[2:5])
        if not 1 <= book_no <= 66:
            self.run(p, text, bold, italic)
            return
        book = BOOKS[book_no]

        # split "2 Tim. 3:1, 2" into book part and the numbers part
        m = re.match(r"\s*((?:[1-3]\s?)?[A-Za-z][A-Za-z.\s]*?)\s*(?=\d)", text)
        if m and m.group(1).strip().lower().rstrip(".") not in (
                "verse", "verses", "ver", "vs", "vss"):
            rest = text[m.end():]
            name = book.upper() if upper or m.group(1).isupper() else book
            self.run(p, text[:len(text) - len(text.lstrip())], bold, italic)  # "; Luke" keeps its space
            prefix = name + " "          # book name goes inside the first link
        else:
            rest, prefix = text, ""   # e.g. "verse 12" or a bare "9" - keep as printed
            name = book.upper() if upper else book
            if self.book_refs and re.match(r"\s*\d+:\d+", text):
                # in a book chapter a bare "1:2" or "3:1" gets its book: "Malachi 1:2"
                prefix = name + " "
            elif self.book_refs and re.match(r"\s*\d+[-–]\d+:\d+", text):
                # "17–4:1" after "3:1," runs on from chapter 3: "Malachi 3:17–4:1"
                prefix = f"{name} {chapter}:"
            if not re.match(r"\s*\d", text):
                self._link_or_text(p, text, book, chapter, int(target[5:]), bold, italic)
                return

        continuation = not prefix and ":" not in rest   # " 29" or " 38, 39"
        # a range like "26:26-28", "13-15" or "17–4:1" is one link to its first verse
        pattern = r"(\d+):(\d+)(?:[-–]\d+(?::\d+)?)?|(\d+)(?:[-–]\d+(?::\d+)?)?"
        pos = 0
        for mm in re.finditer(pattern, rest):
            self.run(p, rest[pos:mm.start()], bold, italic)
            if mm.group(1):
                chapter, verse = int(mm.group(1)), int(mm.group(2))
            elif book_no in ONE_CHAPTER_BOOKS:
                chapter, verse = 1, int(mm.group(3))
            elif continuation:
                # more verses of the previous reference, split into their own
                # link by jw.org: "Deut. 31:27," + " 29" - chapter from the code
                verse = int(mm.group(3))
            elif ":" not in rest:            # chapter only, e.g. "Ps. 23"
                chapter, verse = int(mm.group(3)), 1
            else:
                verse = int(mm.group(3))
            self._link_or_text(p, prefix + mm.group(0), book, chapter, verse, bold, italic)
            prefix = ""
            pos = mm.end()
        self.run(p, prefix + rest[pos:], bold, italic)

    def _link_or_text(self, p, text, book, chapter, verse, bold, italic):
        if self.links:
            self.link(p, text, url=file_url(self.bible_dir, BOOK_FILES.get(book, book) + ".htm"),
                      anchor=f"chpt_{chapter}_{verse}", bold=bold, italic=italic)
        else:
            self.run(p, text, bold, italic)

    def song(self, p, a, bold=False):
        text = clean(a.get_text()).strip()
        m = re.search(r"\d+", text)
        if self.links and m:
            self.link(p, text, url=file_url(self.song_dir, m.group(0) + ".htm"), bold=bold)
        else:
            self.run(p, text, bold=bold)

    @property
    def books_dir(self):
        """The Books folder: the folder that holds the songs folder."""
        return self.song_dir.rstrip("\\/").rsplit("\\", 1)[0]

    def rule_for(self, classes):
        """Your Book links row for a link with class pub-gwt etc."""
        for c in classes or []:
            if c.startswith("pub-") and c[4:].lower() in self.rules:
                return self.rules[c[4:].lower()]
        return None

    def rule_target(self, rule, text):
        """(folder, file, bookmark) for a reference using a Book links row."""
        code = rule["code"].strip().lower()
        if text.lower().startswith(code):      # 'ip-1 252 ¶20': the 1 is part of the code
            text = text[len(code):]
        values = ref_values(text)
        name = fill_pattern(rule["file"], values)
        if not name:
            return None
        folder = (rule.get("folder") or "").strip()
        if "*" in name:                         # e.g. '* 26 - *.htm': find the page on disk
            import fnmatch
            try:
                found = sorted(f for f in os.listdir(self.folder_path(folder))
                               if fnmatch.fnmatch(f.lower(), name.lower()))
            except OSError:
                found = []
            if not found:
                return None
            name = found[0]
        path = self.folder_path(folder) + "\\" + name
        anchor = pick_bookmark(rule.get("bookmark") or "", values, self._anchors(path))
        return (folder, name, anchor)

    def folder_path(self, folder):
        """A Book links folder: inside your Books folder, or a full path (W:\\...)."""
        folder = (folder or "").strip()
        if re.match(r"^[A-Za-z]:|^\\\\", folder):
            return folder.rstrip("\\")
        return self.books_dir + ("\\" + folder if folder else "")

    def publication(self, p, a):
        """Workbook references to publications you keep as web pages:
        th study 5, lmd lesson 3 point 4, wcg chap. 28, lff lesson 46 points 1 and 2,
        and any you add on the Book links tab. Others stay plain text."""
        text = clean(a.get_text()).strip()
        rule = self.rule_for(a.get("class"))
        if rule:
            target = self.rule_target(rule, text)
            if self.links and target:
                folder, name, anchor = target
                where = self.folder_path(folder)
                self.link(p, text, url=file_url(where, name), anchor=anchor)
            else:
                self.run(p, text)
            return
        cls = " ".join(a.get("class") or [])
        target = None
        m = re.search(r"study\s*(\d+)", text)
        if "pub-th" in cls and m:
            target = (TH_FOLDER, TH_FOLDER + ".htm", f"STUDY{m.group(1)}")
        m = re.search(r"lesson\s*(\d+)\s*point\s*(\d+)", text)
        if "pub-lmd" in cls and m:
            target = (LMD_FOLDER, f"lesson {m.group(1)}.htm", f"point_{m.group(2)}")
        m = re.search(r"chap\.?\s*(\d+)", text)
        if "pub-wcg" in cls and m:
            target = (WCG_FOLDER, f"{m.group(1)}.htm", None)
        m = re.search(r"lesson\s*(\d+)", text)
        if "pub-lff" in cls and m:
            target = self.lff_target(int(m.group(1)), text)
        if self.links and target:
            folder, name, anchor = target
            self.link(p, text, url=file_url(self.books_dir + "\\" + folder, name), anchor=anchor)
        else:
            self.run(p, text)

    def lff_target(self, lesson, text):
        """'lff lesson 46 points 1 and 2' -> lesson 46.htm#lesson_46_1,
        'lff lesson 41 intro and point 1' -> #lesson_41_intro,
        'lff lesson 22 summary, review, and goal' -> #SUMMARY."""
        name = f"lesson {lesson:02d}.htm"
        low = text.lower()
        m = re.search(r"points?\s*(\d+)", low)
        if "intro" in low and (not m or low.index("intro") < m.start()):
            part = "intro"
        elif m:
            part = m.group(1)
        elif "summary" in low or "review" in low or "goal" in low:
            return (LFF_FOLDER, name, "SUMMARY")
        else:
            return (LFF_FOLDER, name, None)
        # your lesson pages use lesson_46_1 (most), chpt_46_1 or chapter_8_1 (older ones):
        # use whichever the page really has
        names = [f"lesson_{lesson}_{part}", f"chpt_{lesson}_{part}", f"chapter_{lesson}_{part}"]
        found = self._anchors(self.books_dir + "\\" + LFF_FOLDER + "\\" + name)
        return (LFF_FOLDER, name, next((n for n in names if n in found), names[0]))

    def _anchors(self, path):
        cache = self.__dict__.setdefault("_anchor_cache", {})
        if path not in cache:
            try:
                raw = Path(path).read_bytes().decode("cp1252", errors="replace")
                cache[path] = set(re.findall(r"""(?:name|id)=["']?([^"'\s>]+)""", raw))
            except OSError:
                cache[path] = set()
        return cache[path]

    def book_link(self, p, text, folder, name):
        if self.links:
            self.link(p, text, url=file_url(self.books_dir + "\\" + folder if folder else self.books_dir, name))
        else:
            self.run(p, text)

    # inline HTML ------------------------------------------------------------
    def inline(self, p, node, bold=False, italic=False, colour=None, upper_refs=False):
        for child in node.children:
            if isinstance(child, NavigableString):
                self.text_with_box_links(p, clean(str(child)), bold, italic, colour)
                continue
            if not isinstance(child, Tag):
                continue
            cls = child.get("class") or []
            if "refID" in cls or "pageNum" in cls or "parNum" in cls:
                continue
            if child.name == "a":
                if "jsBibleLink" in cls:
                    self.scripture(p, child, bold, italic, upper_refs)
                elif "footnoteLink" in cls:
                    letter = clean(child.get_text()).strip()
                    self.link(p, letter, anchor=letter)
                elif "pub-sjj" in cls:
                    self.song(p, child)
                elif ((self.workbook and any(c.startswith("pub-") for c in cls))
                      or self.rule_for(cls)):
                    self.publication(p, child)
                else:
                    self.inline(p, child, bold, italic, colour, upper_refs)
            elif child.name in ("strong", "b"):
                self.inline(p, child, True, italic, colour, upper_refs)
            elif child.name in ("em", "i"):
                self.inline(p, child, bold, True, colour, upper_refs)
            elif child.name == "br":
                p.add_run().add_break()
            else:
                self.inline(p, child, bold, italic, colour, upper_refs)

    def text_with_box_links(self, p, text, bold=False, italic=False, colour=None):
        """'(See Box 27-A.)' -> 'Box 27-A' linked to that box in this chapter."""
        marks = getattr(self, "box_marks", None)
        if not marks or not re.search(r"\d+-[A-Z]\b", text):
            self.run(p, text, bold, italic, colour)
            return
        pos = 0
        for m in re.finditer(r"(?:\b[Bb]ox(?:es)?\s+)?\b(\d+-[A-Z])\b", text):
            if m.group(1) not in marks:
                continue
            self.run(p, text[pos:m.start()], bold, italic, colour)
            self.link(p, m.group(0), anchor=marks[m.group(1)], bold=bold, italic=italic)
            pos = m.end()
        self.run(p, text[pos:], bold, italic, colour)

    def save(self, path):
        self.doc.save(path)


# ------------------------------------------------------------ the scraper --
def fetch(url, session):
    r = session.get(url, headers=HEADERS, timeout=30)
    r.raise_for_status()
    return r


def strip_leading_space(builder_para):
    """Remove leading whitespace from the first text run of a paragraph."""
    for t in builder_para._p.iter(qn("w:t")):
        t.text = t.text.lstrip()
        if t.text:
            break


def body_elements(article):
    """Paragraphs, headings, figures and boxes in reading order, skipping the
    header, the audio player and anything nested inside a figure or box."""
    wanted = ("p", "h2", "h3", "figure", "aside")
    for el in article.find_all(wanted):
        if el.find_parent("header") or el.find_parent(class_="jsPinnedAudioPlayer"):
            continue
        # stop at the Previous / Next buttons: nothing below them (the page-image
        # viewer, "You May Also Like") is part of the article
        if el.find_parent(class_=["cvr", "articleFooterLinks", "onPageTitle",
                                  "documentSegmentCarouselWrapper", "jsDocumentSegmentCarousel",
                                  "jsIncludeVideo"]) or el.find_parent("noscript"):
            continue
        if el.name != "figure" and el.find_parent("figure"):
            continue
        if el.name != "aside" and el.find_parent("aside"):
            continue
        yield el


def image_url(figure, page_url):
    span = figure.find(attrs={"data-img-size-lg": True})
    if span:
        for size in ("lg", "md", "sm", "xs"):
            if span.get(f"data-img-size-{size}"):
                return span[f"data-img-size-{size}"], clean(span.get("data-img-att-alt", ""))
    img = figure.find("img")
    if img and img.get("src"):
        return urljoin(page_url, img["src"]), clean(img.get("alt", ""))
    return None, ""


def article_heading(html):
    """'DECEMBER 7-13, 2026 - Title' for a page (used for the file name)."""
    soup = BeautifulSoup(html, "html.parser")
    article = soup.find(id="article") or soup.find("article") or soup
    date = article.find(class_="contextTtl")
    h1 = article.find("h1")
    date_txt = clean(date.get_text()).strip() if date else ""
    title_txt = clean(h1.get_text()).strip() if h1 else "Article"
    return f"{date_txt} - {title_txt}" if date_txt else title_txt


def convert(html, page_url, out_dir, links, bible_dir, song_dir, session=None,
            report=QUIET, rules=None, book=False, name=None):
    soup = BeautifulSoup(html, "html.parser")
    article = soup.find(id="article") or soup.find("article") or soup
    b = DocBuilder(links, bible_dir, song_dir, rules=rules)
    b.book_refs = book

    # ---- header -----------------------------------------------------------
    heading = article_heading(html)
    report.step(0.05, f"Laying out: {heading}")
    b.run(b.para(), heading, bold=True)
    b.blank()

    header = article.find("header")
    if header:
        for song in header.find_all("p", class_="pubRefs"):
            p = b.para()
            b.inline(p, song)
            strip_leading_space(p)
            b.blank()

    elements = list(body_elements(article))
    asides = [e for e in elements if e.name == "aside"]
    headings = [e for e in elements if e.name in ("h2", "h3")]
    figures = [e for e in elements if e.name == "figure"]
    pictures_done = 0
    pictures_failed = 0
    scripture_count = len(article.find_all("a", class_="jsBibleLink"))

    # map each section heading to the first question number after it
    section_par = []
    for h in headings:
        nxt = h.find_next("p", class_="qu")
        num = re.match(r"\s*(\d+)", clean(nxt.get_text())) if nxt else None
        section_par.append(num.group(1) if num else None)

    # Create a Book: the boxes' bookmarks, so "Box 27-A" in the text can link to them
    def box_mark(t):
        return ("BOX_" + re.sub(r"[^A-Za-z0-9]", "", clean(t)).upper())[:40]
    b.box_marks = {}
    consumed = set()
    if book:
        for a_ in asides:
            t_ = a_.find(["h2", "h3"])
            m_ = re.match(r"\s*(\d+-[A-Z])\b", clean(t_.get_text())) if t_ else None
            if m_:
                b.box_marks[m_.group(1)] = box_mark(t_.get_text())

    focus_done = False
    box_link_written = False
    last_kind = "blank"
    footnotes = []
    questions = 0

    for el in elements:
        if id(el) in consumed:
            continue
        cls = el.get("class") or []

        # theme scripture and FOCUS section ------------------------------
        if el.name == "p" and "themeScrp" in cls:
            p = b.para()
            b.inline(p, el, upper_refs=True)
            strip_leading_space(p)
            b.blank()
            if asides and not box_link_written:
                p = b.para()
                b.bookmark(p, "box_return")
                for i, _ in enumerate(asides):
                    if i:
                        b.run(p, "  ")
                    b.link(p, "BOX" if i == 0 else f"BOX {i + 1}",
                           anchor="box" if i == 0 else f"box_{i + 1}", bold=True)
                b.blank()
                box_link_written = True
            continue

        if el.name == "p" and "pubRefs" in cls and not focus_done and not el.find("a", class_="pub-sjj"):
            # FOCUS label and its sentence
            p = b.para()
            b.inline(p, el)
            strip_leading_space(p)
            if not el.find("strong"):
                b.blank()
                focus_done = True
            continue

        # footnotes --------------------------------------------------------
        parent = el.find_parent(id=re.compile(r"^footnote\d+"))
        if el.name == "p" and (parent or el.find("a", class_="fn-symbol")):
            footnotes.append(el)
            continue

        # closing song -----------------------------------------------------
        if el.name == "p" and el.find("a", class_="pub-sjj"):
            if last_kind != "blank":
                b.blank()
            p = b.para()
            b.inline(p, el)
            strip_leading_space(p)
            last_kind = "song"
            continue

        # Create a Book: "Benefit From the Book of ..." in a light-blue box -----
        lst = el.find_next("ol") if el.name == "h2" else None
        if (book and el.name == "h2" and clean(el.get_text()).strip().lower().startswith("benefit")
                and lst is not None):
            if last_kind != "blank":
                b.blank()
            box = dict(boxed=True, fill=BENEFIT_FILL)
            b.run(b.para(**box), clean(el.get_text()).strip(), bold=True)
            groups = lst.find_all("li", recursive=False)
            for g, li in enumerate(groups):
                head = li.find("p")
                if head is not None:
                    hp = b.para(**box)
                    b.inline(hp, head, bold=True)
                    strip_leading_space(hp)
                    consumed.add(id(head))
                for sub in li.find_all("p"):
                    if sub is head:
                        continue
                    sp = b.para(**box)
                    b.inline(sp, sub)
                    strip_leading_space(sp)
                    consumed.add(id(sub))
                b.blank(**box)
            for p_ in lst.find_all("p"):
                consumed.add(id(p_))
            b.blank()
            last_kind = "blank"
            continue

        # section headings -------------------------------------------------
        if el.name in ("h2", "h3"):
            if last_kind not in ("blank",):
                b.blank()
            b.run(b.para(), clean(el.get_text()).strip(), bold=True)
            last_kind = "heading"
            continue

        # questions --------------------------------------------------------
        if el.name == "p" and "qu" in cls:
            p = b.para()
            num = re.match(r"\s*(\d+)", clean(el.get_text()))
            if num:
                b.bookmark(p, f"par_{num.group(1)}")
            b.inline(p, el, colour=QUESTION_COLOUR)
            strip_leading_space(p)
            # questions are not bold in the layout - remove bold from the runs
            for r in p.runs:
                r.bold = None
            questions += 1
            last_kind = "question"
            continue

        # pictures ---------------------------------------------------------
        if el.name == "figure":
            url, alt = image_url(el, page_url)
            if last_kind != "blank":
                b.blank()
            if alt:
                b.run(b.para(), alt)
            if url:
                pictures_done += 1
                report.step(0.1 + 0.8 * pictures_done / max(1, len(figures)),
                            f"Downloading picture {pictures_done} of {len(figures)}")
                try:
                    data = (session or requests).get(url, headers=HEADERS, timeout=60).content
                    b.picture(b.para(), data, alt)
                except Exception as exc:          # keep going without the picture
                    pictures_failed += 1
                    b.run(b.para(), f"[picture could not be downloaded: {url}] ({exc})")
                    report.log(f"   Picture {pictures_done} couldn't be added ({alt[:50] or url}): "
                               f"{type(exc).__name__} {exc}".rstrip())
            cap = el.find("figcaption")
            if cap:
                for cp in cap.find_all("p") or [cap]:
                    p = b.para()
                    b.inline(p, cp)
                    strip_leading_space(p)
            b.blank()
            last_kind = "blank"
            continue

        # boxes ------------------------------------------------------------
        if el.name == "aside":
            idx = asides.index(el)
            if last_kind != "blank":
                b.blank()
            title = el.find(["h2", "h3"])
            p = b.para(boxed=True)
            if book and title:
                # as Word names a heading bookmark: 'BOX_26ACONNECTIONSTOOTHERBIBLEBOOKS'
                b.bookmark(p, box_mark(title.get_text()))
            else:
                b.bookmark(p, "box" if idx == 0 else f"box_{idx + 1}")
            b.run(p, clean(title.get_text()).strip() if title else "BOX", bold=True)
            if book:
                # pictures in the box (e.g. the chart of Bible books)
                for fig in el.find_all("figure"):
                    url, alt = image_url(fig, page_url)
                    if url:
                        try:
                            data = (session or requests).get(url, headers=HEADERS, timeout=60).content
                            b.picture(b.para(boxed=True), data, alt, scale=0.9)
                        except Exception as exc:
                            report.log(f"   A picture in a box couldn't be added ({alt[:50]}): {type(exc).__name__} {exc}".rstrip())
            items = [x for x in el.find_all("p") if clean(x.get_text()).strip()
                     and not x.find_parent("figure")]
            if book and el.find("table"):
                # a table in a box: one line per row, the cells side by side
                for tr in el.find_all("tr"):
                    p = b.para(boxed=True)
                    for k, td in enumerate(tr.find_all(["td", "th"])):
                        if k:
                            p.add_run().add_tab()
                        for cp in td.find_all("p") or [td]:
                            b.inline(p, cp)
                    for t in p._p.iter(qn("w:t")):
                        t.text = t.text.replace("\n", " ")
                items = [x for x in items if not x.find_parent("table")]
            # the review box ("HOW WOULD YOU ANSWER?", "HOW CAN WE ...?" etc.)
            review = (el.find_parent(class_="blockTeach") is not None
                      or (title and "ANSWER" in title.get_text().upper())
                      or (items and all(clean(x.get_text()).strip().endswith("?")
                                        for x in items)))
            # link each question to its section only when the counts line up
            linkable = review and len(items) == len(section_par)
            for i, item in enumerate(items):
                if book and i:
                    b.blank(boxed=True)           # books: a blank line between paragraphs
                p = b.para(boxed=True)
                if not book:
                    p.add_run().add_tab()         # study articles: indented, as before
                b.inline(p, item)
                for t in p._p.iter(qn("w:t")):
                    if t.text.strip():
                        t.text = t.text.lstrip()
                        break
                if review:
                    ts = [t for t in p._p.iter(qn("w:t")) if t.text]
                    if ts:
                        ts[-1].text = ts[-1].text.rstrip()
                    b.run(p, " - ")
                    if linkable and section_par[i]:
                        b.link(p, f"par {section_par[i]}", anchor=f"par_{section_par[i]}")
                    else:
                        b.run(p, "par")
            if review and not linkable:
                report.log("   Review box: the questions don't line up with the section headings,"
                           " so each ends \" - par\" for you to fill in.")
            b.blank(boxed=True)
            if not book:
                p = b.para(boxed=True)
                b.link(p, "Return", anchor="box_return")
            b.blank()
            last_kind = "blank"
            continue

        # ordinary numbered paragraphs -------------------------------------
        if el.name == "p":
            if not clean(el.get_text()).strip():
                continue
            if book and re.match(r"\s*Watch (this|the) .*video", clean(el.get_text()), re.I):
                continue                       # the video itself isn't in the document
            p = b.para()
            num = el.find(class_="parNum")
            if num and clean(num.get_text()).strip():
                b.run(p, clean(num.get_text()).strip() + " ")
                b.inline(p, el)
                # remove the space jw.org puts after the paragraph number
                ts = list(p._p.iter(qn("w:t")))
                if len(ts) > 1:
                    ts[1].text = ts[1].text.lstrip()
            else:
                b.inline(p, el)
                strip_leading_space(p)
            b.blank()
            last_kind = "blank"

    # ---- footnotes --------------------------------------------------------
    if footnotes:
        for _ in range(BLANK_LINES_BEFORE_FOOTNOTES):
            b.blank()
        for fn in footnotes:
            p = b.para()
            sym = fn.find("a", class_="fn-symbol")
            letter = clean(sym.get_text()).strip() if sym else ""
            if letter:
                b.bookmark(p, letter)
                b.run(p, letter)
                sym.decompose()
            b.inline(p, fn)
            b.blank()

    report.step(0.95, "Saving the Word file")
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / ((name or doc_name(heading)) + ".docx")
    b.save(out_path)
    report.log(f"   {questions} questions, {scripture_count} scriptures, "
               f"{len(figures) - pictures_failed} of {len(figures)} pictures, "
               f"{len(footnotes)} footnotes, {len(asides)} box(es)")
    return out_path


# ------------------------------------------------- the meeting workbook --
def is_workbook_week(html):
    soup = BeautifulSoup(html, "html.parser")
    art = soup.find(id="article")
    return bool(art and "pub-mwb" in (art.get("class") or [])
                and art.find(class_="bodyTxt") and art.find("h3"))


def workbook_heading(html):
    soup = BeautifulSoup(html, "html.parser")
    h1 = soup.find(id="article").find("h1")
    return clean(h1.get_text()).strip() if h1 else "Workbook"


def convert_mwb(html, page_url, out_dir, links, bible_dir, song_dir, session=None,
                report=QUIET, rules=None):
    """One week of the Life and Ministry Meeting Workbook, laid out like your
    'March 1-7' documents."""
    soup = BeautifulSoup(html, "html.parser")
    article = soup.find(id="article")
    b = DocBuilder(links, bible_dir, song_dir, margins=(567, 707, 568, 851), workbook=True,
                   rules=rules)
    white = RGBColor(0xFF, 0xFF, 0xFF)
    state = {"blank": True, "section": None}

    def para(indent=False):
        p = b.para()
        if indent:
            p.paragraph_format.left_indent = Twips(720)
        state["blank"] = False
        state["after_bar"] = False
        return p

    def blank():
        b.blank()
        state["blank"] = True

    def ensure_blank():
        if not state["blank"]:
            blank()

    def shade(p, fill):
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill)
        pPr.append(shd)

    def dash(p):
        b.run(p, " -", bold=True, colour=DASH_COLOUR)

    def text_only(node):
        return clean(node.get_text()).strip()

    # ---- the date bar: "March 1-7 | EZEKIEL 27-28" -------------------------
    week = workbook_heading(html)
    report.step(0.05, f"Laying out: {week}")
    p = para()
    shade(p, MWB_DATE_FILL)
    b.run(p, week, bold=True, colour=white)
    reading = article.find("header").find("a", class_="jsBibleLink") if article.find("header") else None
    if reading:
        b.run(p, " | ", bold=True, colour=white)
        tv = (reading.get("data-targetverses") or "").split("-")[0].zfill(8)
        txt = text_only(reading)
        m = re.match(r"\s*((?:[1-3]\s?)?[A-Za-z][A-Za-z.\s]*?)\s*(?=\d)", txt)
        if re.fullmatch(r"\d{8}", tv) and 1 <= int(tv[:2]) <= 66:
            book = BOOKS[int(tv[:2])]
            if m:
                txt = book.upper() + " " + txt[m.end():]
            if links:
                b.link(p, txt, url=file_url(bible_dir, BOOK_FILES.get(book, book) + ".htm"),
                       anchor=f"chpt_{int(tv[2:5])}_{int(tv[5:])}", bold=True,
                       colour="FFFFFF", underline=False)
            else:
                b.run(p, txt, bold=True, colour=white)
        else:
            b.run(p, txt, bold=True, colour=white)
    for role in MWB_ROLES:
        p = para()
        b.run(p, role + " ", bold=True, colour=RGBColor(0, 0, 0))
        b.run(p, "-", bold=True, colour=DASH_COLOUR)
    blank()

    body = article.find(class_="bodyTxt") or article
    for junk in body.find_all(class_=["articleFooterLinks", "documentSegmentCarouselWrapper",
                                     "jsDocumentSegmentCarousel"]):
        junk.decompose()                    # nothing below the Previous / Next buttons
    figures = body.find_all("figure")
    pictures_done = 0
    pictures_failed = 0
    scriptures = len(body.find_all("a", class_="jsBibleLink"))
    parts = 0

    def song_line(el):
        """'Song 123 and Prayer | Opening Comments (1 min.)' and the like."""
        song = el.find("a", class_="pub-sjj")
        after = []
        for sib in song.next_siblings:
            after.append(clean(sib.get_text() if isinstance(sib, Tag) else str(sib)))
        rest = " ".join("".join(after).split())
        first, _, second = rest.partition("|")
        p = para()
        b.song(p, song, bold=True)
        if first.strip():
            b.run(p, " " + first.strip(), bold=True)
        if "prayer" in first.lower():
            dash(p)
        if second.strip():
            blank()
            p = para()
            b.run(p, second.strip(), bold=True)
            dash(p)
        blank()

    def end_of_ministry_section():
        ensure_blank()
        p = para()
        b.book_link(p, "Abbreviations Of Publication Titles", None, ABBREVIATIONS_FILE)
        p = para()
        b.book_link(p, LMD_FOLDER, LMD_FOLDER, LMD_FOLDER + ".htm")
        blank()

    wanted = ("p", "h2", "h3", "figure", "ul")
    for el in body.find_all(wanted):
        if el.find_parent("figure") and el.name != "figure":
            continue
        if el.name == "p" and el.find_parent("ul"):
            continue                      # written with its list
        if el.name == "ul" and el.find_parent("ul"):
            continue

        # section bars ------------------------------------------------------
        if el.name == "h2":
            if state["section"] == "gold":
                end_of_ministry_section()
            ensure_blank()
            holder = el.find_parent(class_=re.compile(r"bgColor--")) or el
            cls = " ".join(holder.get("class") or []) + " " + " ".join(el.get("class") or [])
            colour = next((c for c in MWB_SECTION_FILLS if f"--{c}" in cls), "teal")
            state["section"] = colour
            p = para()
            shade(p, MWB_SECTION_FILLS[colour])
            b.run(p, text_only(el), bold=True, colour=white)
            state["after_bar"] = True
            continue

        # parts: "1. Guard Your Heart Against Haughtiness -" -----------------
        if el.name == "h3":
            if not state.get("after_bar"):
                ensure_blank()
            p = para()
            b.run(p, text_only(el), bold=True)
            dash(p)
            parts += 1
            state["after_bar"] = False
            continue

        # pictures ----------------------------------------------------------
        if el.name == "figure":
            if not state.get("after_bar"):
                ensure_blank()
            url, alt = image_url(el, page_url)
            if alt:
                b.run(para(), alt)
            if url:
                pictures_done += 1
                report.step(0.1 + 0.8 * pictures_done / max(1, len(figures)),
                            f"Downloading picture {pictures_done} of {len(figures)}")
                try:
                    data = (session or requests).get(url, headers=HEADERS, timeout=60).content
                    b.picture(para(), data, alt)
                except Exception as exc:
                    pictures_failed += 1
                    b.run(para(), f"[picture could not be downloaded: {url}] ({exc})")
                    report.log(f"   Picture {pictures_done} couldn't be added ({alt[:50] or url}): "
                               f"{type(exc).__name__} {exc}".rstrip())
            cap = el.find("figcaption")
            if cap:
                for cp in cap.find_all("p") or [cap]:
                    p = para()
                    b.inline(p, cp)
                    strip_leading_space(p)
                blank()
            state["after_bar"] = False
            continue

        # question lists ------------------------------------------------------
        if el.name == "ul":
            for item in el.find_all("p"):
                if not text_only(item):
                    continue
                p = para(indent=True)
                b.inline(p, item)
                strip_leading_space(p)
            blank()
            continue

        # paragraphs ----------------------------------------------------------
        if not text_only(el):
            continue
        if el.find("a", class_="pub-sjj"):
            if not state.get("after_bar"):
                ensure_blank()
            song_line(el)
            continue
        p_text = text_only(el)
        minutes = re.match(r"\(\d+\s*min\.?\)", p_text)
        # talk points: two or more plain paragraphs side by side under a part
        siblings = [x for x in el.parent.find_all("p", recursive=False)
                    if not re.match(r"\(\d+\s*min", text_only(x))]
        indent = (not minutes and len(siblings) >= 2 and not el.find("a", href=re.compile("jw.org/open"))
                  and "inlineStart" in " ".join(el.parent.get("class") or []))
        p = para(indent=indent)
        video = el.find("a", href=re.compile(r"jw\.org/open"))
        if video:
            # "Play the VIDEO" + bold italic title + the rest
            b.run(p, text_only(video) + " ", bold=True)
            video.decompose()
        b.inline(p, el)
        strip_leading_space(p)

    ensure_blank()
    for _ in range(4):
        blank()

    report.step(0.95, "Saving the Word file")
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / safe_filename(week)
    b.save(out_path)
    report.log(f"   {parts} parts, {scriptures} scriptures, "
               f"{pictures_done - pictures_failed} of {len(figures)} pictures")
    return out_path


# ------------------------------------------------------- the month page --
MONTH_NAMES = [None] + [calendar.month_name[i] for i in range(1, 13)]
MWB_ISSUES = ["january-february", "march-april", "may-june", "july-august",
              "september-october", "november-december"]
ROW_FILLS = ("#DAEEF3", "#E5DFEC")          # alternating row colours
MONTH_PAGE_BLANK_LINES = 30                  # blank lines below the table


def for_year(folder, year):
    """'...\\LCMM2027' -> '...\\LCMM2028' for a 2028 page (years 2020-2099 only,
    so 'Bible 2013' is left alone)."""
    return re.sub(r"20[2-9]\d", str(year), folder)


def parse_week_start(text, year):
    """'MARCH 29–APRIL 4, 2027', 'March 1-7' or the address slug
    'March-29-April-4-2027' -> the date of the Monday."""
    m = re.search(r"([A-Za-z]+)[\s-]+(\d{1,2})", clean(text))
    if not m:
        return None
    names = [n.lower() for n in calendar.month_name]
    try:
        month = names.index(m.group(1).lower())
        y = re.search(r"(20\d\d)", text)
        return dt.date(int(y.group(1)) if y else year, month, int(m.group(2)))
    except (ValueError, AttributeError):
        return None


def week_label(monday):
    """'March 1-7' or 'March 29–April 4', as jw.org writes them."""
    sunday = monday + dt.timedelta(days=6)
    if sunday.month == monday.month:
        return f"{MONTH_NAMES[monday.month]} {monday.day}-{sunday.day}"
    return f"{MONTH_NAMES[monday.month]} {monday.day}–{MONTH_NAMES[sunday.month]} {sunday.day}"


def href_to(target, from_folder):
    """Link from a page in from_folder to target, relative when on the same
    drive (like '../../../Life & Ministry Meetings/LCMM2027/March 1-7.htm')."""
    try:
        rel = ntpath.relpath(target, from_folder)
        url = rel.replace("\\", "/")
    except ValueError:                        # another drive
        url = "file:///" + target.replace("\\", "/")
    return url.replace("%", "%25").replace(" ", "%20").replace("#", "%23")


def find_mwb_weeks(year, month, session, report):
    """{monday: label} for the workbook weeks starting in this month."""
    slug = f"{MWB_ISSUES[(month - 1) // 2]}-{year}-mwb"
    url = f"https://www.jw.org/en/library/jw-meeting-workbook/{slug}/"
    report.step(0.05, f"Reading the workbook {slug}")
    try:
        html = fetch(url, session).text
    except Exception as exc:
        report.log(f"   The workbook issue {slug} couldn't be read ({exc}).")
        return {}
    weeks = {}
    for link in article_links(html, url):
        m = re.search(r"Meeting-Schedule-for-([A-Za-z]+)-(\d+)-(?:([A-Za-z]+)-)?(\d+)-(20\d\d)", link)
        if not m:
            continue
        monday = parse_week_start(f"{m.group(1)} {m.group(2)} {m.group(5)}", year)
        if monday and monday.month == month:
            weeks[monday] = week_label(monday)
    return weeks


def find_watchtower_weeks(year, month, mondays, session, report):
    """{monday: 'MARCH 1-7, 2027 - Title'} from the study editions (normally the
    issue two months earlier)."""
    found = {}
    for back in (2, 1, 3, 4):
        if all(d in found for d in mondays):
            break
        m, y = month - back, year
        while m < 1:
            m, y = m + 12, y - 1
        slug = f"watchtower-study-{MONTH_NAMES[m].lower()}-{y}"
        url = f"https://www.jw.org/en/library/magazines/{slug}/"
        report.step(0.1 + 0.15 * back, f"Looking through the Watchtower {MONTH_NAMES[m]} {y}")
        try:
            html = fetch(url, session).text
        except Exception:
            continue
        for link in article_links(html, url):
            try:
                page = fetch(link, session).text
            except Exception:
                continue
            soup = BeautifulSoup(page, "html.parser")
            date = soup.find(class_="contextTtl")
            if not date or not soup.find("p", class_="qu"):
                continue
            monday = parse_week_start(date.get_text(), year)
            if monday in mondays:
                found[monday] = article_heading(page)
    return found


def read_public_talks(path):
    """Public Talk lines you typed into an existing month page, by week."""
    talks = {}
    try:
        raw = Path(path).read_bytes()
    except OSError:
        return talks
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        m = re.search(rb"charset=([\w-]+)", raw[:2000])
        text = raw.decode(m.group(1).decode() if m else "cp1252", errors="replace")
    soup = BeautifulSoup(text, "html.parser")
    for i, row in enumerate(soup.find_all("tr")):
        cells = row.find_all("td")
        if len(cells) < 2:
            continue
        lines = [" ".join(clean(p.get_text()).split()) for p in cells[1].find_all("p")]
        talk = next((t for t in lines if t.lower().startswith("public talk")), None)
        if talk:
            talks[("row", i)] = talk
            start = parse_week_start(" ".join(cells[0].get_text().split()), 2000)
            if start:
                talks[(start.month, start.day)] = talk
    return talks


def make_month_page(year, month, out_dir, out_mwb, month_dir, session=None, report=QUIET):
    """'March 2027.htm': a row per week with the date, the Life and Christian
    Ministry Meeting, the Public Talk line and the Watchtower study article."""
    session = session or requests.Session()
    first = dt.date(year, month, 1)
    mondays = [first + dt.timedelta(days=i) for i in range(calendar.monthrange(year, month)[1])
               if (first + dt.timedelta(days=i)).weekday() == 0]
    title = f"{MONTH_NAMES[month]} {year}"
    report.log(f"Month page: {title} ({len(mondays)} weeks)")
    mwb = find_mwb_weeks(year, month, session, report)
    wt = find_watchtower_weeks(year, month, mondays, session, report)

    month_dir = for_year(str(month_dir), year)      # ...\\Months\\2027 -> ...\\Months\\2028
    mwb_dir = for_year(str(out_mwb), year)
    wt_dir = for_year(str(out_dir), year)
    path = Path(month_dir) / f"{title}.htm"
    talks = read_public_talks(path)
    if talks:
        report.log(f"   Keeping the Public Talk lines from your existing {path.name}")

    esc = lambda t: htmlmod.escape(t, quote=True)
    span = "<span style='font-size:15.0pt;font-family:\"Arial\",sans-serif;color:black'>"
    para = "<p class=MsoNormal style='margin-bottom:0cm;line-height:normal'>"
    rows, missing = [], []
    for i, monday in enumerate(mondays):
        fill = ROW_FILLS[i % 2]
        top = "" if i == 0 else "border-top:none;"
        label = mwb.get(monday) or week_label(monday)
        lines = []
        if monday in mwb:
            target = mwb_dir.rstrip("\\") + "\\" + doc_name(label) + ".htm"
            if not Path(target).exists():
                missing.append(target)
            lines.append(f'<a href="{esc(href_to(target, month_dir))}">Life &amp; Christian Ministry Meeting</a>')
        else:
            lines.append("Memorial" if month in (3, 4) else "No midweek meeting this week")
        talk = (talks.get((monday.month, monday.day)) or talks.get(("row", i)) or "Public Talk –")
        lines.append(esc(talk))
        if monday in wt:
            target = wt_dir.rstrip("\\") + "\\" + doc_name(wt[monday]) + ".htm"
            if not Path(target).exists():
                missing.append(target)
            lines.append(f'<a href="{esc(href_to(target, month_dir))}">Watchtower – {esc(wt[monday])}</a>')
        else:
            lines.append("Watchtower –")
            report.log(f"   No Watchtower study article found for {label}.")
        right = "".join(f"\n  {para}{span}{ln}</span></p>" for ln in lines)
        rows.append(f""" <tr>
  <td width=132 valign=top style='width:98.7pt;border:solid windowtext 1.0pt;
  {top}background:{fill};padding:0cm 5.4pt 0cm 5.4pt'>
  {para}<b>{span}{esc(label)}</span></b></p>
  </td>
  <td width=592 valign=top style='width:443.7pt;border:solid windowtext 1.0pt;
  border-left:none;{top}background:{fill};padding:0cm 5.4pt 0cm 5.4pt'>{right}
  </td>
 </tr>""")

    blank = f"{para}<span style='font-size:15.0pt;font-family:\"Arial\",sans-serif'>&nbsp;</span></p>"
    page = f"""<html>

<head>
<meta http-equiv=Content-Type content="text/html; charset=windows-1252">
<meta name=Generator content="Meeting Workbook &amp; Watchtower Builder">
<title>{esc(title)}</title>
<style>
<!--
p.MsoNormal, li.MsoNormal, div.MsoNormal
	{{margin-top:0cm;
	margin-right:0cm;
	margin-bottom:10.0pt;
	margin-left:0cm;
	line-height:115%;
	font-size:11.0pt;
	font-family:"Calibri",sans-serif;}}
a:link, span.MsoHyperlink
	{{color:blue;
	text-decoration:underline;}}
@page WordSection1
	{{size:595.3pt 841.9pt;
	margin:21.3pt 35.35pt 72.0pt 1.0cm;}}
div.WordSection1
	{{page:WordSection1;}}
-->
</style>

</head>

<body bgcolor="#{PAGE_COLOUR or 'FFFFFF'}" lang=EN-GB link=blue vlink=purple style='word-wrap:
break-word'>

<div class=WordSection1>

{para}<b><span style='font-size:15.0pt;font-family:"Arial",sans-serif'>{esc(title)}</span></b></p>

{blank}

<table class=MsoNormalTable border=0 cellspacing=0 cellpadding=0
 style='border-collapse:collapse'>
{chr(10).join(rows)}
</table>

{(chr(10) + chr(10)).join([blank] * MONTH_PAGE_BLANK_LINES)}

</div>

</body>

</html>
"""
    report.step(0.95, f"Saving {path.name}")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(page.encode("cp1252", errors="xmlcharrefreplace"))
    report.log(f"   {len(mwb)} meetings and {len(wt)} Watchtower articles linked for {len(mondays)} weeks")
    for t in missing:
        report.log(f"   Not made yet (link added anyway): {t}")
    return path


# ------------------------------------------------------------- the PDF --
def issue_of(url):
    """('w', '202701', 'Watchtower January 2027') or ('mwb', '202703',
    'Meeting Workbook March-April 2027') from an article, week or issue address."""
    names = [n.lower() for n in calendar.month_name]
    m = re.search(r"watchtower-study-([a-z]+)-(20\d\d)", url or "")
    if m and m.group(1) in names:
        mo = names.index(m.group(1))
        return "w", f"{m.group(2)}{mo:02d}", f"Watchtower {MONTH_NAMES[mo]} {m.group(2)}"
    m = re.search(r"([a-z]+)-([a-z]+)-(20\d\d)-mwb", url or "")
    if m and m.group(1) in names and m.group(2) in names:
        mo = names.index(m.group(1))
        return ("mwb", f"{m.group(3)}{mo:02d}",
                f"Meeting Workbook {MONTH_NAMES[mo]}-{MONTH_NAMES[names.index(m.group(2))]} {m.group(3)}")
    return None


def download_pdf(url, out_dir, mwb_dir, session, report, done, fmt="PDF"):
    """Fetch the PDF (or EPUB) of the issue this address belongs to, once per issue."""
    info = issue_of(url)
    if not info:
        report.log(f"   No {fmt}: this address doesn't show which magazine issue it is.")
        return None
    pub, issue, name = info
    if (pub, issue, fmt) in done:
        return None
    done.add((pub, issue, fmt))
    ext = "." + fmt.lower()
    folder = Path(mwb_dir if pub == "mwb" else out_dir)
    api = (f"https://b.jw-cdn.org/apis/pub-media/GETPUBMEDIALINKS?output=json&fileformat={fmt}"
           f"&alllangs=0&langwritten=E&txtCMSLang=E&pub={pub}&issue={issue}")
    try:
        files = session.get(api, headers=HEADERS, timeout=30).json()["files"]["E"][fmt]
        f = next((x for x in files if x.get("title") == "Regular"), files[0])
        link, size = f["file"]["url"], int(f.get("filesize") or 0)
    except Exception as exc:
        report.log(f"   The {fmt} of the {name} couldn't be found on jw.org ({exc}).")
        return None
    path = folder / f"{name}{ext}"
    if path.exists() and size and path.stat().st_size == size:
        report.log(f"   {fmt} already there: {path.name}")
        return path
    report.step(0.99, f"Downloading the {fmt} ({size // 1024:,} KB)")
    try:
        r = session.get(link, headers=HEADERS, timeout=120)
        r.raise_for_status()
        folder.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(ext + ".part")
        tmp.write_bytes(r.content)
        tmp.replace(path)
    except Exception as exc:
        report.log(f"   The {fmt} couldn't be downloaded ({exc}).")
        return None
    if report.machine:
        print(f"PDF\t{path}", flush=True)
    report.log(f"   {fmt} saved: {path.name}")
    return path


# ---------------------------------------------- the Contents "Meetings" row --
def month_label(year, month):
    """Your labels: 'Jan 27' for January, short names for long months
    (Feb, Sept, Oct, Nov, Dec), full names for short ones (March, April, ... July)."""
    name = MONTH_NAMES[month]
    if month == 1:
        return f"Jan {year % 100:02d}"
    if month == 9:
        return "Sept"
    return name if len(name) <= 5 else name[:3]


def update_contents(path, month_dir, start=None, report=QUIET, backup_dir=None):
    """Roll the 'Meetings' row of your Contents document on so it starts with
    this month: each cell keeps its look; only the month name and the link to
    '<Months>\\<year>\\<Month year>.htm' change. Returns the list of months."""
    import shutil
    import zipfile
    path = Path(path)
    start = start or dt.date.today().replace(day=1)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
        infos = {i.filename: i for i in z.infolist()}
    doc = parts["word/document.xml"].decode("utf-8")
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    rel_target = dict(re.findall(r'Id="([^"]+)"[^>]*?Target="([^"]+)"', rels))

    # the table holding "Meetings", and its row of months
    i = doc.find(">Meetings<")
    if i < 0:
        raise RuntimeError("No table headed 'Meetings' was found in that document.")
    t0 = doc.rfind("<w:tbl>", 0, i)
    t1 = doc.find("</w:tbl>", i)
    table = doc[t0:t1]
    rows = list(re.finditer(r"<w:tr[ >].*?</w:tr>", table, re.S))
    month_row = next((r for r in rows if "<w:hyperlink" in r.group(0)), None)
    if not month_row:
        raise RuntimeError("The Meetings table has no row of month links.")
    row = month_row.group(0)
    cells = list(re.finditer(r"<w:tc>.*?</w:tc>", row, re.S))

    # what each cell shows now, so your own labels (and column widths) are kept
    # for months still there
    labels, widths = {}, {}
    grid = re.search(r"<w:tblGrid>(.*?)</w:tblGrid>", table, re.S)
    cols = re.findall(r'<w:gridCol w:w="(\d+)"/>', grid.group(1)) if grid else []
    for k, c in enumerate(cells):
        h = re.search(r'<w:hyperlink r:id="([^"]+)"', c.group(0))
        tgt = rel_target.get(h.group(1), "") if h else ""
        m = re.search(r"([A-Za-z]+)(?:%20| )(20\d\d)\.htm", tgt)
        first_t = re.search(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", c.group(0))
        if m and first_t and m.group(1).lower() in [n.lower() for n in calendar.month_name if n]:
            mo = [n.lower() for n in calendar.month_name].index(m.group(1).lower())
            labels[(int(m.group(2)), mo)] = first_t.group(1)
            if len(cols) == len(cells):
                widths[(int(m.group(2)), mo)] = int(cols[k])

    months = []
    y, mo = start.year, start.month
    for _ in cells:
        months.append((y, mo))
        mo += 1
        if mo > 12:
            y, mo = y + 1, 1

    next_id = [max([int(x) for x in re.findall(r'Id="rId(\d+)"', rels)] + [0]) + 1]
    new_rels = []

    def new_rel(target):
        rid = f"rId{next_id[0]}"
        next_id[0] += 1
        new_rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{htmlmod.escape(target, quote=True)}" TargetMode="External"/>')
        return rid

    new_cells = []
    for c, (y, mo) in zip(cells, months):
        cell = c.group(0)
        label = labels.get((y, mo)) or month_label(y, mo)
        target = file_url(for_year(str(month_dir), y), f"{MONTH_NAMES[mo]} {y}.htm")
        rid = new_rel(target)
        cell = re.sub(r'(<w:hyperlink r:id=")[^"]+(")', lambda m: m.group(1) + rid + m.group(2), cell, count=1)
        h0 = cell.find("<w:hyperlink")
        cell = cell[:h0] + re.sub(r"(<w:t(?: [^>]*)?>)[^<]*(</w:t>)",
                                  lambda m: m.group(1) + htmlmod.escape(label) + m.group(2),
                                  cell[h0:], count=1)
        new_cells.append(cell)
        report.log(f"   {label:7} -> {MONTH_NAMES[mo]} {y}.htm")

    new_row = row[:cells[0].start()] + "".join(
        nc + row[cells[k].end():cells[k + 1].start()] if k + 1 < len(cells) else nc
        for k, nc in enumerate(new_cells)) + row[cells[-1].end():]
    table = table[:month_row.start()] + new_row + table[month_row.end():]
    if len(cols) == len(cells):
        # each month keeps its column width; a new month gets the width of one
        # with a label as long, or a width worked out from its length
        def width_for(y, mo):
            if (y, mo) in widths:
                return widths[(y, mo)]
            label = labels.get((y, mo)) or month_label(y, mo)
            same = [w for (yy, mm), w in widths.items()
                    if len(labels.get((yy, mm), "")) == len(label)]
            return max(same) if same else 520 + 80 * len(label)
        new_grid = "".join(f'<w:gridCol w:w="{width_for(y, mo)}"/>' for y, mo in months)
        table = table.replace(grid.group(1), new_grid, 1)
    doc = doc[:t0] + table + doc[t1:]
    rels = rels.replace("</Relationships>", "".join(new_rels) + "</Relationships>")

    # keep a copy of the document as it was, then write the new one
    if backup_dir:
        Path(backup_dir).mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, Path(backup_dir) / f"{path.stem} before {dt.datetime.now():%Y-%m-%d %H%M}{path.suffix}")
    tmp = path.with_name(path.stem + ".updating" + path.suffix)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            if name == "word/document.xml":
                data = doc.encode("utf-8")
            elif name == "word/_rels/document.xml.rels":
                data = rels.encode("utf-8")
            z.writestr(infos[name], data)
    try:
        tmp.replace(path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"{path.name} is open in Word - close it and try again.")
    return months


# ------------------------------------------------------------ Single page --
# One page from jw.org or wol.jw.org, in your study layout, with a link to it
# added to a section of your Contents document.

# Bible book names and abbreviations as wol.jw.org prints them -> book number
_BOOK_NAMES = {}
for _n, _names in enumerate([
        None, "genesis gen ge", "exodus ex exod", "leviticus lev le", "numbers num nu",
        "deuteronomy deut de", "joshua josh jos", "judges judg jg", "ruth ru",
        "1samuel 1sam 1sa", "2samuel 2sam 2sa", "1kings 1ki 1kgs", "2kings 2ki 2kgs",
        "1chronicles 1chron 1ch", "2chronicles 2chron 2ch", "ezra ezr", "nehemiah neh ne",
        "esther esth es", "job", "psalms psalm ps", "proverbs prov pr", "ecclesiastes eccl eccles ec",
        "songofsolomon songofsongs song ca sol", "isaiah isa", "jeremiah jer", "lamentations lam la",
        "ezekiel ezek eze", "daniel dan da", "hosea hos ho", "joel joe", "amos am", "obadiah obad ob",
        "jonah jon", "micah mic", "nahum nah na", "habakkuk hab", "zephaniah zeph zep",
        "haggai hag", "zechariah zech zec", "malachi mal", "matthew matt mt", "mark mr",
        "luke lu", "john joh", "acts ac", "romans rom ro", "1corinthians 1cor 1co",
        "2corinthians 2cor 2co", "galatians gal ga", "ephesians eph", "philippians phil php",
        "colossians col", "1thessalonians 1thess 1th", "2thessalonians 2thess 2th",
        "1timothy 1tim 1ti", "2timothy 2tim 2ti", "titus tit", "philemon philem phm",
        "hebrews heb", "james jas", "1peter 1pet 1pe", "2peter 2pet 2pe", "1john 1jo",
        "2john 2jo", "3john 3jo", "jude", "revelation rev re"]):
    if _names:
        for _k in _names.split():
            _BOOK_NAMES[_k] = _n


def book_number(name):
    """'2 Tim.', 'COL.', 'Philippians' -> 55, 51, 50 (None if it isn't a Bible book)."""
    return _BOOK_NAMES.get(re.sub(r"[\s. ]", "", name).lower())


def is_wol(url):
    return "wol.jw.org" in (url or "")


def normalize_wol(html):
    """Make a wol.jw.org page look like the same page on jw.org, so it is laid
    out the same way: scripture links get jw.org's verse codes, footnote letters
    and song numbers get jw.org's classes."""
    soup = BeautifulSoup(html, "html.parser")
    article = soup.find(id="article") or soup.find("article") or soup
    for block in article.find_all(["p", "li", "td", "h2", "h3", "figcaption"]):
        book = chapter = None                   # "Col. 3:15, 16" then a bare "17" runs on
        for a in block.find_all("a", class_="b"):
            text = clean(a.get_text())
            m = re.match(r"\s*((?:[1-3]\s?)?[A-Za-z][A-Za-z.\s]*?)\s*(\d+)(?::(\d+))?", text)
            if m and book_number(m.group(1)):
                book = book_number(m.group(1))
                if m.group(3):
                    chapter, verse = int(m.group(2)), int(m.group(3))
                elif book in ONE_CHAPTER_BOOKS:
                    chapter, verse = 1, int(m.group(2))
                else:
                    chapter, verse = int(m.group(2)), 1
            else:
                n = re.match(r"\s*(\d+)(?::(\d+))?", text)
                if not (n and book):
                    continue                     # "verse 12" with no book before it: plain text
                if n.group(2):
                    chapter, verse = int(n.group(1)), int(n.group(2))
                else:
                    verse = int(n.group(1))
                if chapter is None:
                    chapter = 1
            a["class"] = (a.get("class") or []) + ["jsBibleLink"]
            a["data-targetverses"] = f"{book:02d}{chapter:03d}{verse:03d}"
    for a in article.find_all("a", class_="fn"):
        a["class"] = (a.get("class") or []) + ["footnoteLink"]
        if a.get("data-fnid"):
            a["href"] = f"#footnote{a['data-fnid']}"
    for p in article.find_all("p", class_="pubRefs"):
        for a in p.find_all("a"):
            if re.match(r"\s*SONG\s+\d+", clean(a.get_text()), re.I):
                a["class"] = (a.get("class") or []) + ["pub-sjj"]
    return str(soup)


def page_title(html):
    """The page's own title (its heading), without the week's dates."""
    soup = BeautifulSoup(html, "html.parser")
    article = soup.find(id="article") or soup.find("article") or soup
    h1 = article.find("h1")
    return clean(h1.get_text()).strip() if h1 else article_heading(html)


def _cell_text(cell):
    return clean("".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", cell))).strip()


def _contents_rows(doc):
    """Every table row of the Contents document as (table start, row match, [cell matches])."""
    for t in re.finditer(r"<w:tbl>.*?</w:tbl>", doc, re.S):
        for r in re.finditer(r"<w:tr[ >].*?</w:tr>", t.group(0), re.S):
            cells = list(re.finditer(r"<w:tc>.*?</w:tc>", r.group(0), re.S))
            yield t, r, cells


def contents_sections(path):
    """The section names down the left of your Contents document (Bible, Elders,
    Ministry, Research ...): first cells with words but no link. Meetings is
    left out - its months are kept up to date on the Month page tab."""
    import zipfile
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode("utf-8")
    out = []
    for _, r, cells in _contents_rows(doc):
        if len(cells) < 2:
            continue
        first = cells[0].group(0)
        name = _cell_text(first)
        if name and "<w:hyperlink" not in first and name.lower() != "meetings" and name not in out:
            out.append(name)
    return out


def add_to_contents(path, section, label, target, report=QUIET, backup_dir=None):
    """Put a link to target (a .htm page) in the first empty cell of the section
    of your Contents document, with the same look as the section's other links.
    If the section has no empty cell, a new row is added at its end."""
    import shutil
    import zipfile
    path, target = Path(path), Path(target)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
        infos = {i.filename: i for i in z.infolist()}
    doc = parts["word/document.xml"].decode("utf-8")
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")

    # the address, written the way your Contents document writes its others:
    # just the name for a page in the same folder, otherwise the full path
    if target.parent.resolve() == path.parent.resolve():
        href = target.name.replace(" ", "%20")
    else:
        href = str(target)
    # already there?
    def norm(h):
        return re.sub(r"^file:/*", "", h.replace("%20", " ")).replace("/", "\\").lower()
    for t in re.findall(r'Target="([^"]+)"', rels):
        tt = norm(htmlmod.unescape(t))
        if tt == norm(href) or tt.endswith("\\" + target.name.lower()) and tt == norm(str(target)):
            report.log(f"   {target.name} is already linked from {path.name} - nothing added.")
            return False

    # the section: its heading row, then the rows below with an empty first cell
    rows = list(_contents_rows(doc))
    start = next((k for k, (_, r, cells) in enumerate(rows)
                  if len(cells) >= 2 and _cell_text(cells[0].group(0)).lower() == section.lower()), None)
    if start is None:
        raise RuntimeError(f"There is no section called '{section}' in {path.name}.")
    tbl = rows[start][0]
    sec = [rows[start]]
    for t, r, cells in rows[start + 1:]:
        if t.start() != tbl.start() or not cells or _cell_text(cells[0].group(0)):
            break
        sec.append((t, r, cells))

    # the look of the section's links: a cell with one link in it
    template = None
    for _, r, cells in sec:
        for c in cells[1:]:
            ps = re.findall(r"<w:p[ >].*?</w:p>", c.group(0), re.S)
            pl = [x for x in ps if "<w:hyperlink" in x]
            if len(pl) == 1 and len(re.findall(r"<w:hyperlink", pl[0])) == 1:
                template = pl[0]
                break
        if template:
            break
    rid = "rId%d" % (max([int(x) for x in re.findall(r'Id="rId(\d+)"', rels)] + [0]) + 1)
    esc = htmlmod.escape
    if template:
        ppr = re.search(r"<w:pPr>.*?</w:pPr>", template, re.S)
        inner = re.search(r"<w:hyperlink[^>]*>(.*?)</w:hyperlink>", template, re.S).group(1)
        run = re.search(r"<w:r[ >].*?</w:r>", inner, re.S).group(0)
        rpr = re.search(r"<w:rPr>.*?</w:rPr>", run, re.S)
        new_p = ("<w:p>" + (ppr.group(0) if ppr else "") + f'<w:hyperlink r:id="{rid}" w:history="1"><w:r>'
                 + (rpr.group(0) if rpr else '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>')
                 + f'<w:t xml:space="preserve">{esc(label)}</w:t></w:r></w:hyperlink></w:p>')
    else:
        new_p = (f'<w:p><w:hyperlink r:id="{rid}" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>'
                 f'<w:t xml:space="preserve">{esc(label)}</w:t></w:r></w:hyperlink></w:p>')

    def fill(cell_xml):
        tcpr = re.search(r"<w:tcPr>.*?</w:tcPr>", cell_xml, re.S)
        return "<w:tc>" + (tcpr.group(0) if tcpr else "") + new_p + "</w:tc>"

    def empty(cell_xml):
        tcpr = re.search(r"<w:tcPr>.*?</w:tcPr>", cell_xml, re.S)
        ppr = re.search(r"<w:pPr>.*?</w:pPr>", cell_xml, re.S)
        return "<w:tc>" + (tcpr.group(0) if tcpr else "") + "<w:p>" + (ppr.group(0) if ppr else "") + "</w:p></w:tc>"

    def is_empty(cell_xml):
        return not _cell_text(cell_xml) and "<w:hyperlink" not in cell_xml and "<w:drawing" not in cell_xml

    t0 = tbl.start()
    table = tbl.group(0)
    placed = False
    # a box in the section with these words already (e.g. "Bible Phrase" made before the
    # page went into a list): point it at the new target instead of adding another box
    for _, r, cells in sec:
        for c in cells[1:]:
            cx = c.group(0)
            if "<w:hyperlink" in cx and _cell_text(cx).lower() == label.strip().lower():
                new_c = re.sub(r'(<w:hyperlink[^>]*?r:id=")[^"]+(")', lambda m: m.group(1) + rid + m.group(2), cx)
                row = r.group(0)
                table = table[:r.start()] + row[:c.start()] + new_c + row[c.end():] + table[r.end():]
                placed = "retarget"
                break
        if placed:
            break
    for _, r, cells in ([] if placed else sec):
        for c in cells[1:]:
            if is_empty(c.group(0)):
                row = r.group(0)
                new_row = row[:c.start()] + fill(c.group(0)) + row[c.end():]
                table = table[:r.start()] + new_row + table[r.end():]
                placed = True
                break
        if placed:
            break
    if not placed:
        # a new row like the section's last one, empty, with the link in its first link cell
        _, r, cells = sec[-1]
        row = r.group(0)
        parts_row, pos = [], 0
        for k, c in enumerate(cells):
            parts_row.append(row[pos:c.start()])
            parts_row.append(fill(c.group(0)) if k == 1 else empty(c.group(0)))
            pos = c.end()
        parts_row.append(row[pos:])
        new_row = re.sub(r'\s(?:w14:paraId|w14:textId|w:rsid\w*)="[^"]*"', "", "".join(parts_row))
        table = table[:r.end()] + new_row + table[r.end():]
    doc = doc[:t0] + table + doc[t0 + len(tbl.group(0)):]
    rels = rels.replace("</Relationships>",
                        f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                        f'Target="{htmlmod.escape(href, quote=True)}" TargetMode="External"/></Relationships>')

    if backup_dir:
        Path(backup_dir).mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, Path(backup_dir) / f"{path.stem} before {dt.datetime.now():%Y-%m-%d %H%M}{path.suffix}")
    tmp = path.with_name(path.stem + ".updating" + path.suffix)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            if name == "word/document.xml":
                data = doc.encode("utf-8")
            elif name == "word/_rels/document.xml.rels":
                data = rels.encode("utf-8")
            z.writestr(infos[name], data)
    try:
        tmp.replace(path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"{path.name} is open in Word - close it and try again.")
    if placed == "retarget":
        report.log(f"   '{label}' in the {section} section of {path.name} now opens {target.name}")
    else:
        report.log(f"   Added '{label}' to the {section} section of {path.name}"
                   + ("" if placed else " (in a new row)"))
    return True


def _sort_key(text):
    """Alphabetical order for a list: no quote marks, capitals or a leading "The"."""
    t = re.sub(r"[\u201c\u201d\u2018\u2019\"'(]", "", clean(text)).strip().lower()
    return re.sub(r"^(the|a|an)\s+", "", t)


def add_to_toc(toc_path, title, text, href, opts, report=QUIET):
    """Add a link (text -> href) to a list page such as "Bible Phrase-TOC", in
    alphabetical order among its links. The page is made if it isn't there yet.
    Anything else on it (your own headings, notes or formatting) is kept."""
    import copy
    from urllib.parse import unquote
    toc_path = Path(toc_path)
    if not toc_path.exists():
        b = DocBuilder(opts.get("links", True), opts.get("bible_dir", BIBLE_DIR), opts.get("song_dir", SONG_DIR))
        b.run(b.para(), title, bold=True)
        b.blank()
        b.link(b.para(), text, url=href)
        toc_path.parent.mkdir(parents=True, exist_ok=True)
        b.save(toc_path)
        report.log(f"   Made the list page {toc_path.name} with '{text}'")
        return True
    doc = Document(str(toc_path))
    rels = doc.part.rels
    links = []
    for para in doc.paragraphs:
        hl = para._p.findall(qn("w:hyperlink"))
        if len(hl) == 1 and hl[0].get(qn("r:id")) in rels:
            target = rels[hl[0].get(qn("r:id"))].target_ref
            words = "".join(t.text or "" for t in hl[0].iter(qn("w:t")))
            links.append((para, words, target))
    same = lambda a, b: unquote(a).replace("\\", "/").split("/")[-1].lower() == unquote(b).split("/")[-1].lower()
    if any(same(t, href) for _, _, t in links):
        report.log(f"   {href} is already in {toc_path.name} - nothing added.")
        return False
    rid = doc.part.relate_to(href, RT.HYPERLINK, is_external=True)
    if links:
        new_p = copy.deepcopy(links[0][0]._p)
        hl = new_p.find(qn("w:hyperlink"))
        hl.set(qn("r:id"), rid)
        for k in list(hl.attrib):
            if k.endswith("}anchor"):
                del hl.attrib[k]
        ts = list(new_p.iter(qn("w:t")))
        ts[0].text = text
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in ts[1:]:
            t.text = ""
        after = [p for p, w, _ in links if _sort_key(w) > _sort_key(text)]
        if after:
            after[0]._p.addprevious(new_p)
        else:
            links[-1][0]._p.addnext(new_p)
    else:
        b = DocBuilder(opts.get("links", True))
        para = doc.add_paragraph()
        h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid)
        r = OxmlElement("w:r"); rpr = OxmlElement("w:rPr"); rs = OxmlElement("w:rStyle"); rs.set(qn("w:val"), "Hyperlink")
        rpr.append(rs); r.append(rpr); t = OxmlElement("w:t"); t.text = text; r.append(t); h.append(r); para._p.append(h)
    try:
        doc.save(str(toc_path))
    except PermissionError:
        raise RuntimeError(f"{toc_path.name} is open in Word - close it and try again.")
    report.log(f"   Added '{text}' to {toc_path.name}, in alphabetical order")
    return True


def make_page(url, page_dir, opts, name=None, session=None, report=QUIET,
              contents=None, section=None, label=None, backup_dir=None, toc=None):
    """One page from jw.org or wol.jw.org as a Word file in your study layout,
    and (if contents and section are given) a link to it in your Contents document."""
    session = session or requests.Session()
    report.step(0.02, "Downloading the page")
    page = fetch(url, session).text
    if is_wol(url):
        page = normalize_wol(page)
    title = page_title(page)
    name = (name or "").strip()
    name = book_name(name) if name else book_name(title)
    study = is_study_article(page)
    folder = Path(page_dir or ".")
    report.log(f"Page: {title}" + (" (a study article)" if study else ""))
    path = convert(page, url, folder, session=session, report=report, book=not study, name=name, **opts)
    report.saved(path, title, url)
    htm = Path(path).with_suffix(".htm")
    link_words = (label or "").strip() or title
    toc = (toc or "").strip()
    if toc:
        # the page goes in its list page; the Contents page links the list
        report.step(0.95, f"Adding it to {toc}-TOC")
        toc_path = folder / (doc_name(toc) + "-TOC.docx")
        if add_to_toc(toc_path, toc, title, htm.name, opts, report):
            report.saved(toc_path, f"{toc} - contents", url)
        htm = toc_path.with_suffix(".htm")
        link_words = (label or "").strip() or toc
    if contents and section:
        report.step(0.97, "Adding the link to your Contents page")
        if add_to_contents(contents, section, link_words, htm, report, backup_dir):
            if report.machine:
                print(f"CONTENTS\t{contents}\t{section}", flush=True)
    return path


# --------------------------------------------------------- Create a Book --
def book_chapters(url, session, report):
    """(title, [chapter addresses]) from a book's contents page on jw.org, in
    order. Pages that are themselves lists (sections) are opened one level down."""
    base = url.split("#")[0].rstrip("/") + "/"
    html = fetch(base, session).text
    soup = BeautifulSoup(html, "html.parser")
    h1 = soup.find("h1")
    title = clean(h1.get_text()).strip() if h1 else base.rstrip("/").rsplit("/", 1)[-1]
    first = article_links(html, base)
    chapters, seen = [], set()
    for i, link in enumerate(first):
        report.step(0.02 + 0.08 * i / max(1, len(first)), f"Reading the contents ({i + 1} of {len(first)})")
        if link in seen:
            continue
        seen.add(link)
        try:
            page = fetch(link, session).text
        except Exception:
            continue
        ps = BeautifulSoup(page, "html.parser")
        art = ps.find(id="article")
        paras = art.find_all("p") if art else []
        subs = [l for l in article_links(page, link) if l not in seen]
        if art and len(paras) >= 5 or not subs:
            chapters.append((link, page))
        else:                                   # a section: its lessons are one level down
            for sub in subs:
                seen.add(sub)
                try:
                    chapters.append((sub, fetch(sub, session).text))
                except Exception:
                    pass
    return title, chapters


def read_numbers(path):
    """Your numbered list, one per line, e.g.
        ijwbv article 31 Philippians 4:8—“Whatever Things Are True, ...”
    -> {'philippians-4-8': (31, 'Philippians 4:8—“Whatever ...”')}, keyed by the
    Bible reference as jw.org writes it in the page address."""
    out = {}
    try:
        lines = Path(path).read_text(encoding="utf-8-sig").splitlines()
    except UnicodeDecodeError:
        lines = Path(path).read_text(encoding="cp1252").splitlines()
    for line in lines:
        m = re.match(r"^\s*\S+\s+\D*?(\d+)\s+(.*\S)", clean(line))
        if m:
            out[ref_slug(m.group(2))] = (int(m.group(1)), m.group(2))
    return out


def ref_slug(title):
    """'Philippians 4:6, 7—“Do Not ...”' or 'Philippians 4:6, 7 Explained' -> 'philippians-4-6-7'."""
    ref = re.split(r"—|\s+Explained\b", clean(title))[0]
    return re.sub(r"[^a-z0-9]+", "-", ref.lower()).strip("-")


def numbered_name(link, page, numbers):
    """('Article 31 - Philippians 4.8—...', 31) when the page is in your numbered list."""
    if not numbers:
        return None, None
    slug = link.rstrip("/").rsplit("/", 1)[-1].lower()
    hit = numbers.get(slug) or numbers.get(ref_slug(article_heading(page)))
    if not hit:                                # e.g. 'matthew-11-28' for "Matthew 11:28-30"
        longer = [k for k in numbers if k.startswith(slug + "-")]
        hit = numbers[longer[0]] if len(longer) == 1 else None
    if not hit:
        return None, None
    n, title = hit
    return book_name(f"Article {n} - " + title.replace(":", ".")), n


def numbered_title(link, page, numbers):
    """'Article 31 - Philippians 4:8—...' for the contents page (a colon is fine there)."""
    slug = link.rstrip("/").rsplit("/", 1)[-1].lower()
    hit = numbers.get(slug) or numbers.get(ref_slug(article_heading(page)))
    if not hit:
        longer = [k for k in numbers if k.startswith(slug + "-")]
        hit = numbers[longer[0]] if len(longer) == 1 else None
    return f"Article {hit[0]} - {hit[1]}" if hit else None


def make_book(url, book_dir, code, opts, session=None, report=QUIET, replace=False, numbers=None):
    """Every chapter / lesson of a jw.org book as Word files laid out like your
    study documents, plus a contents page linking them all."""
    session = session or requests.Session()
    title, chapters = book_chapters(url, session, report)
    folder = Path(book_dir) if book_dir else Path(
        DocBuilder(song_dir=opts.get("song_dir", SONG_DIR)).books_dir) / doc_name(title)
    report.log(f"Book: {title} - {len(chapters)} chapters, saved in {folder}")
    if report.machine:
        print(f"BOOK\t{folder}\t{code}\t{title}", flush=True)
    if numbers:
        report.log(f"   Using your numbered list ({len(numbers)} entries)")
    made, skipped, toc = 0, 0, []
    for i, (link, page) in enumerate(chapters):
        heading = article_heading(page)
        name, number = numbered_name(link, page, numbers)
        if numbers and not name:
            report.log(f"   Not in your numbered list: {heading}")
        name = name or book_name(heading)
        toc.append((number if number is not None else 10 ** 6 + i,
                    (numbered_title(link, page, numbers) if number is not None else heading), name))
        report.lo, report.hi = 10 + 85 * i / max(1, len(chapters)), 10 + 85 * (i + 1) / max(1, len(chapters))
        if not replace and ((folder / f"{name}.docx").exists() or (folder / f"{name}.htm").exists()):
            skipped += 1
            report.log(f"   Already there, skipped: {name}")
            continue
        report.log(f"Chapter {i + 1} of {len(chapters)}: {heading}")
        path = convert(page, link, folder, session=session, report=report, book=True, name=name, **opts)
        made += 1
        report.saved(path, heading, link)

    # the contents page
    toc_name = doc_name(title) + "-TOC"
    toc_path = folder / f"{toc_name}.docx"
    if replace or not (toc_path.exists() or (folder / f"{toc_name}.htm").exists()):
        b = DocBuilder(opts.get("links", True), opts.get("bible_dir", BIBLE_DIR),
                       opts.get("song_dir", SONG_DIR))
        b.run(b.para(), title, bold=True)
        b.blank()
        for _, heading, name in sorted(toc):        # in your numbered order, if there is one
            b.link(b.para(), heading, url=name + ".htm")
        folder.mkdir(parents=True, exist_ok=True)
        b.save(toc_path)
        report.saved(toc_path, f"{title} - contents", url)
    else:
        report.log(f"   Contents page already there, kept: {toc_name}")
    report.log(f"   {made} chapters made, {skipped} already there")
    return folder


def article_links(html, page_url):
    """Article links on an issue's contents page."""
    soup = BeautifulSoup(html, "html.parser")
    base = page_url.rstrip("/") + "/"
    seen, out = set(), []
    for a in soup.find_all("a", href=True):
        url = urljoin(page_url, a["href"]).split("#")[0]
        if url.startswith(base) and url.rstrip("/") != page_url.rstrip("/") and url not in seen:
            seen.add(url)
            out.append(url)
    return out


def is_study_article(html):
    soup = BeautifulSoup(html, "html.parser")
    return soup.find("p", class_="qu") is not None


def run_workbook_issue(html, url, out_dir, opts, report, session):
    """Every week in a workbook issue (e.g. March-April 2027)."""
    weeks = [l for l in article_links(html, url) if "Meeting-Schedule" in l]
    if not weeks:
        raise RuntimeError("No workbook weeks were found at that address.")
    report.log(f"That's a workbook issue - making its {len(weeks)} weeks.")
    saved = []
    for i, link in enumerate(weeks):
        report.lo, report.hi = 100 * i / len(weeks), 100 * (i + 1) / len(weeks)
        page = fetch(link, session).text
        if not is_workbook_week(page):
            continue
        report.log(f"Week {i + 1} of {len(weeks)}: {workbook_heading(page)}")
        saved.append(convert_mwb(page, link, out_dir, session=session, report=report, **opts))
        report.saved(saved[-1], workbook_heading(page), link)
    return saved


def run(url, html_file, out_dir, opts, report=None, out_mwb=None):
    """Convert one article, or every study article in an issue.
    Workbook weeks go to out_mwb when it is given. Returns the saved files."""
    report = report or Reporter(False)
    mwb_dir = out_mwb or out_dir
    session = requests.Session()
    saved = []
    if html_file:
        report.step(0.02, f"Reading {Path(html_file).name}")
        html = Path(html_file).read_text(encoding="utf-8")
        if is_workbook_week(html):
            saved.append(convert_mwb(html, url or "https://www.jw.org/", mwb_dir,
                                     session=session, report=report, **opts))
            report.saved(saved[-1], workbook_heading(html))
            return saved
        saved.append(convert(html, url or "https://www.jw.org/", out_dir,
                             session=session, report=report, **opts))
        report.saved(saved[-1], article_heading(html))
        return saved

    if "/library/books/" in (url or "") or "/bible-teachings/bible-verses/" in (url or ""):
        raise RuntimeError("That is a book, not a magazine or workbook - use the Create a Book tab "
                           "so it is saved in the book's own folder.")
    report.step(0.01, "Downloading the page from jw.org")
    html = fetch(url, session).text
    if is_workbook_week(html):
        saved.append(convert_mwb(html, url, mwb_dir, session=session, report=report, **opts))
        report.saved(saved[-1], workbook_heading(html), url)
        return saved
    if "jw-meeting-workbook" in url:
        return run_workbook_issue(html, url, mwb_dir, opts, report, session)
    if is_study_article(html):
        saved.append(convert(html, url, out_dir, session=session, report=report, **opts))
        report.saved(saved[-1], article_heading(html), url)
        return saved

    # an issue page: convert every study article in it
    links = article_links(html, url)
    report.log(f"That's a magazine issue - checking its {len(links)} pages for study articles.")
    found = []
    for i, link in enumerate(links):
        report.step(0.1 * (i + 1) / max(1, len(links)), f"Looking through the issue ({i + 1} of {len(links)})")
        page = fetch(link, session).text
        if is_study_article(page):
            found.append((link, page))
    if not found:
        raise RuntimeError("No study articles were found at that address.")
    report.log(f"Found {len(found)} study articles.")
    for i, (link, page) in enumerate(found):
        report.lo, report.hi = 10 + 90 * i / len(found), 10 + 90 * (i + 1) / len(found)
        report.log(f"Article {i + 1} of {len(found)}: {article_heading(page)}")
        saved.append(convert(page, link, out_dir, session=session, report=report, **opts))
        report.saved(saved[-1], article_heading(page), link)
    return saved


def numbers_for(args):
    """--numbers, or '<code> numbers.txt' kept next to this program (e.g. ijwbv numbers.txt)."""
    path = args.numbers
    if not path and args.code:
        own = Path(__file__).resolve().parent / f"{args.code} numbers.txt"
        path = str(own) if own.exists() else None
    return read_numbers(path) if path else None


def main():
    try:                                    # keep dashes and quotes intact for the window
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("url", nargs="*", help="article or issue URLs on jw.org (one or more)")
    ap.add_argument("--html", help="convert a saved HTML file instead of downloading")
    ap.add_argument("--out", default=".", help="output folder (default: current folder)")
    ap.add_argument("--out-mwb", help="output folder for Meeting Workbook weeks (default: --out)")
    ap.add_argument("--no-links", action="store_true", help="no scripture/song hyperlinks")
    ap.add_argument("--bible-dir", default=BIBLE_DIR)
    ap.add_argument("--song-dir", default=SONG_DIR)
    ap.add_argument("--progress", action="store_true", help="progress lines for the window")
    ap.add_argument("--rules", help="settings file with your Book links rows")
    ap.add_argument("--try", dest="try_ref", help="show where a reference like 'gwt book 26 ¶1-6' links")
    ap.add_argument("--pdf", action="store_true", help="also download the issue's PDF")
    ap.add_argument("--epub", action="store_true", help="also download the issue's EPUB")
    ap.add_argument("--book", help="make every chapter of this jw.org book")
    ap.add_argument("--book-dir", help="where --book saves (default: Books\\<book title>)")
    ap.add_argument("--book-page", help="make one chapter of a book again (into --book-dir)")
    ap.add_argument("--numbers", help="a numbered list for the book, e.g. 'ijwbv article 31 Philippians 4:8...' per line")
    ap.add_argument("--code", default="", help="the book's abbreviation, e.g. gwt")
    ap.add_argument("--replace", action="store_true", help="--book: make chapters that are already there again")
    ap.add_argument("--month", help="make the month page, e.g. 2027-03")
    ap.add_argument("--contents", help="roll the Meetings row of this Contents .docx on to this month")
    ap.add_argument("--start", help="first month for --contents, e.g. 2026-12 (default: this month)")
    ap.add_argument("--backup-dir", help="where --contents keeps a copy of the document first")
    ap.add_argument("--month-dir", help="where month pages are saved")
    ap.add_argument("--page", help="make one page from jw.org or wol.jw.org in your study layout")
    ap.add_argument("--page-dir", help="where --page saves")
    ap.add_argument("--page-name", help="file name for --page (default: from the page's title)")
    ap.add_argument("--add-to", help="--page: your Contents .docx to add a link to")
    ap.add_argument("--section", help="--page: the Contents section for the link, e.g. Research")
    ap.add_argument("--label", help="--page: the link's words (default: the page's title)")
    ap.add_argument("--toc", help="--page: put the page in this list page, e.g. 'Bible Phrase' (Bible Phrase-TOC)")
    ap.add_argument("--list-sections", help="list the sections of this Contents .docx")
    ap.add_argument("--version", action="store_true", help="print the engine version")
    args = ap.parse_args()
    if args.version:
        print(f"VERSION\t{ENGINE_VERSION}")
        return
    report = Reporter(args.progress)
    if args.try_ref:
        b = DocBuilder(song_dir=args.song_dir, rules=load_rules(args.rules) if args.rules else [],
                       workbook=True)
        code = args.try_ref.split()[0].lower() if args.try_ref.split() else ""
        rule = b.rules.get(code)
        if not rule:
            report.log(f"There is no Book links row with the code '{code}'.")
            return
        target = b.rule_target(rule, args.try_ref)
        if not target:
            report.log("The File pattern needs a value this reference doesn't have "
                       "(e.g. {p} but there is no ¶). Nothing would be linked.")
            return
        folder, name, anchor = target
        path = b.folder_path(folder) + "\\" + name
        report.log(f"'{args.try_ref}' links to:")
        report.log(f"   {path}" + (f"#{anchor}" if anchor else "  (top of the page)"))
        report.log("   The page is there." if Path(path).exists() else "   That page is NOT there - check Folder and File.")
        if Path(path).exists() and rule.get("bookmark") and not anchor:
            report.log("   No matching bookmark was found in the page, so it opens at the top.")
        return
    if args.list_sections:
        try:
            for name in contents_sections(args.list_sections):
                print(f"SECTION\t{name}", flush=True)
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if args.page:
        try:
            opts = dict(links=not args.no_links, bible_dir=args.bible_dir, song_dir=args.song_dir,
                        rules=load_rules(args.rules) if args.rules else [])
            make_page(args.page, args.page_dir, opts, name=args.page_name, report=report,
                      contents=args.add_to, section=args.section, label=args.label,
                      backup_dir=args.backup_dir, toc=args.toc)
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if args.book_page:
        try:
            opts = dict(links=not args.no_links, bible_dir=args.bible_dir, song_dir=args.song_dir,
                        rules=load_rules(args.rules) if args.rules else [])
            page = fetch(args.book_page, requests.Session()).text
            nums = numbers_for(args)
            name, _ = numbered_name(args.book_page, page, nums)
            name = name or book_name(article_heading(page))
            path = convert(page, args.book_page, Path(args.book_dir or "."), report=report,
                           book=True, name=name, **opts)
            report.saved(path, article_heading(page), args.book_page)
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if args.book:
        try:
            opts = dict(links=not args.no_links, bible_dir=args.bible_dir, song_dir=args.song_dir,
                        rules=load_rules(args.rules) if args.rules else [])
            make_book(args.book, args.book_dir, args.code, opts, report=report, replace=args.replace,
                      numbers=numbers_for(args))
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if args.contents:
        try:
            st = None
            if args.start:
                y, mo = (int(x) for x in args.start.split("-"))
                st = dt.date(y, mo, 1)
            report.log(f"Updating the Meetings months in {Path(args.contents).name}:")
            months = update_contents(args.contents, args.month_dir or ".", st, report, args.backup_dir)
            (y1, m1), (y2, m2) = months[0], months[-1]
            report.saved(args.contents, f"Contents: {MONTH_NAMES[m1]} {y1} to {MONTH_NAMES[m2]} {y2}")
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if args.month:
        try:
            y, mo = (int(x) for x in args.month.split("-"))
            path = make_month_page(y, mo, args.out, args.out_mwb or args.out,
                                   args.month_dir or args.out, report=report)
            report.saved(path, f"{MONTH_NAMES[mo]} {y} (month page)")
        except Exception as exc:
            print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
            sys.exit(1)
        return
    if not args.url and not args.html:
        ap.error("give an article URL, an issue URL, or --html FILE")
    opts = dict(links=not args.no_links, bible_dir=args.bible_dir, song_dir=args.song_dir,
                rules=load_rules(args.rules) if args.rules else [])
    urls = args.url or [None]
    pdf_done = set()
    try:
        if args.html:
            run(urls[0], args.html, Path(args.out), opts, report,
                Path(args.out_mwb) if args.out_mwb else None)
        for n, url in enumerate(urls if not args.html else []):
            if len(urls) > 1:
                report.olo, report.ohi = 100 * n / len(urls), 100 * (n + 1) / len(urls)
                report.lo, report.hi = 0, 100
                report.log(f"Address {n + 1} of {len(urls)}: {url}")
            run(url, None, Path(args.out), opts, report,
                Path(args.out_mwb) if args.out_mwb else None)
            for fmt, wanted in (("PDF", args.pdf), ("EPUB", args.epub)):
                if wanted:
                    download_pdf(url, args.out, args.out_mwb or args.out, requests.Session(),
                                 report, pdf_done, fmt)
    except requests.HTTPError as exc:
        code = exc.response.status_code if exc.response is not None else "?"
        msg = (f"jw.org answered {code} for {exc.request.url if exc.request else 'that address'}. "
               "Check the address, or save the page in your browser (Ctrl+S) and use 'Use a saved page'.")
        print(f"ERROR\t{msg}" if args.progress else f"Error: {msg}", flush=True)
        sys.exit(1)
    except Exception as exc:
        print(f"ERROR\t{exc}" if args.progress else f"Error: {exc}", flush=True)
        sys.exit(1)


if __name__ == "__main__":
    main()
