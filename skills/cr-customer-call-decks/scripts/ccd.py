#!/usr/bin/env python3
"""C&R Customer Call Decks: build the per-carrier customer service decks for a new shop.

Commands (each prints a short report; JSON with --json):
  doctor                       check Drive for desktop, Parcel Help Desk shortcut, PowerPoint, python-pptx
  plan    --spec spec.json     resolve carrier folders and the newest source deck for each carrier
  build   --spec spec.json     copy + edit each deck into the staging folder, render previews, run checks
  export  --spec spec.json     export each built deck to PDF with Microsoft PowerPoint, check page counts
  publish --spec spec.json     create '<carrier folder>/<shop folder>/' in Parcel Help Desk, copy pptx + pdf
  check   --spec spec.json     re-run the checks on the staged decks

The spec (written by Claude from the Confluence integration page):
  {"shop": "Exampleshop", "shop_folder": "Exampleshop", "email": "TBA", "bundle": "professional",
   "logo": "/abs/path/logo.png", "logo_transparency": 60, "keep_returns": false,
   "carriers": [{"carrier": "bpost", "country": "BE"}, ...]}

Nothing is written to Google Drive before `publish`, and `publish` never overwrites
an existing file unless --overwrite is given.
"""
from __future__ import annotations

import argparse
import copy
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from dataclasses import dataclass, field, asdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
REF = HERE.parent / "references"
STAGING_ROOT = Path.home() / "Downloads" / "CR Customer Call Decks"
IS_WIN = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"
EMU_IN = 914400

try:  # python-pptx is only needed for build/check; doctor reports when it is missing
    from pptx import Presentation
    from pptx.util import Emu
    from lxml import etree
except ImportError:  # pragma: no cover
    Presentation = None

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
DECK_RE = re.compile(r"^7S_CS_(?P<rest>.+)_v(?P<ver>\d+)\.pptx$", re.I)


# ---------------------------------------------------------------- helpers
def norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower())


def die(msg: str, code: int = 2):
    print(f"ERROR: {msg}", file=sys.stderr)
    sys.exit(code)


def drive_root() -> Path | None:
    env = os.environ.get("CCD_PARCEL_HELP_DESK")
    if env:
        return Path(env)
    for base in drive_bases():
        for cand in ("My Drive/Parcel Help Desk", "Meine Ablage/Parcel Help Desk"):
            p = Path(base) / cand
            try:
                if p.is_dir():
                    return p
            except OSError:  # e.g. an empty card reader on Windows
                continue
    return None


def drive_bases() -> list[str]:
    """Where Google Drive for desktop puts 'My Drive': a CloudStorage folder on macOS, a drive letter
    (G: by default) or a folder in the user profile on Windows."""
    if IS_WIN:
        letters = [f"{c}:\\" for c in "GHIJKLMNOPQRSTUVWXYZDEF"]
        return letters + [str(Path.home()), str(Path.home() / "Google Drive")]
    return sorted(glob.glob(str(Path.home() / "Library/CloudStorage/GoogleDrive-*")))


# ---------------------------------------------------------------- platform: rendering and PowerPoint
PS_PPT = r"""
$ErrorActionPreference = 'Stop'
$running = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$app = New-Object -ComObject PowerPoint.Application
try {
  %s
} finally {
  if (-not $running) { $app.Quit() }
}
"""
PS_OPEN = r"""$p = $app.Presentations.Open($env:CCD_IN, -1, 0, 0)
  try { %s } finally { $p.Close() }"""
PS_BODY = {
    # one slide to PNG (PowerPoint's own rendering)
    "slide": PS_OPEN % "$p.Slides.Item(1).Export($env:CCD_OUT, 'PNG', [int]$env:CCD_W, [int]$env:CCD_H)",
    # whole deck to PDF (ppSaveAsPDF = 32)
    "pdf": PS_OPEN % "$p.SaveAs($env:CCD_OUT, 32)",
    # a vector logo (SVG/EMF) placed on a slide the size of the picture, exported as PNG
    "logo": r"""$p = $app.Presentations.Add(0)
  try {
    $s = $p.Slides.Add(1, 12)
    $pic = $s.Shapes.AddPicture($env:CCD_IN, 0, -1, 0, 0)
    $w = $pic.Width; $h = $pic.Height
    $p.PageSetup.SlideWidth = $w; $p.PageSetup.SlideHeight = $h
    $pic.LockAspectRatio = 0; $pic.Left = 0; $pic.Top = 0; $pic.Width = $w; $pic.Height = $h
    $s.Export($env:CCD_OUT, 'PNG', [int]$env:CCD_W, [int]([int]$env:CCD_W * $h / $w))
  } finally { $p.Close() }""",
}


def powerpoint_ps(kind: str, src: Path, out: Path, width: int = 0, height: int = 0,
                  timeout: int = 120) -> subprocess.CompletedProcess:
    """Windows: drive PowerPoint through COM from PowerShell. Paths go in environment variables, so
    no quoting problems with spaces or umlauts. Leaves PowerPoint open if the user already had it open."""
    env = dict(os.environ, CCD_IN=str(src), CCD_OUT=str(out), CCD_W=str(width), CCD_H=str(height))
    return subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                           "-Command", PS_PPT % PS_BODY[kind]],
                          capture_output=True, text=True, timeout=timeout, env=env)


def pdf_page_png(pdf: Path, out_png: Path, width: int = 900, page: int = 0) -> Path | None:
    """Render one PDF page to PNG: pypdfium2 on any system, Quick Look as the macOS fallback."""
    try:
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(pdf))
        pg = doc[page]
        pg.render(scale=width / pg.get_width()).to_pil().save(out_png)
        doc.close()
        return out_png
    except ImportError:
        pass
    except Exception:
        return None
    if IS_MAC and page == 0:
        subprocess.run(["qlmanage", "-t", "-s", str(width), "-o", str(out_png.parent), str(pdf)],
                       capture_output=True, timeout=60)
        made = out_png.parent / (pdf.name + ".png")
        if made.exists():
            made.replace(out_png)
            return out_png
    return None


def powerpoint_installed() -> bool:
    if IS_MAC:
        return Path("/Applications/Microsoft PowerPoint.app").exists()
    if IS_WIN:
        try:
            import winreg
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                           r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"))
            return True
        except OSError:
            pass
        roots = [os.environ.get(k, "") for k in ("ProgramFiles", "ProgramFiles(x86)")]
        return any(glob.glob(os.path.join(r, "Microsoft Office", "**", "POWERPNT.EXE"), recursive=True)
                   for r in roots if r)
    return False


def load_spec(path: str) -> dict:
    spec = json.loads(Path(path).read_text(encoding="utf-8"))
    for k in ("shop", "bundle", "carriers"):
        if not spec.get(k):
            die(f"spec is missing '{k}'")
    spec["bundle"] = spec["bundle"].strip().lower()
    if spec["bundle"] not in ("starter", "professional", "premium"):
        die("bundle must be starter, professional or premium")
    spec["shop"] = spec["shop"].strip()
    spec.setdefault("file_shop", spec["shop"])   # the name in file names (shop name without / : etc.)
    spec.setdefault("shop_folder", spec["file_shop"])
    for k in ("file_shop", "shop_folder"):
        bad = set(spec[k]) & set('/\\:*?"<>|')
        if bad or spec[k].startswith("."):
            die(f"{k} '{spec[k]}' has characters a file name can't hold ({''.join(sorted(bad))}); "
                f"set a safe 'file_shop' / 'shop_folder' and ask the user how the file name should read")
    em = str(spec.get("email") or "TBA").strip()
    em = re.sub(r"^mailto:", "", em, flags=re.I).strip()
    if not em or em.upper() in ("TBA", "TBD", "PENDING", "N/A", "-"):
        em = "TBA"
    elif not re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[A-Za-z]{2,}", em):
        die(f"email '{em}' is not one email address; use one address or TBA")
    spec["email"] = em
    spec.setdefault("logo_greyscale", True)   # team default: grey logo at 60% transparency
    spec.setdefault("logo_transparency", 60)
    spec.setdefault("keep_returns", False)
    return spec


def staging(spec: dict) -> Path:
    d = STAGING_ROOT / spec["shop_folder"]
    d.mkdir(parents=True, exist_ok=True)
    return d


# ---------------------------------------------------------------- plan
@dataclass
class Plan:
    carrier: str
    country: str = ""
    folder: str | None = None
    folder_path: str | None = None
    source: str | None = None
    source_shop: str | None = None
    carrier_token: str | None = None
    version: int | None = None
    target_name: str | None = None
    target_dir: str | None = None
    exists: list = field(default_factory=list)
    problem: str | None = None


def carrier_table() -> list[dict]:
    return json.loads((REF / "carriers.json").read_text(encoding="utf-8"))["carriers"]


def resolve_folder(root: Path, carrier: str, country: str) -> tuple[str | None, str | None]:
    """Return (folder name, problem)."""
    n = norm(carrier)
    rows = []
    for row in carrier_table():
        names = [row["name"]] + row.get("aliases", [])
        if any(norm(x) == n for x in names) or any(norm(x) and norm(x) in n for x in names):
            rows.append(row)
    if country and len(rows) > 1:
        rows = [r for r in rows if country.upper() in r["countries"]] or rows
    if len(rows) > 1:
        exact = [r for r in rows if any(norm(x) == n for x in [r["name"]] + r["aliases"])]
        rows = exact or rows
    if not rows:
        return None, f"carrier '{carrier}' is not in references/carriers.json; add it (folder name in Parcel Help Desk)"
    if len(rows) > 1:
        return None, f"carrier '{carrier}' matches several rows: {[r['name'] for r in rows]}; pass the country"
    row = rows[0]
    if row["folder"] is None:
        return None, f"no Parcel Help Desk folder exists for {row['name']} yet, so there is no deck to copy"
    want = norm(row["folder"])
    for d in root.iterdir():
        if d.is_dir() and norm(d.name) == want:
            return d.name, None
    return None, f"folder '{row['folder']}' not found under Parcel Help Desk"


def find_source(folder: Path, shop: str, version: int | None) -> tuple[Path | None, list[Path]]:
    """Newest 7S_CS_*_v<N>.pptx under the carrier folder (carrier folder and one level of shop folders), not the target shop's own."""
    cands = []
    for p in list(folder.glob("*.pptx")) + list(folder.glob("*/*.pptx")):
        m = DECK_RE.match(p.name)
        if not m or p.name.startswith("~$"):
            continue
        if norm(shop) in norm(p.parent.name) or norm(m.group("rest")).startswith(norm(shop)):
            continue
        cands.append((int(m.group("ver")), p.stat().st_mtime, p))
    if not cands:
        return None, []
    top_ver = version or max(c[0] for c in cands)
    same = sorted([c for c in cands if c[0] == top_ver], key=lambda c: c[1], reverse=True)
    return (same[0][2] if same else None), [c[2] for c in same[:3]]


def split_name(p: Path) -> tuple[str, str, int]:
    m = DECK_RE.match(p.name)
    rest = m.group("rest")
    shop, carrier = rest.rsplit("_", 1)
    return shop, carrier, int(m.group("ver"))


def make_plan(spec: dict) -> list[Plan]:
    root = drive_root()
    if not root:
        die("Parcel Help Desk not found under Google Drive for desktop. See references/setup.md")
    out = []
    for c in spec["carriers"]:
        pl = Plan(carrier=c["carrier"], country=c.get("country", ""))
        folder, prob = resolve_folder(root, pl.carrier, pl.country)
        if prob:
            pl.problem = prob
            out.append(pl)
            continue
        pl.folder = folder
        fpath = root / folder
        pl.folder_path = str(fpath)
        src, _ = find_source(fpath, spec["file_shop"], spec.get("version"))
        if not src:
            pl.problem = f"no 7S_CS_*_v*.pptx deck found in {folder}"
            out.append(pl)
            continue
        pl.source = str(src)
        pl.source_shop, pl.carrier_token, pl.version = split_name(src)
        pl.target_name = f"7S_CS_{spec['file_shop']}_{pl.carrier_token}_v{pl.version}"
        tdir = fpath / spec["shop_folder"]
        pl.target_dir = str(tdir)
        if tdir.is_dir():
            pl.exists = sorted(x.name for x in tdir.iterdir() if not x.name.startswith("."))
        if any(o.target_name == pl.target_name for o in out):
            pl.problem = f"same deck as an earlier carrier row ({pl.target_name}); list each carrier once"
        out.append(pl)
    return out


# ---------------------------------------------------------------- deck editing
def slide_title(slide) -> str:
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t and t.upper() != "BASICS":
                texts.append((sh.top if sh.top is not None else 0, t))
    texts.sort()
    return texts[0][1] if texts else ""


def is_hidden(slide) -> bool:
    return slide._element.get("show") == "0"


def set_hidden(slide, hidden: bool):
    if hidden:
        slide._element.set("show", "0")
    else:
        slide._element.attrib.pop("show", None)


def find_slides(prs, needle: str):
    return [(i, s) for i, s in enumerate(prs.slides, 1) if needle.lower() in slide_title(s).lower()]


def iter_text_frames(shapes):
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from iter_text_frames(sh.shapes)
        if sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def old_names(prs, source_shop: str) -> list[str]:
    """Names of the previous shop: from the file name and from the title slide ('<Carrier> for <Shop>')."""
    names = {source_shop}
    title = " ".join(tf.text for tf in iter_text_frames(prs.slides[0].shapes))
    m = re.search(r"\bfor\s+([^\n\v]+)", title)
    if m:
        names.add(m.group(1).strip())
    names = {n for n in names if len(n) >= 2}
    variants = set()
    for n in names:
        variants |= {n, n.upper(), n.lower(), n.title()}
    return sorted(variants, key=len, reverse=True)


def replace_shop_name(prs, olds: list[str], new: str) -> list[dict]:
    """Replace the old shop name in every text run (all slides + notes). Works even when Office split
    the name over several runs: such a paragraph is collapsed into its first run."""
    pat = re.compile("|".join(r"(?<![A-Za-z0-9])" + re.escape(o) + r"(?![A-Za-z0-9])" for o in olds))
    log = []

    def fix(tf, where):
        for para in tf.paragraphs:
            full = "".join(r.text for r in para.runs)
            if not pat.search(full):
                continue
            hit_in_run = any(pat.search(r.text) for r in para.runs)
            if not hit_in_run and para.runs:
                para.runs[0].text = full
                for r in para.runs[1:]:
                    r._r.getparent().remove(r._r)
            for r in para.runs:
                if pat.search(r.text):
                    before = r.text
                    r.text = pat.sub(lambda _m: new, r.text)
                    log.append({"where": where, "before": before, "after": r.text})

    for i, s in enumerate(prs.slides, 1):
        for tf in iter_text_frames(s.shapes):
            fix(tf, f"slide {i}")
        if s.has_notes_slide:
            for tf in iter_text_frames(s.notes_slide.shapes):
                fix(tf, f"notes {i}")
    return log


def line_w(sh) -> int:
    ln = sh._element.find(".//p:spPr/a:ln", NS)
    if ln is None or ln.find("a:noFill", NS) is not None:
        return 0
    return int(ln.get("w", "0") or 0)


def has_fill(sh) -> bool:
    sp = sh._element.find(".//p:spPr", NS)
    if sp is None:
        return False
    return sp.find("a:solidFill", NS) is not None or sp.find("a:gradFill", NS) is not None


class Geo:
    """A shape with its position on the slide, also when it sits inside (nested) groups."""
    def __init__(self, sh, sx=1.0, sy=1.0, tx=0.0, ty=0.0):
        self.sh, self.sx, self.sy, self.tx, self.ty = sh, sx, sy, tx, ty

    @property
    def left(self): return round(self.sx * self.sh.left + self.tx)
    @property
    def top(self): return round(self.sy * self.sh.top + self.ty)
    @property
    def width(self): return round(self.sx * self.sh.width)
    @property
    def height(self): return round(self.sy * self.sh.height)

    def place(self, left, top, width, height):
        self.sh.left = Emu(round((left - self.tx) / self.sx))
        self.sh.top = Emu(round((top - self.ty) / self.sy))
        self.sh.width = Emu(round(width / self.sx))
        self.sh.height = Emu(round(height / self.sy))


def walk(shapes, sx=1.0, sy=1.0, tx=0.0, ty=0.0):
    for sh in shapes:
        if sh.shape_type == 6:  # group: child coordinates map through chOff/chExt -> off/ext
            x = sh._element.find("p:grpSpPr/a:xfrm", NS)
            off, ext = x.find("a:off", NS), x.find("a:ext", NS)
            cho, che = x.find("a:chOff", NS), x.find("a:chExt", NS)
            gx, gy = sx * int(off.get("x")) + tx, sy * int(off.get("y")) + ty
            kx = int(ext.get("cx")) / max(int(che.get("cx")), 1)
            ky = int(ext.get("cy")) / max(int(che.get("cy")), 1)
            nsx, nsy = sx * kx, sy * ky
            yield from walk(sh.shapes, nsx, nsy, gx - nsx * int(cho.get("x")), gy - nsy * int(cho.get("y")))
        else:
            yield Geo(sh, sx, sy, tx, ty)


def bundle_parts(s):
    """Headers, the outline box and header backgrounds on a bundles slide (any group depth)."""
    geos = list(walk(s.shapes))
    heads = {}
    for g in geos:
        if g.sh.has_text_frame:
            t = g.sh.text_frame.text.strip().upper()
            for b in ("PREMIUM", "PROFESSIONAL", "STARTER"):
                if t.startswith(b):
                    heads.setdefault(b.lower(), g)
    # the outline: a thick line, no fill, about one column wide and most of the table tall
    outlines = [g for g in geos if g.sh.shape_type in (1, 5) and line_w(g.sh) >= 19050 and not has_fill(g.sh)
                and g.height > 2_500_000 and 1_200_000 < g.width < 3_500_000]
    return geos, heads, outlines


def set_bundle(prs, bundle: str) -> dict:
    slides = find_slides(prs, "Bundles Overview")
    if not slides:
        raise RuntimeError("no 'Bundles Overview' slide found")
    visible = [x for x in slides if not is_hidden(x[1])] or slides
    idx, s = visible[0]
    set_hidden(s, False)
    for j, other in slides:
        if j != idx:
            set_hidden(other, True)
    geos, heads, outlines = bundle_parts(s)
    if bundle not in heads:
        raise RuntimeError(f"no '{bundle.upper()}' header on slide {idx}")
    if len(outlines) != 1:
        raise RuntimeError(f"expected one outline box on slide {idx}, found {len(outlines)}")
    box, head = outlines[0], heads[bundle]
    cx = head.left + head.width // 2
    # header background: the filled rectangle under the header text that contains its centre
    bgs = [g for g in geos if g.sh.shape_type in (1, 5) and has_fill(g.sh) and g.top < head.top + head.height
           and g.left <= cx <= g.left + g.width and 200_000 < g.height < 1_500_000
           and 1_200_000 < g.width < 3_500_000 and g.top > 1_000_000]
    top, bottom = box.top, box.top + box.height
    if bgs:
        bg = min(bgs, key=lambda b: b.width)
        left, width = bg.left + 15000, bg.width - 30000
        # from the top of the sold header to the bottom of the table panel, as the team draws it
        panels = [g for g in geos if g.sh.shape_type in (1, 5) and has_fill(g.sh) and g.width > 6_000_000
                  and 3_000_000 < g.height < 6_000_000]
        if panels:
            pnl = max(panels, key=lambda g: g.width)
            top, bottom = bg.top, pnl.top + pnl.height - 40000
    else:
        # no header background: centre the outline on the header text, keep its size
        width = box.width
        left = cx - width // 2
    box.place(left, top, width, bottom - top)
    return {"slide": idx, "bundle": bundle, "left": left, "width": width, "header_centre": cx,
            "grouped": box.sx != 1.0 or box.tx != 0}


def layers_slide(prs):
    sl = find_slides(prs, "Layers of Communication")
    if not sl:
        raise RuntimeError("no 'Layers of Communication' slide found")
    return sl[0]


def boxes(slide):
    """The big outlined boxes, top to bottom: shop, 7S portal, carrier."""
    out = []
    for g in walk(slide.shapes):
        sh = g.sh
        if sh.shape_type in (1, 5) and line_w(sh) >= 19050:
            w, h = g.width, g.height
            rot = int(sh._element.find(".//a:xfrm", NS).get("rot", "0") or 0)
            if rot in (5400000, 16200000):  # drawn rotated: swap the visible extent
                cx, cy = g.left + w // 2, g.top + h // 2
                w, h = h, w
                left, top = cx - w // 2, cy - h // 2
            else:
                left, top = g.left, g.top
            if w > 3_000_000 and h < 1_500_000:
                out.append((top, left, w, h, sh))
    out.sort(key=lambda b: b[0])
    return out


def render_vector_logo(src: Path, work: Path) -> Path:
    """Turn a vector logo into a PNG: PDF/AI pages with pypdfium2, SVG/EMF with PowerPoint (Windows)
    or Quick Look (macOS)."""
    out = work / "logo_vector"
    out.mkdir(exist_ok=True)
    png = out / (src.stem + ".png")
    if src.suffix.lower() in (".pdf", ".ai") and pdf_page_png(src, png, 1600):
        return png
    if IS_WIN and src.suffix.lower() in (".svg", ".emf"):
        try:
            powerpoint_ps("logo", src, png, 1600, timeout=120)
        except subprocess.TimeoutExpired:
            pass
    elif IS_MAC:
        subprocess.run(["qlmanage", "-t", "-s", "1600", "-o", str(out), str(src)], capture_output=True, timeout=60)
        made = out / (src.name + ".png")
        if made.exists():
            made.replace(png)
    if not png.exists():
        raise RuntimeError(f"could not render {src.name}; ask the user for a PNG of the logo")
    return png


def prepare_logo(logo: str, work: Path, greyscale: bool = False):
    """Load any common logo file into a tight, transparent PNG. Returns (PIL image, warnings)."""
    from PIL import Image
    warn = []
    src = Path(logo)
    if not src.is_file():
        raise RuntimeError(f"logo file not found: {logo}")
    if src.suffix.lower() in (".svg", ".pdf", ".eps", ".ai", ".emf"):
        src = render_vector_logo(src, work)
        warn.append("vector logo rendered to PNG; check its edges in the preview")
    try:
        im = Image.open(src)
        im.load()
    except Exception as e:
        raise RuntimeError(f"logo {src.name} can't be read as an image ({e}); ask the user for a PNG")
    if getattr(im, "n_frames", 1) > 1:
        im.seek(0)
    im = im.convert("RGBA")
    alpha = im.getchannel("A")
    if alpha.getextrema()[0] == 255:
        # no transparency: if the corners are near-white, make the white background transparent
        px = im.load()
        w, h = im.size
        corners = [px[0, 0], px[w - 1, 0], px[0, h - 1], px[w - 1, h - 1]]
        if all(min(c[:3]) >= 235 for c in corners):
            data = [(r, g, b, 0) if min(r, g, b) >= 235 else (r, g, b, a) for r, g, b, a in im.getdata()]
            im.putdata(data)
            warn.append("white background made transparent")
        else:
            warn.append("logo has a solid coloured background; it will show as a block, ask for a transparent PNG")
    bb = im.getchannel("A").getbbox()  # trim empty transparent border so the fit is tight
    if not bb:
        raise RuntimeError("logo is fully transparent")
    im = im.crop(bb)
    if greyscale:
        a = im.getchannel("A")
        im = im.convert("L").convert("RGBA")
        im.putalpha(a)
    if im.width < 250:
        warn.append(f"logo is only {im.width}px wide and may look blurry; ask for a larger file if it does")
    if im.width > 800:
        im = im.resize((800, max(1, round(im.height * 800 / im.width))), Image.LANCZOS)
    im.save(work / "logo_prepared.png")
    return im, warn


def set_logo_and_email(prs, logo: str | None, email: str, transparency: int, work: Path,
                       greyscale: bool = False) -> dict:
    idx, s = layers_slide(prs)
    bx = boxes(s)
    if not bx:
        raise RuntimeError(f"slide {idx}: could not find the shop box (top outlined box)")
    top, left, w, h, _ = bx[0]
    inside_top = lambda g: (g.sh.top is not None and top - 200000 <= g.top + g.height // 2 <= top + h + 200000
                            and left <= g.left + g.width // 2 <= left + w)
    geos = list(walk(s.shapes))
    info = {"slide": idx}
    # ---- logo
    pics = [g for g in geos if g.sh.shape_type == 13 and inside_top(g) and g.left + g.width // 2 > left + w // 2]
    if pics:
        old = max(pics, key=lambda p: p.width * p.height)
        bbox = (old.left, old.top, old.width, old.height)
    else:
        old = None
        bw, bh = int(w * 0.2), int(h * 0.6)
        bbox = (left + w - bw - int(w * 0.03), top + (h - bh) // 2, bw, bh)
    # keep the logo clear of the box border: clamp to the box's inner area
    pad = max(int(h * 0.12), 60000)
    il, it, ir, ib = left + pad, top + pad, left + w - pad, top + h - pad
    bl0, bt0 = max(bbox[0], il), max(bbox[1], it)
    br0, bb0 = min(bbox[0] + bbox[2], ir), min(bbox[1] + bbox[3], ib)
    bbox = (bl0, bt0, max(br0 - bl0, 1), max(bb0 - bt0, 1))
    if logo:
        im, warn = prepare_logo(logo, work, greyscale)
        if warn:
            info["logo_warnings"] = warn
        bl, bt, bw, bh = bbox
        ratio = im.width / im.height
        nw, nh = (bw, round(bw / ratio)) if bw / bh < ratio else (round(bh * ratio), bh)
        nl, nt = bl + (bw - nw) // 2, bt + (bh - nh) // 2
        pic = s.shapes.add_picture(str(work / "logo_prepared.png"), Emu(nl), Emu(nt), Emu(nw), Emu(nh))
        pic.name = "Shop logo"
        pic._element.nvPicPr.cNvPr.set("descr", "Shop logo")
        if transparency:
            blip = pic._element.find(".//a:blip", NS)
            amf = etree.SubElement(blip, f"{{{NS['a']}}}alphaModFix")
            amf.set("amt", str(int((100 - transparency) * 1000)))
        if old is not None:
            old.sh._element.getparent().remove(old.sh._element)
            used = set(s._element.xpath(".//@r:embed|.//@r:link|.//@r:id"))
            for rid, rel in list(s.part.rels.items()):
                if rid not in used and "image" in rel.reltype:
                    s.part.drop_rel(rid)
        info["logo"] = {"bbox": bbox, "placed": (nl, nt, nw, nh), "replaced": old is not None}
    # ---- email
    texts = [g.sh for g in geos if g.sh.has_text_frame and inside_top(g)
             and g.left + g.width // 2 < left + w // 2]
    carrier_mail = [g for g in geos if g.sh.has_text_frame and "@" in g.sh.text_frame.text
                    and g.top > top + h]
    if texts:
        tb = texts[0]
    elif carrier_mail:
        src = carrier_mail[0]
        el = copy.deepcopy(src.sh._element)
        s.shapes._spTree.append(el)  # top level, so slide coordinates apply
        tb = [sh for sh in s.shapes if sh._element is el][0]
        tb.width, tb.height = Emu(src.width), Emu(src.height)
        tb.left = Emu(left + int(w * 0.12))
        tb.top = Emu(top + (h - tb.height) // 2)
        cnv = el.find(".//p:cNvPr", NS)
        cnv.set("id", str(max(int(x) for x in s._element.xpath(".//p:cNvPr/@id")) + 1))
        cnv.set("name", "Shop email")
        for ext in cnv.findall("a:extLst", NS):
            cnv.remove(ext)
    else:
        raise RuntimeError(f"slide {idx}: no shop email box and no carrier email box to copy")
    # room for a full address on one line: up to the middle of the shop box, never narrower than before
    tg = [g for g in walk(s.shapes) if g.sh._element is tb._element][0]
    want = left + w // 2 - tg.left - 50000
    if tg.width < want:
        tg.place(tg.left, tg.top, want, tg.height)
    tb.text_frame.word_wrap = False
    para = tb.text_frame.paragraphs[0]
    for extra in tb.text_frame.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    runs = para.runs
    if not runs:
        para.add_run()
        runs = para.runs
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    r = runs[0]
    r.text = email
    rpr = r._r.find("a:rPr", NS)
    if rpr is not None:
        h_el = rpr.find("a:hlinkClick", NS)
        if h_el is not None:
            rpr.remove(h_el)
        rpr.attrib.pop("u", None)
    if "@" in email:
        r.hyperlink.address = f"mailto:{email}"
        r._r.find("a:rPr", NS).set("u", "sng")
    info["email"] = email
    return info


def hide_returns(prs) -> list[int]:
    hidden = []
    for i, s in enumerate(prs.slides, 1):
        t = slide_title(s).lower()
        if re.search(r"\breturns?\b", t) and not is_hidden(s):
            set_hidden(s, True)
            hidden.append(i)
    return hidden


# ---------------------------------------------------------------- checks
def visible_text(prs) -> list[tuple[int, str]]:
    out = []
    for i, s in enumerate(prs.slides, 1):
        if is_hidden(s):
            continue
        parts = [tf.text for tf in iter_text_frames(s.shapes)]
        parts += [p.get("descr", "") for p in s._element.xpath(".//p:cNvPr")]
        out.append((i, "\n".join(parts)))
    return out


def run_checks(pptx_path: Path, meta: dict, spec: dict) -> list[dict]:
    prs = Presentation(str(pptx_path))
    res = []

    def ok(name, passed, detail=""):
        res.append({"check": name, "ok": bool(passed), "detail": detail})

    ok("slide count unchanged", len(prs.slides) == meta["source_slides"],
       f"{len(prs.slides)} vs {meta['source_slides']}")
    hits = []
    newpat = re.compile(re.escape(spec["shop"]), re.I)
    for i, txt in visible_text(prs):
        txt = newpat.sub(" ", txt)
        for o in meta["old_names"]:
            if re.search(r"(?<![A-Za-z0-9])" + re.escape(o) + r"(?![A-Za-z0-9])", txt, re.I) and \
                    norm(o) != norm(spec["shop"]):
                hits.append(f"slide {i}: '{o}'")
    ok("old shop name gone from visible slides", not hits, "; ".join(hits[:6]))
    t1 = " ".join(tf.text for tf in iter_text_frames(prs.slides[0].shapes))
    ok("title slide names the shop", spec["shop"].lower() in t1.lower(), t1.replace("\n", " ")[:90])
    try:
        idx, s = layers_slide(prs)
        bx = boxes(s)
        top, left, w, h, _ = bx[0]
        logos = [sh for sh in s.shapes if sh.name == "Shop logo"]
        if spec.get("logo"):
            m = 30000  # must clear the border line
            inside = logos and all(left + m <= p.left and p.left + p.width <= left + w - m and
                                   top + m <= p.top and p.top + p.height <= top + h - m for p in logos)
            ok("shop logo sits inside the shop box", bool(inside), f"slide {idx}")
        mails = [g.sh.text_frame.text.strip() for g in walk(s.shapes) if g.sh.has_text_frame
                 and top - 200000 <= g.top + g.height // 2 <= top + h + 200000]
        ok("shop email set", spec["email"] in mails, f"slide {idx}: {mails}")
    except RuntimeError as e:
        ok("layers slide", False, str(e))
    bslides = [x for x in find_slides(prs, "Bundles Overview") if not is_hidden(x[1])]
    if len(bslides) != 1:
        ok("exactly one visible bundles slide", False, f"{len(bslides)} visible")
    else:
        idx, s = bslides[0]
        _, heads, box = bundle_parts(s)
        head = heads.get(spec["bundle"])
        good = len(box) == 1 and head and box[0].left <= head.left + head.width // 2 <= box[0].left + box[0].width
        good = good and all(not (box[0].left <= h.left + h.width // 2 <= box[0].left + box[0].width)
                            for b, h in heads.items() if b != spec["bundle"])
        ok(f"outline on {spec['bundle'].upper()}", bool(good), f"slide {idx}")
    if not spec.get("keep_returns"):
        vis = [i for i, s in enumerate(prs.slides, 1) if not is_hidden(s) and re.search(r"\breturns?\b", slide_title(s).lower())]
        ok("returns slides hidden", not vis, f"visible: {vis}" if vis else "")
    return res


# ---------------------------------------------------------------- previews
def preview(pptx: Path, slide_no: int, out_png: Path, size: int = 900) -> Path | None:
    """Render one slide to PNG (Quick Look on macOS, PowerPoint on Windows). Builds a one-slide copy first."""
    one = out_png.with_suffix(".pptx")
    prs = Presentation(str(pptx))
    lst = prs.slides._sldIdLst
    for i, sid in enumerate(list(lst), 1):
        if i != slide_no:
            lst.remove(sid)
    for s in prs.slides:
        set_hidden(s, False)
    prs.save(str(one))
    made = out_png.parent / (one.name + ".png")
    if IS_WIN:
        h = round(size * prs.slide_height / prs.slide_width)
        try:
            powerpoint_ps("slide", one, made, size, h, timeout=120)
        except subprocess.TimeoutExpired:
            pass
    elif IS_MAC:
        subprocess.run(["qlmanage", "-t", "-s", str(size), "-o", str(out_png.parent), str(one)],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
    one.unlink(missing_ok=True)
    if made.exists():
        made.replace(out_png)
        return out_png
    return None


# ---------------------------------------------------------------- commands
def cmd_doctor(args):
    rows = []
    rows.append(("system", IS_MAC or IS_WIN, "macOS" if IS_MAC else "Windows" if IS_WIN else "only macOS and Windows"))
    rows.append(("python-pptx + Pillow", Presentation is not None, "run scripts/setup.sh" if Presentation is None else ""))
    try:
        import pypdfium2  # noqa: F401
        pdfium = True
    except ImportError:
        pdfium = False
    rows.append(("pypdfium2 for PDF previews", pdfium or IS_MAC, "run scripts/setup.sh" if not pdfium else ""))
    root = drive_root()
    rows.append(("Parcel Help Desk in Google Drive for desktop", bool(root), str(root) if root else "see references/setup.md"))
    rows.append(("Microsoft PowerPoint installed", powerpoint_installed(), ""))
    if IS_MAC:
        rows.append(("Quick Look (qlmanage) for previews", shutil.which("qlmanage") is not None, ""))
    if IS_WIN:
        rows.append(("PowerShell for previews and PDF export", shutil.which("powershell") is not None, ""))
    STAGING_ROOT.mkdir(parents=True, exist_ok=True)
    rows.append(("staging folder", True, str(STAGING_ROOT)))
    for name, good, note in rows:
        print(f"{'OK ' if good else 'MISSING'}  {name}  {note}")
    sys.exit(0 if all(r[1] for r in rows) else 1)


def cmd_plan(args):
    spec = load_spec(args.spec)
    plans = make_plan(spec)
    (staging(spec) / "plan.json").write_text(encoding="utf-8", data=json.dumps([asdict(p) for p in plans], indent=1))
    for p in plans:
        if p.problem:
            print(f"- {p.carrier}: PROBLEM: {p.problem}")
        else:
            ex = f"  (target folder already has: {', '.join(p.exists)})" if p.exists else ""
            print(f"- {p.carrier} [{p.folder}] source: {Path(p.source).parent.name}/{Path(p.source).name} "
                  f"-> {p.target_name}.pptx{ex}")


def cmd_build(args):
    spec = load_spec(args.spec)
    if spec.get("logo") and not Path(spec["logo"]).is_file():
        die(f"logo file not found: {spec['logo']}")
    plans = make_plan(spec)
    st = staging(spec)
    report = []
    for p in plans:
        if args.only and norm(p.carrier) not in {norm(x) for x in args.only}:
            continue
        if p.problem:
            report.append({"carrier": p.carrier, "problem": p.problem})
            print(f"- {p.carrier}: SKIPPED: {p.problem}")
            continue
        work = st / p.target_name
        work.mkdir(exist_ok=True)
        src_copy = work / "source.pptx"
        shutil.copyfile(p.source, src_copy)
        prs = Presentation(str(src_copy))
        meta = {"carrier": p.carrier, "source": p.source, "source_slides": len(prs.slides),
                "old_names": old_names(prs, p.source_shop)}
        try:
            meta["renamed"] = replace_shop_name(prs, meta["old_names"], spec["shop"])
            meta["bundle"] = set_bundle(prs, spec["bundle"])
            meta["layers"] = set_logo_and_email(prs, spec.get("logo"), spec["email"],
                                                int(spec["logo_transparency"]), work,
                                                bool(spec.get("logo_greyscale")))
            meta["returns_hidden"] = [] if spec["keep_returns"] else hide_returns(prs)
        except RuntimeError as e:
            report.append({"carrier": p.carrier, "problem": str(e)})
            print(f"- {p.carrier}: FAILED: {e}")
            continue
        out = work / f"{p.target_name}.pptx"
        prs.save(str(out))
        src_copy.unlink()
        meta["checks"] = run_checks(out, meta, spec)
        meta["previews"] = []
        if not args.no_preview:
            for n in (1, meta["bundle"]["slide"], meta["layers"]["slide"]):
                png = preview(out, n, work / f"preview_slide{n}.png")
                if png:
                    meta["previews"].append(str(png))
        (work / "report.json").write_text(encoding="utf-8", data=json.dumps(meta, indent=1, default=str))
        bad = [c for c in meta["checks"] if not c["ok"]]
        report.append({"carrier": p.carrier, "pptx": str(out), "failed_checks": bad,
                       "renamed": len(meta["renamed"]), "previews": meta["previews"]})
        status = "OK" if not bad else f"{len(bad)} CHECK(S) FAILED"
        print(f"- {p.carrier}: {status}  {out.name}  ({len(meta['renamed'])} text replacements)")
        for w in meta["layers"].get("logo_warnings", []):
            print(f"    note: {w}")
        if len(spec["shop"]) > 22:
            print("    note: long shop name; check the title slide preview for wrapping")
        for c in bad:
            print(f"    x {c['check']}: {c['detail']}")
        for r in meta["renamed"][:4]:
            print(f"    {r['where']}: {r['before'][:60]!r} -> {r['after'][:60]!r}")
        print(f"    previews: {' '.join(meta['previews'])}")
    (st / "build.json").write_text(encoding="utf-8", data=json.dumps(report, indent=1, default=str))
    sys.exit(0 if all(not r.get("problem") and not r.get("failed_checks") for r in report) else 1)


EXPORT_AS = r'''
on run argv
  set inP to item 1 of argv
  set outP to item 2 of argv
  with timeout of 600 seconds
    tell application "Microsoft PowerPoint"
      open (POSIX file inP)
      set p to active presentation
      save p in (POSIX file outP) as save as PDF
      close p saving no
    end tell
  end timeout
end run
'''


def pdf_pages(pdf: Path) -> int:
    """Page count: the /Count of the page tree, else plain /Type /Page objects, else pypdf, else Spotlight."""
    data = pdf.read_bytes()
    counts = [int(x) for x in re.findall(rb"/Type\s*/Pages\b[^>]*?/Count\s+(\d+)", data)]
    counts += [int(x) for x in re.findall(rb"/Count\s+(\d+)[^>]*?/Type\s*/Pages\b", data)]
    if counts:
        return max(counts)
    n = len(re.findall(rb"/Type\s*/Page(?![s\w])", data))
    if n:
        return n
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(pdf)).pages)
    except Exception:
        pass
    if IS_MAC:
        r = subprocess.run(["mdls", "-raw", "-name", "kMDItemNumberOfPages", str(pdf)], capture_output=True, text=True)
        return int(r.stdout) if r.stdout.strip().isdigit() else -1
    return -1


def built(spec: dict) -> list[tuple[Path, Path]]:
    st = staging(spec)
    return [(d, d / f"{d.name}.pptx") for d in sorted(st.iterdir()) if d.is_dir() and (d / f"{d.name}.pptx").exists()]


def pdf_previews(pdf: Path, pptx: Path, d: Path) -> list:
    """Render the title, bundles and layers pages of the exported PDF (PowerPoint's own rendering)."""
    try:
        import logging
        logging.getLogger("pypdf").setLevel(logging.ERROR)
        from pypdf import PdfReader, PdfWriter
    except ImportError:
        return []
    meta = json.loads((d / "report.json").read_text(encoding="utf-8")) if (d / "report.json").exists() else {}
    slides = [1, meta.get("bundle", {}).get("slide"), meta.get("layers", {}).get("slide")]
    prs = Presentation(str(pptx))
    vis = [i for i, s in enumerate(prs.slides, 1) if not is_hidden(s)]
    reader = PdfReader(str(pdf))
    out = []
    for n in slides:
        if not n or n not in vis:
            continue
        page = vis.index(n)
        w = PdfWriter()
        w.add_page(reader.pages[page])
        one = d / f"_page{n}.pdf"
        with open(one, "wb") as fh:
            w.write(fh)
        dest = pdf_page_png(one, d / f"pdf_slide{n}.png", 900)
        one.unlink(missing_ok=True)
        if dest:
            out.append(dest)
    return out


PDF_STEPS_WIN = """In PowerPoint, for each open deck (about 30 seconds each):
  1. File > Export > Create PDF/XPS Document > Create PDF/XPS.
  2. Leave the name and the folder as PowerPoint suggests (the deck's own folder), type PDF,
     "Standard (publishing online and printing)". Under Options, leave "Include hidden slides" unticked.
  3. Click Publish, then close the deck (no need to save it).
Hidden slides are left out; a deck of ~75 slides gives a PDF of ~35-41 pages.
Then tell Claude "PDFs done"."""

PDF_STEPS = """In PowerPoint, for each open deck (about 30 seconds each):
  1. File > Export...
  2. File Format: PDF. Leave the name and the folder as PowerPoint suggests (the deck's own folder).
  3. Click Export, then close the deck (no need to save it).
Hidden slides are left out automatically; a deck of ~75 slides gives a PDF of ~35-41 pages.
Then tell Claude "PDFs done"."""


def cmd_open(args):
    """Open the built decks in PowerPoint so the user can export the PDFs by hand (smallest files)."""
    spec = load_spec(args.spec)
    decks = [(d, x) for d, x in built(spec) if not args.only or any(norm(o) in norm(d.name) for o in args.only)]
    todo = [(d, x) for d, x in decks if args.all or not any(d.glob("*.pdf"))]
    if not todo:
        print("Every deck already has a PDF. Run `pdfs` to check them (or `open --all` to redo).")
        return
    for d, pptx in todo:
        if IS_WIN:
            os.startfile(str(pptx))  # noqa: the .pptx opens in PowerPoint
        else:
            subprocess.run(["open", "-a", "Microsoft PowerPoint", str(pptx)], check=False)
    print(f"Opened {len(todo)} deck(s) in PowerPoint:")
    for d, _ in todo:
        print(f"  - {d.name}")
    print()
    print(PDF_STEPS_WIN if IS_WIN else PDF_STEPS)


def tidy_pdf(d: Path) -> tuple[Path | None, str | None]:
    """Find the PDF the user exported for this deck and give it the standard name. Returns (pdf, problem)."""
    want = d / f"{d.name}.pdf"
    pdfs = [x for x in d.glob("*.pdf") if not x.name.endswith(".WRONG-PAGES.pdf") and not x.name.startswith("_")]
    if not pdfs:
        return None, "no PDF yet"
    if want.exists():
        return want, None
    if len(pdfs) > 1:
        return None, f"several PDFs, keep only one: {[x.name for x in pdfs]}"
    pdfs[0].replace(want)  # e.g. "<deck>.pptx.pdf" from the Export dialog
    return want, None


def check_pdf(d: Path, pptx: Path) -> dict:
    pdf, prob = tidy_pdf(d)
    res = {"deck": d.name, "pdf": str(pdf) if pdf else None, "ok": False, "problem": prob}
    if prob:
        return res
    visible = sum(1 for s in Presentation(str(pptx)).slides if not is_hidden(s))
    pages = pdf_pages(pdf)
    mb = pdf.stat().st_size / 1e6
    res.update(pages=pages, visible=visible, mb=round(mb, 1))
    if pages != visible:
        res["problem"] = (f"{pages} pages but {visible} visible slides: the hidden slides got in. Export again with "
                          f"File > Export > PDF (not Print), or untick 'Include hidden slides'")
        return res
    res["ok"] = True
    if mb > 8:
        res["note"] = (f"{mb:.0f} MB is large: PowerPoint's File > Export usually gives about 2-3 MB; "
                       f"Print > Save as PDF gives print-size files")
    return res


def cmd_pdfs(args):
    """Check the PDFs exported by hand: standard name, page count = visible slides, size; render previews."""
    spec = load_spec(args.spec)
    bad = 0
    for d, pptx in built(spec):
        if args.only and not any(norm(o) in norm(d.name) for o in args.only):
            continue
        r = check_pdf(d, pptx)
        if not r["ok"]:
            bad += 1
            print(f"- {d.name}: NOT OK, {r['problem']}")
            continue
        print(f"- {d.name}.pdf: OK, {r['pages']} pages, {r['mb']} MB")
        if r.get("note"):
            print(f"    note: {r['note']}")
        shots = pdf_previews(Path(r["pdf"]), pptx, d)
        if shots:
            print("    look at: " + " ".join(str(x) for x in shots))
    sys.exit(1 if bad else 0)


def strip_hidden(src: Path, dst: Path) -> int:
    """Save a copy of the deck without its hidden slides, so no exporter can put them in the PDF.
    Returns the number of slides left."""
    prs = Presentation(str(src))
    lst = prs.slides._sldIdLst
    for sid, slide in list(zip(list(lst), list(prs.slides))):
        if is_hidden(slide):
            rid = sid.get(f"{{{NS['r']}}}id")
            lst.remove(sid)
            prs.part.drop_rel(rid)
    prs.save(str(dst))
    return len(lst)


def cmd_export(args):
    spec = load_spec(args.spec)
    script = STAGING_ROOT / ".export_pdf.applescript"
    if IS_MAC:
        script.write_text(encoding="utf-8", data=EXPORT_AS)
    ok_all = True
    for d, pptx in built(spec):
        if args.only and not any(norm(x) in norm(d.name) for x in args.only):
            continue
        pdf = d / f"{d.name}.pdf"
        pdf.unlink(missing_ok=True)
        # export from a copy without hidden slides: hidden slides never reach the PDF
        clean = d / f"_export_{d.name}.pptx"
        strip_hidden(pptx, clean)
        try:
            if IS_WIN:
                r = powerpoint_ps("pdf", clean, pdf, timeout=args.timeout)
            else:
                r = subprocess.run(["osascript", str(script), str(clean), str(pdf)], capture_output=True, text=True,
                                   timeout=args.timeout)
        except subprocess.TimeoutExpired:
            wait_on = ("a dialog (e.g. sign-in or a repair prompt)" if IS_WIN else
                       f"a dialog ('Grant File Access' for '{STAGING_ROOT}', or 'Allow' for automation)")
            print(f"- {d.name}: PowerPoint did not answer in {args.timeout}s. It is most likely waiting on {wait_on}. "
                  f"Ask the user to answer it in PowerPoint, then run export again. Stopped here.")
            sys.exit(1)
        finally:
            clean.unlink(missing_ok=True)
        visible = sum(1 for s in Presentation(str(pptx)).slides if not is_hidden(s))
        if not pdf.exists():
            ok_all = False
            hint = ("" if IS_WIN else f"  If PowerPoint shows 'Grant File Access', grant the folder '{STAGING_ROOT}' "
                    f"and run export again.")
            print(f"- {d.name}: PDF NOT CREATED. {r.stderr.strip()[:200]}{hint}")
            continue
        pages = pdf_pages(pdf)
        mb = pdf.stat().st_size / 1e6
        if pages != visible:
            ok_all = False
            bad = pdf.with_name(pdf.stem + ".WRONG-PAGES.pdf")
            pdf.replace(bad)
            print(f"- {pdf.name}: NOT OK, {pages} pages but {visible} visible slides; kept as {bad.name} "
                  f"so publish can't send it. Tell the user.")
            continue
        print(f"- {pdf.name}: OK, {pages} pages (hidden slides left out), {mb:.1f} MB")
        shots = pdf_previews(pdf, pptx, d)
        if shots:
            print("    look at: " + " ".join(str(x) for x in shots))
    sys.exit(0 if ok_all else 1)


def drive_id(path: Path) -> str | None:
    """Google Drive for desktop keeps each synced item's Drive id in an extended attribute (macOS only;
    on Windows the ids come from the Google Drive connector, see `links --ids`)."""
    if not IS_MAC:
        return None
    try:
        r = subprocess.run(["xattr", "-p", "com.google.drivefs.item-id#S", str(path)],
                           capture_output=True, text=True, timeout=10)
    except Exception:
        return None
    v = r.stdout.strip()
    # before the upload finishes the id is a local placeholder, not a Drive id
    return v if r.returncode == 0 and re.fullmatch(r"[A-Za-z0-9_-]{25,}", v) and not v.startswith("local") else None


def valid_id(v) -> str | None:
    v = str(v or "").strip()
    return v if re.fullmatch(r"[A-Za-z0-9_-]{25,}", v) else None


def missing_ids(rows: list[dict]) -> list[str]:
    """Folders and files that have no Drive id yet, as '<carrier folder>/<shop folder>[/<file>]'."""
    out = []
    for r in rows:
        if r.get("folder") and not r["folder"]["url"]:
            out.append(r["folder"]["name"])
        out += [f["key"] for f in r.get("files", []) if not f["url"] and f.get("key")]
    return out


def file_link(i): return f"https://drive.google.com/file/d/{i}/view"
def folder_link(i): return f"https://drive.google.com/drive/folders/{i}"


def collect_links(spec: dict, ids: dict | None = None) -> list[dict]:
    """One row per carrier on the page, in page order: pptx + pdf in the shop folder, with Drive links.
    `ids` maps '<carrier folder>/<shop folder>[/<file>]' to a Drive id (from the Google Drive connector);
    it is used where Drive for desktop can't tell the id (Windows)."""
    ids = ids or {}
    plans = make_plan(spec)
    rows = []
    for p in plans:
        row = {"carrier": p.carrier, "country": p.country, "problem": p.problem, "files": [], "folder": None}
        if not p.problem and p.target_dir and Path(p.target_dir).is_dir():
            tdir = Path(p.target_dir)
            key = f"{p.folder}/{tdir.name}"
            fid = drive_id(tdir) or valid_id(ids.get(key))
            row["folder"] = {"name": key, "url": folder_link(fid) if fid else None}
            for f in sorted(tdir.iterdir()):
                if f.suffix.lower() in (".pptx", ".pdf") and not f.name.startswith("."):
                    i = drive_id(f) or valid_id(ids.get(f"{key}/{f.name}"))
                    row["files"].append({"name": f.name, "kind": "PDF" if f.suffix.lower() == ".pdf" else "PPT",
                                         "key": f"{key}/{f.name}", "url": file_link(i) if i else None})
        elif not p.problem:
            row["problem"] = "not published yet"
        rows.append(row)
    return rows


def render_links(spec: dict, rows: list[dict]) -> tuple[str, str, int]:
    """Markdown table for the chat and an HTML page for the end user. Returns (md, html, files still uploading)."""
    import html as H
    pending = 0
    md = ["| Carrier | PPT | PDF | Folder |", "|---|---|---|---|"]
    trs = []
    for r in rows:
        name = r["carrier"] + (f" ({r['country']})" if r["country"] else "")
        if r["problem"]:
            md.append(f"| {name} | not built: {r['problem']} | | |")
            trs.append(f"<tr><td>{H.escape(name)}</td><td colspan=3 class=muted>not built: {H.escape(r['problem'])}</td></tr>")
            continue
        cells_md, cells_h = [], []
        for kind in ("PPT", "PDF"):
            fs = [f for f in r["files"] if f["kind"] == kind]
            if not fs:
                cells_md.append("missing")
                cells_h.append("<td class=muted>missing</td>")
            for f in fs[:1]:
                if f["url"]:
                    cells_md.append(f"[{f['name']}]({f['url']})")
                    cells_h.append(f'<td><a href="{f["url"]}" target="_blank">{H.escape(f["name"])}</a></td>')
                else:
                    pending += 1
                    cells_md.append(f"{f['name']} (uploading)")
                    cells_h.append(f"<td class=muted>{H.escape(f['name'])} (uploading)</td>")
        fo = r["folder"] or {}
        cells_md.append(f"[open]({fo['url']})" if fo.get("url") else "")
        cells_h.append(f'<td><a href="{fo["url"]}" target="_blank">open folder</a></td>' if fo.get("url") else "<td></td>")
        md.append(f"| {name} | " + " | ".join(cells_md) + " |")
        trs.append(f"<tr><td>{H.escape(name)}</td>" + "".join(cells_h) + "</tr>")
    title = f"Customer call decks: {spec['shop']}"
    page = f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>{H.escape(title)}</title>
<style>body{{font:15px/1.5 -apple-system,Segoe UI,Arial,sans-serif;margin:32px;color:#0b2a3a}}
table{{border-collapse:collapse}}td,th{{border-bottom:1px solid #d5e3ea;padding:8px 14px;text-align:left}}
th{{background:#eef6f9}}a{{color:#0067a5}}.muted{{color:#6b7f8a}}</style></head><body>
<h1>{H.escape(title)}</h1><p>Bundle: {H.escape(spec['bundle'].title())} · Shop email: {H.escape(spec['email'])}</p>
<table><tr><th>Carrier</th><th>PowerPoint</th><th>PDF</th><th>Drive folder</th></tr>
{''.join(trs)}</table></body></html>"""
    return "\n".join(md), page, pending


def cmd_links(args):
    spec = load_spec(args.spec)
    ids = json.loads(Path(args.ids).read_text(encoding="utf-8")) if args.ids else {}
    rows = collect_links(spec, ids)
    out = staging(spec)
    need = missing_ids(rows)
    if need and not IS_MAC:
        (out / "drive_ids.json").write_text(encoding="utf-8", data=json.dumps({k: ids.get(k, "") for k in need},
                                                                             indent=1, ensure_ascii=False))
        print("Drive ids needed (Windows: Drive for desktop doesn't show them). Look up each one with the "
              "Google Drive connector (exact name, inside 'Parcel Help Desk/<carrier folder>/<shop folder>'), "
              f"fill them into {out / 'drive_ids.json'} and run: links --spec <spec> --ids {out / 'drive_ids.json'}")
        for k in need:
            print(f"  - {k}")
        print("A file the connector can't find yet is still uploading: wait a minute and look again.")
        sys.exit(4)
    md, page, pending = render_links(spec, rows)
    (out / "links.md").write_text(encoding="utf-8", data=f"# Customer call decks: {spec['shop']}\n\n{md}\n")
    (out / "links.html").write_text(encoding="utf-8", data=page)
    print(md)
    print(f"\nsaved: {out / 'links.md'}  and  {out / 'links.html'}")
    if pending:
        print(f"{pending} file(s) still uploading: wait a minute and run links again.")
        sys.exit(3)


def cmd_check(args):
    spec = load_spec(args.spec)
    for d, pptx in built(spec):
        meta = json.loads((d / "report.json").read_text(encoding="utf-8"))
        res = run_checks(pptx, meta, spec)
        bad = [c for c in res if not c["ok"]]
        print(f"- {pptx.name}: {'OK' if not bad else 'FAILED'}")
        for c in bad:
            print(f"    x {c['check']}: {c['detail']}")


def cmd_publish(args):
    spec = load_spec(args.spec)
    plans = {p.target_name: p for p in make_plan(spec) if not p.problem}
    rc = 0
    for d, pptx in built(spec):
        if args.only and not any(norm(x) in norm(d.name) for x in args.only):
            continue
        p = plans.get(d.name)
        if not p:
            print(f"- {d.name}: no matching plan entry, skipped")
            rc = 1
            continue
        meta = json.loads((d / "report.json").read_text(encoding="utf-8"))
        bad = [c for c in run_checks(pptx, meta, spec) if not c["ok"]]
        if bad and not args.force:
            print(f"- {d.name}: NOT PUBLISHED, checks failed: {[c['check'] for c in bad]}")
            rc = 1
            continue
        tidy_pdf(d)
        pdf = d / f"{d.name}.pdf"
        if pdf.exists():
            visible = sum(1 for s in Presentation(str(pptx)).slides if not is_hidden(s))
            if pdf_pages(pdf) != visible:
                print(f"- {d.name}: NOT PUBLISHED, the PDF has {pdf_pages(pdf)} pages for {visible} visible slides; "
                      f"run export again")
                rc = 1
                continue
        files = [pptx] + ([pdf] if pdf.exists() else [])
        if not pdf.exists():
            print(f"- {d.name}: no PDF yet (run export); publishing the pptx only")
        tdir = Path(p.target_dir)
        tdir.mkdir(exist_ok=True)
        for f in files:
            dest = tdir / f.name
            if dest.exists() and not args.overwrite:
                print(f"- {dest.name}: already in Drive, left as is (use --overwrite to replace)")
                rc = 1
                continue
            shutil.copyfile(f, dest)
            same = dest.stat().st_size == f.stat().st_size
            print(f"- {dest.name}: {'copied' if same else 'COPY SIZE MISMATCH'} -> {p.folder}/{tdir.name}/")
            rc |= 0 if same else 1
    sys.exit(rc)


def main():
    for stream in (sys.stdout, sys.stderr):  # Windows consoles default to cp1252; names have umlauts
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    for name in ("plan", "build", "open", "pdfs", "export", "publish", "check", "links"):
        sp = sub.add_parser(name)
        sp.add_argument("--spec", required=True)
        sp.add_argument("--only", nargs="*", help="limit to these carriers / deck names")
        if name == "open":
            sp.add_argument("--all", action="store_true", help="also decks that already have a PDF")
        if name == "build":
            sp.add_argument("--no-preview", action="store_true")
        if name == "links":
            sp.add_argument("--ids", help="JSON of Drive ids from the Google Drive connector (Windows)")
        if name == "export":
            sp.add_argument("--timeout", type=int, default=900)
        if name == "publish":
            sp.add_argument("--overwrite", action="store_true")
            sp.add_argument("--force", action="store_true", help="publish even if checks fail")
    args = ap.parse_args()
    if args.cmd != "doctor" and Presentation is None:
        die("python-pptx is not installed: run scripts/setup.sh first")
    {"doctor": cmd_doctor, "links": cmd_links, "open": cmd_open, "pdfs": cmd_pdfs, "plan": cmd_plan, "build": cmd_build, "export": cmd_export,
     "publish": cmd_publish, "check": cmd_check}[args.cmd](args)


if __name__ == "__main__":
    main()
