"""
Core resume generation. Stateless: takes bytes in, returns bytes out. No disk I/O.
"""

import io
import re
import zipfile
from xml.etree import ElementTree as ET

from jinja2 import Environment, StrictUndefined
from jinja2.exceptions import UndefinedError, TemplateSyntaxError
from docxtpl import DocxTemplate
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING


class TemplateError(Exception):
    """Raised when the uploaded template is malformed or rendering fails."""


# ---------------------------------------------------------------------------
# Bullet / list normalization (post-render cleanup)
# ---------------------------------------------------------------------------
LIST_STYLE_CANDIDATES = {
    "List Bullet",
    "List Paragraph",
    "Bullet",
    "List Bullet 2",
    "List Bullet 3",
    "Body Text List",
}

BULLET_PREFIXES = ("•", "-", "–", "—", "*")


def _tighten_list_paragraph(p):
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.line_spacing = 1


def _is_list_style(paragraph):
    try:
        return paragraph.style and paragraph.style.name in LIST_STYLE_CANDIDATES
    except Exception:
        return False


def _remove_paragraph(paragraph):
    p = paragraph._element
    parent = p.getparent()
    parent.remove(p)
    p._p = p._element = None


def _normalize_bullets(doc: Document):
    prev_was_list = False
    to_delete = []

    for p in doc.paragraphs:
        txt = p.text.strip()

        if txt.startswith(BULLET_PREFIXES):
            raw = p.text
            new_text = raw.lstrip("".join(BULLET_PREFIXES)).lstrip(" \t")
            p.text = new_text if new_text else ""
            try:
                p.style = doc.styles["List Bullet"]
            except KeyError:
                p.style = doc.styles["List Paragraph"]

        if _is_list_style(p):
            _tighten_list_paragraph(p)
            if prev_was_list and txt == "":
                to_delete.append(p)
            prev_was_list = True
        else:
            prev_was_list = False

    for p in to_delete:
        _remove_paragraph(p)


# ---------------------------------------------------------------------------
# Markdown bold (**foo**) handling
# ---------------------------------------------------------------------------
# We do NOT use docxtpl's RichText for bold. Reason: RichText only renders
# inside `{{r KEY }}` placeholders, not `{{ KEY }}`, which forces users to
# write a non-obvious template syntax — and any string they forget the `r` on
# silently renders as empty. Instead, we let Jinja substitute plain strings
# (with literal `**...**` markers preserved), then walk the rendered document
# and split runs so the marked text becomes bold. Users only ever need
# `{{ KEY }}` in their templates.

_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")


def _apply_bold_in_paragraph(paragraph):
    """If the paragraph text contains **bold** markers, rebuild its runs
    so the marked spans are bold and the markers are removed."""
    full = paragraph.text
    if "**" not in full:
        return
    # Quick guard: if there's no closed ** pair, leave it alone.
    if not _BOLD_RE.search(full):
        return

    # Capture original formatting from the first run as the "base" style.
    base_run = paragraph.runs[0] if paragraph.runs else None

    # Tokenize: alternate (plain, bold, plain, bold, ...).
    tokens = []
    last_end = 0
    for m in _BOLD_RE.finditer(full):
        if m.start() > last_end:
            tokens.append((full[last_end:m.start()], False))
        tokens.append((m.group(1), True))
        last_end = m.end()
    if last_end < len(full):
        tokens.append((full[last_end:], False))

    # Wipe existing runs.
    for r in list(paragraph.runs):
        r._element.getparent().remove(r._element)

    # Rebuild runs preserving font name/size from the base run where possible.
    base_font_name = base_run.font.name if base_run else None
    base_font_size = base_run.font.size if base_run else None

    for text, is_bold in tokens:
        if not text:
            continue
        new_run = paragraph.add_run(text)
        new_run.bold = is_bold or None
        if base_font_name:
            new_run.font.name = base_font_name
        if base_font_size:
            new_run.font.size = base_font_size


def _apply_bold_throughout(doc):
    for p in doc.paragraphs:
        _apply_bold_in_paragraph(p)
    # Tables too — paragraphs inside cells are not in doc.paragraphs.
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _apply_bold_in_paragraph(p)


# ---------------------------------------------------------------------------
# Template inspection — find Jinja2 keys the user must supply
# ---------------------------------------------------------------------------
# Matches `{{ KEY }}`, `{{ KEY.attr }}`, `{% for x in KEY %}`, `{%p for x in KEY %}`,
# `{%tr for ... %}` (table rows), `{%tc for ... %}` (table cells). We extract
# the top-level identifier (before any dot, bracket, filter, or operator).
_JINJA_VAR_RE = re.compile(r"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)")
_JINJA_FOR_RE = re.compile(r"\{%[ptrc]*\s*for\s+\w+\s+in\s+([A-Za-z_][A-Za-z0-9_]*)")
_JINJA_IF_RE = re.compile(r"\{%[ptrc]*\s*if\s+([A-Za-z_][A-Za-z0-9_]*)")

# Loop variables themselves are NOT user-supplied — they're bound by `{% for x in LIST %}`.
_JINJA_LOOPVAR_RE = re.compile(r"\{%[ptrc]*\s*for\s+(\w+)\s+in\s+")


def extract_template_keys(template_bytes: bytes) -> set:
    """
    Return the set of top-level Jinja2 identifiers the template references.
    Loop-bound variables are excluded.
    """
    try:
        zf = zipfile.ZipFile(io.BytesIO(template_bytes))
    except zipfile.BadZipFile as e:
        raise TemplateError(
            "Uploaded file is not a valid .docx (a .docx is a zip archive)."
        ) from e

    # Collect text from all parts of the docx that may contain template tags:
    # main document, headers, footers, footnotes/endnotes.
    relevant = [
        n for n in zf.namelist()
        if n.startswith("word/") and n.endswith(".xml")
        and any(s in n for s in ("document", "header", "footer", "footnotes", "endnotes"))
    ]

    full_text_parts = []
    for name in relevant:
        try:
            xml_bytes = zf.read(name)
        except KeyError:
            continue
        # Strip XML tags so Jinja syntax that got split across runs is reunited
        # in the visible text. We use ElementTree for robustness.
        try:
            root = ET.fromstring(xml_bytes)
            # Concatenate all text and tail values across the tree
            text = "".join(
                t for el in root.iter() for t in (el.text, el.tail) if t
            )
            full_text_parts.append(text)
        except ET.ParseError:
            # Fallback: regex-strip tags
            full_text_parts.append(re.sub(rb"<[^>]+>", b" ", xml_bytes).decode("utf-8", "ignore"))

    full_text = "\n".join(full_text_parts)

    var_keys = set(_JINJA_VAR_RE.findall(full_text))
    for_keys = set(_JINJA_FOR_RE.findall(full_text))
    if_keys = set(_JINJA_IF_RE.findall(full_text))
    loop_vars = set(_JINJA_LOOPVAR_RE.findall(full_text))

    # Loop-bound names are not user-supplied; remove them.
    keys = (var_keys | for_keys | if_keys) - loop_vars

    # Filter out Jinja built-ins / common keywords that aren't user-supplied.
    builtins = {"loop", "true", "false", "none", "True", "False", "None"}
    keys = {k for k in keys if k not in builtins}

    return keys


# ---------------------------------------------------------------------------
# Main entry: bytes in, bytes out
# ---------------------------------------------------------------------------
def generate_resume_bytes(json_data: dict, template_bytes: bytes) -> bytes:
    """
    Render `template_bytes` (a .docx with Jinja2 placeholders) using `json_data`.
    Returns the rendered .docx as bytes. Performs in-memory bullet/spacing cleanup
    and applies markdown bold (**foo**) post-render.
    """
    if not template_bytes:
        raise TemplateError("Template is empty.")

    # Render with docxtpl, using StrictUndefined so missing keys raise instead
    # of silently rendering as empty strings.
    jinja_env = Environment(undefined=StrictUndefined)
    try:
        doc = DocxTemplate(io.BytesIO(template_bytes))
        doc.render(json_data, jinja_env=jinja_env)
    except UndefinedError as e:
        raise TemplateError(
            f"Template references a key not present in your JSON: {e}"
        ) from e
    except TemplateSyntaxError as e:
        raise TemplateError(
            f"Template has invalid Jinja2 syntax: {e}"
        ) from e
    except zipfile.BadZipFile as e:
        raise TemplateError(
            "Uploaded file is not a valid .docx (a .docx is a zip archive)."
        ) from e
    except Exception as e:
        raise TemplateError(f"Failed to render template: {e}") from e

    rendered_buf = io.BytesIO()
    doc.save(rendered_buf)
    rendered_buf.seek(0)

    # Post-process: bold spans, bullet normalization, tighten spacing
    d = Document(rendered_buf)
    _apply_bold_throughout(d)
    _normalize_bullets(d)
    for p in d.paragraphs:
        if _is_list_style(p):
            _tighten_list_paragraph(p)

    out_buf = io.BytesIO()
    d.save(out_buf)
    return out_buf.getvalue()
