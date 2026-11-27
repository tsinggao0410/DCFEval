"""Zero-dependency pure-Python multi-page PDF 1.4 generator for realistic SEC 10-K filings.

Generates crisp, standard selectable-text multi-page PDFs (Courier/Helvetica) readable by
`pypdf`, `pdftotext`, `pdfplumber`, Preview, and Adobe Reader with zero external deps.
"""

from __future__ import annotations

from pathlib import Path


def _pdf_escape(text: str) -> str:
    # Ensure pure ASCII safe text for Type1 standard fonts
    safe = (
        text.replace("\u2014", "--")
        .replace("\u2013", "-")
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2022", "*")
        .replace("\u00a0", " ")
    )
    safe = safe.encode("ascii", "replace").decode("ascii")
    return safe.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def write_text_pdf(
    out_path: Path,
    title: str,
    header_right: str,
    lines: list[str],
    lines_per_page: int = 56,
) -> None:
    """Render structured lines (with optional '===PAGEBREAK===' markers) into a clean PDF."""
    pages: list[list[str]] = []
    cur: list[str] = []
    for raw_line in lines:
        if raw_line == "===PAGEBREAK===":
            if cur:
                pages.append(cur)
                cur = []
            continue
        # Soft-wrap lines > 94 chars cleanly
        line = raw_line
        while len(line) > 94:
            split_at = line.rfind(" ", 0, 94)
            if split_at <= 30:
                split_at = 94
            cur.append(line[:split_at])
            line = "    " + line[split_at:].lstrip()
            if len(cur) >= lines_per_page:
                pages.append(cur)
                cur = []
        cur.append(line)
        if len(cur) >= lines_per_page:
            pages.append(cur)
            cur = []
    if cur:
        pages.append(cur)

    # PDF object numbering:
    # 1: Catalog, 2: Pages, 3: Font Courier, 4: Font Helvetica-Bold
    # For each page i (0..P-1): page_obj = 5 + 2*i, content_obj = 6 + 2*i
    objs: dict[int, bytes] = {}
    num_pages = len(pages)
    page_ids = [5 + 2 * i for i in range(num_pages)]

    objs[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objs[2] = f"<< /Type /Pages /Kids [{kids}] /Count {num_pages} >>".encode("ascii")
    objs[3] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>"
    objs[4] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"

    for idx, page_lines in enumerate(pages):
        page_id = 5 + 2 * idx
        content_id = 6 + 2 * idx
        cmds: list[str] = []

        # Top running header
        cmds.append("BT")
        cmds.append("/F2 9 Tf")
        cmds.append(f"42 758 Td ({_pdf_escape(title)}) Tj")
        cmds.append("ET")
        cmds.append("BT")
        cmds.append("/F1 8 Tf")
        cmds.append(f"410 758 Td ({_pdf_escape(header_right)}) Tj")
        cmds.append("ET")
        cmds.append("0.6 w 42 752 m 570 752 l S")

        # Body lines in crisp monospace Courier 8.5pt (preserves aligned financial tables!)
        y = 736.0
        for ln in page_lines:
            is_heading = ln.startswith("NOTE ") or ln.startswith("ITEM ") or ln.startswith("PART ")
            font = "/F2 9.5 Tf" if is_heading else "/F1 8.5 Tf"
            cmds.append(f"BT {font} 42 {y:.1f} Td ({_pdf_escape(ln)}) Tj ET")
            y -= 12.2

        # Bottom footer with page number
        cmds.append("0.4 w 42 36 m 570 36 l S")
        cmds.append(f"BT /F1 8 Tf 265 24 Td (Page {idx + 1} of {num_pages}) Tj ET")

        stream_bytes = ("\n".join(cmds) + "\n").encode("ascii")
        objs[content_id] = (
            f"<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii")
            + stream_bytes
            + b"endstream"
        )
        objs[page_id] = (
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> "
            f"/Contents {content_id} 0 R >>"
        ).encode("ascii")

    # Assemble binary PDF with exact xref byte offsets
    buf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: dict[int, int] = {}
    max_id = max(objs.keys())
    for oid in range(1, max_id + 1):
        offsets[oid] = len(buf)
        buf.extend(f"{oid} 0 obj\n".encode("ascii"))
        buf.extend(objs[oid])
        buf.extend(b"\nendobj\n")

    xref_pos = len(buf)
    buf.extend(f"xref\n0 {max_id + 1}\n".encode("ascii"))
    buf.extend(b"0000000000 65535 f \n")
    for oid in range(1, max_id + 1):
        buf.extend(f"{offsets[oid]:010d} 00000 n \n".encode("ascii"))

    buf.extend(
        f"trailer\n<< /Size {max_id + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(bytes(buf))
