#!/usr/bin/env python3
"""
Streamlit UI for common document conversions.

Run (use ``python -m`` if the ``streamlit`` command is not on PATH):
    python -m streamlit run streamlit_convert_app.py
"""

from __future__ import annotations

import zipfile
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

import streamlit as st


def _md_extensions() -> list[str]:
    return ["extra", "tables", "fenced_code", "nl2br", "sane_lists"]


def convert_docx_to_markdown_bytes(docx_bytes: bytes, base_name: str) -> tuple[bytes, str | None]:
    """
    Returns (zip_bytes, None) when images were extracted, else (md_bytes, None).
    Second value reserved for warnings string.
    """
    from docx_to_md import convert_docx_to_md, resolve_images_dir

    with TemporaryDirectory() as td:
        root = Path(td)
        docx_path = root / f"{base_name}.docx"
        docx_path.write_bytes(docx_bytes)
        md_path = root / f"{base_name}.md"
        images_dir = resolve_images_dir(md_path, None)
        messages = convert_docx_to_md(docx_path, md_path, images_dir)
        md_text = md_path.read_text(encoding="utf-8")
        warn = None
        if messages:
            warn = "\n".join(
                m.message if hasattr(m, "message") else str(m) for m in messages
            )
        has_images = images_dir.exists() and any(images_dir.iterdir())
        if has_images:
            zbuf = BytesIO()
            with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(md_path.name, md_text.encode("utf-8"))
                for f in sorted(images_dir.rglob("*")):
                    if f.is_file():
                        arc = f.relative_to(root).as_posix()
                        zf.write(f, arcname=arc)
            return zbuf.getvalue(), warn
        return md_text.encode("utf-8"), warn


def convert_markdown_to_pdf_bytes(md_text: str, resource_dir: Path | None = None) -> bytes:
    import fitz
    import markdown

    body = markdown.markdown(md_text, extensions=_md_extensions())
    css = """
    body { font-family: sans-serif; font-size: 11pt; line-height: 1.35; }
    code { font-size: 9.5pt; }
    pre { font-size: 9pt; background: #f4f4f4; padding: 8px; }
    table { border-collapse: collapse; width: 100%; }
    th, td { border: 1px solid #ccc; padding: 4px; vertical-align: top; }
    """
    html = (
        "<!DOCTYPE html><html><head><meta charset='utf-8'>"
        f"<style>{css}</style></head><body>"
        + body
        + "</body></html>"
    )
    archive = fitz.Archive(str(resource_dir)) if resource_dir and resource_dir.is_dir() else None

    buf = BytesIO()
    mediabox = fitz.paper_rect("a4")
    where = mediabox + (36, 36, -36, -36)
    writer = fitz.DocumentWriter(buf)
    story = fitz.Story(html, archive=archive)
    while True:
        device = writer.begin_page(mediabox)
        more, filled = story.place(where)
        story.draw(device, filled)
        writer.end_page()
        if not more:
            break
    writer.close()
    return buf.getvalue()


def convert_pdf_to_markdown_bytes(pdf_bytes: bytes) -> str:
    import fitz

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    parts: list[str] = []
    for i, page in enumerate(doc):
        text = page.get_text("text")
        if text.strip():
            parts.append(f"<!-- Page {i + 1} -->\n\n{text.strip()}")
    doc.close()
    return "\n\n---\n\n".join(parts) if parts else ""


def convert_markdown_to_docx_bytes(md_text: str, title: str) -> bytes:
    import markdown
    from html2docx import html2docx

    body = markdown.markdown(md_text, extensions=_md_extensions())
    html = (
        "<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>"
        + body
        + "</body></html>"
    )
    return html2docx(html, title).getvalue()


def main() -> None:
    st.set_page_config(page_title="Document converter", layout="centered")
    st.title("Document converter")
    st.caption("Convert between DOCX, Markdown, and PDF.")

    choice = st.radio(
        "Choose conversion",
        (
            "DOCX → Markdown",
            "Markdown → PDF",
            "PDF → Markdown",
            "Markdown → DOCX",
        ),
        horizontal=False,
    )

    if choice == "DOCX → Markdown":
        st.subheader("DOCX → Markdown")
        up = st.file_uploader("Word document", type=["docx"], key="docx_in")
        if up and st.button("Convert", key="docx_btn"):
            base = Path(up.name).stem
            try:
                out, warn = convert_docx_to_markdown_bytes(up.getvalue(), base)
            except Exception as e:
                st.error(f"Conversion failed: {e}")
                return
            if warn:
                st.warning(warn)
            if out[:2] == b"PK":
                st.download_button(
                    "Download ZIP (Markdown + images)",
                    data=out,
                    file_name=f"{base}.zip",
                    mime="application/zip",
                )
            else:
                st.download_button(
                    "Download Markdown",
                    data=out,
                    file_name=f"{base}.md",
                    mime="text/markdown; charset=utf-8",
                )

    elif choice == "Markdown → PDF":
        st.subheader("Markdown → PDF")
        up = st.file_uploader("Markdown file", type=["md", "markdown"], key="md_pdf_in")
        if up and st.button("Convert", key="md_pdf_btn"):
            text = up.getvalue().decode("utf-8", errors="replace")
            with TemporaryDirectory() as td:
                root = Path(td)
                (root / up.name).write_bytes(up.getvalue())
                res_dir = root
                try:
                    pdf = convert_markdown_to_pdf_bytes(text, resource_dir=res_dir)
                except Exception as e:
                    st.error(f"Conversion failed: {e}")
                    return
            st.download_button(
                "Download PDF",
                data=pdf,
                file_name=f"{Path(up.name).stem}.pdf",
                mime="application/pdf",
            )

    elif choice == "PDF → Markdown":
        st.subheader("PDF → Markdown")
        st.info("Extracts plain text per page (not layout-perfect). Complex PDFs may need manual cleanup.")
        up = st.file_uploader("PDF file", type=["pdf"], key="pdf_md_in")
        if up and st.button("Convert", key="pdf_md_btn"):
            try:
                md = convert_pdf_to_markdown_bytes(up.getvalue())
            except Exception as e:
                st.error(f"Conversion failed: {e}")
                return
            st.download_button(
                "Download Markdown",
                data=md.encode("utf-8"),
                file_name=f"{Path(up.name).stem}.md",
                mime="text/markdown; charset=utf-8",
            )

    else:
        st.subheader("Markdown → DOCX")
        up = st.file_uploader("Markdown file", type=["md", "markdown"], key="md_docx_in")
        if up and st.button("Convert", key="md_docx_btn"):
            text = up.getvalue().decode("utf-8", errors="replace")
            base = Path(up.name).stem
            try:
                docx = convert_markdown_to_docx_bytes(text, title=base)
            except Exception as e:
                st.error(f"Conversion failed: {e}")
                return
            st.download_button(
                "Download Word document",
                data=docx,
                file_name=f"{base}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )


if __name__ == "__main__":
    main()
