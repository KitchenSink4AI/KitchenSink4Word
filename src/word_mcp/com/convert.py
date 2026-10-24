"""File-format conversions through a dedicated invisible Word instance.

Same discipline as com/bridge.py, guaranteed by reusing its `_word` context
manager: every call gets its OWN invisible DispatchEx instance (never
attaches to the user's visible Word), DisplayAlerts is off, and Quit runs in
a finally block. Nothing here touches a running Word or an open document.
"""

from __future__ import annotations

from pathlib import Path

from ..core import deadline as _deadline
from ..core import doctype as _doctype
from ..core.errors import DocumentNotFound, WordMcpError
from . import callargs as _args
from .bridge import (
    COM_DEFAULT_TIMEOUT_S,
    _WD_DO_NOT_SAVE,
    _bounded_op,
    _hand_to_word,
    _refuse_crash_recorded,
    _word,
)

_WD_FORMAT_DOCX_DEFAULT = 16  # wdFormatDocumentDefault (.docx)
_WD_STAT_WORDS = 0  # wdStatisticWords
_WD_STAT_PAGES = 2  # wdStatisticPages

# Below this many words the conversion almost certainly found no text layer.
_SCANNED_PDF_WORD_FLOOR = 5


@_bounded_op("com_import_pdf", default=COM_DEFAULT_TIMEOUT_S)
def import_pdf(pdf_path: str, output_path: str | None = None) -> dict:
    """Convert a PDF to .docx via Word's built-in PDF reflow.

    Word opens the PDF (ConfirmConversions off; the one-time "Word will now
    convert your PDF" alert is suppressed by DisplayAlerts=0) and the
    reflowed document is saved as .docx. Output defaults to the PDF's path
    with a .docx extension; an existing output file is refused, never
    overwritten. The produced .docx is validated by a DocxPackage
    round-trip (full ZIP + XML well-formedness check) before returning.

    Honesty about quality: reflow fidelity depends entirely on the PDF's
    internal structure. Text-based PDFs convert well; complex layouts
    (multi-column, heavy tables) may reflow imperfectly; scanned image PDFs
    have no text layer and produce little or no text — Word does not OCR.
    A near-zero word count in the result triggers a warning saying exactly
    that.
    """
    from ..core.sandbox import check_path

    pdf_path = check_path(pdf_path, "PDF import source")
    if output_path:
        output_path = check_path(output_path, "PDF import output")
        from ..core.safesave import refuse_protected_output
        refuse_protected_output(output_path, pdf_path, purpose="write the converted document")
    src = Path(pdf_path)
    from ..core.safesave import exists_after_swap

    if not exists_after_swap(src):  # an export may be replacing it this instant
        raise DocumentNotFound(f"no file at {pdf_path}")
    if src.suffix.lower() != ".pdf":
        raise WordMcpError(
            f"import_pdf expects a .pdf, got {src.suffix!r}; for other "
            "formats open the file in Word manually"
        )
    # magic-byte check: Word "successfully" text-fallback-imports a renamed
    # text file after a ~30s stall; a non-PDF deserves a typed refusal
    with open(src, "rb") as fh:
        if fh.read(5) != b"%PDF-":
            raise WordMcpError(
                f"{src.name} is not a PDF (missing %PDF- header); rename "
                "tricks do not survive the magic-byte check"
            )
        # an encrypted PDF names its /Encrypt dictionary in the trailer
        # (or the cross-reference stream at the end); Word would ask for the
        # password in a dialog. Refused before Word starts.
        fh.seek(0, 2)
        size = fh.tell()
        fh.seek(max(0, size - 65536))
        tail = fh.read()
    if b"/Encrypt" in tail:
        from ..core.errors import DocumentProtected

        raise DocumentProtected(
            f"{src.name} is a password-protected PDF. Word would ask for the "
            "password, which this server's hidden Word cannot answer. Save an "
            "unprotected copy of the PDF and import that."
        )
    # a PDF whose import a Word did not survive carries Word's
    # crash record, and Word would stop to ask before opening it again.
    _refuse_crash_recorded(src)
    out = Path(output_path) if output_path else src.with_suffix(".docx")
    if out.exists():
        raise WordMcpError(
            f"output already exists: {out}: refusing to overwrite; pass a "
            "different output_path or remove the file first"
        )
    if not out.parent.exists():
        raise WordMcpError(
            f"output directory does not exist: {out.parent}; create it "
            "first (Word's converter cannot)"
        )

    try:
        with _word() as app:
            _hand_to_word(src)  # a Word ended mid-open leaves a record
            doc = _args.call(
                app.Documents.Open, "Documents.Open",
                FileName=str(src.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                # a password-protected PDF makes Word raise, not ask.
                PasswordDocument="ks4w-not-a-password-7f3c",
            )
            try:
                _deadline.commit_or_raise("the PDF import")  # before Word saves
                _hand_to_word(out)  # the document takes this name
                _args.call(
                    doc.SaveAs2, "Document.SaveAs2",
                    FileName=str(out.resolve()),
                    FileFormat=_doctype.save_format(out, _WD_FORMAT_DOCX_DEFAULT),
                )
                words = int(doc.ComputeStatistics(_WD_STAT_WORDS))
                pages = int(doc.ComputeStatistics(_WD_STAT_PAGES))
            finally:
                doc.Close(_WD_DO_NOT_SAVE)
    except WordMcpError:
        raise
    except Exception as exc:
        raise WordMcpError(
            f"Word could not convert {src.name}: {exc}; the PDF may be "
            "encrypted, damaged, or the output location unwritable"
        ) from exc

    if not out.exists():
        raise WordMcpError("Word reported success but produced no output")

    # Validate: the produced .docx must survive our own load/save round-trip
    # (ZIP integrity, document.xml present, every XML part well-formed).
    from ..core.package import DocxPackage

    pkg = DocxPackage(out)
    pkg.save(do_backup=False)
    save_warning = " ".join(getattr(pkg, "last_identity_warnings", None) or [])
    from ..ops.read import body_items

    paragraphs = sum(
        1 for kind, _, _ in body_items(pkg) if kind == "paragraph"
    )

    result = {
        "docx": str(out),
        "bytes": out.stat().st_size,
        "pages": pages,
        "words": words,
        "paragraphs": paragraphs,
        "note": (
            "Word's PDF reflow: fidelity depends on the PDF's internal "
            "structure: text-based PDFs convert well; complex layouts may "
            "reflow imperfectly and need review"
        ),
    }
    if save_warning:
        result["save_warning"] = save_warning
    if words <= _SCANNED_PDF_WORD_FLOOR:
        result["warning"] = (
            f"result contains little or no text (word count {words}); the "
            "PDF is likely a scanned image; Word's reflow does not OCR, so "
            "the page content was not recovered as text"
        )
    return result
