"""
End-to-end pipeline: extract FreeText/Textbox comments from a PDF drawing
and write them into the Comment Resolution Sheet Excel template.

Usage:
    python pdf_to_comment_sheet.py input.pdf output.xlsx \
        --project-title "..." --drawing-title "..." \
        --doc-no "D3-PC-TE-IBD-CS-DCO-901" --rev "Rev. 02" --date "Date - 29-05-2026"
"""
import argparse
import fitz  # PyMuPDF
from generate_comment_sheet import build_comment_sheet


def extract_comments_from_pdf(pdf_path, rev_number=2, annot_subject="Textbox"):
    """
    Extracts all FreeText/Textbox annotations (i.e. the red comment callouts)
    from every page of the PDF, in the order they appear on each page.
    Returns a list of dicts ready for build_comment_sheet().
    """
    doc = fitz.open(pdf_path)
    comments = []
    sno = 1
    for page_index, page in enumerate(doc):
        for annot in page.annots():
            if annot.info.get("subject") == annot_subject:
                text = (annot.info.get("content") or "").strip()
                if not text:
                    continue
                comments.append({
                    "sno": sno,
                    "rev": rev_number,
                    "comment": text,
                    "page": page_index + 1,   # kept for reference; not written to sheet by default
                    "resolution": "",
                    "status": "",
                })
                sno += 1
    return comments


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf_path")
    ap.add_argument("output_path")
    ap.add_argument("--project-title", default="POLYCARBONATE, OFFSITE AND UTILITIES D3 COMPLEX")
    ap.add_argument("--drawing-title", default="ARCHITECTURAL GUIDE DRAWING-ADMIN,\nRECREATION AND OHC")
    ap.add_argument("--doc-no", default="D3-PC-TE-IBD-CS-DCO-901")
    ap.add_argument("--rev", default="Rev. 02")
    ap.add_argument("--date", default="Date - 29-05-2026")
    ap.add_argument("--rev-number", type=int, default=2)
    args = ap.parse_args()

    comments = extract_comments_from_pdf(args.pdf_path, rev_number=args.rev_number)
    print(f"Extracted {len(comments)} comments from {args.pdf_path}")

    build_comment_sheet(
        comments=comments,
        project_title=args.project_title,
        drawing_title=args.drawing_title,
        doc_no=args.doc_no,
        rev=args.rev,
        date=args.date,
        output_path=args.output_path,
    )
    print(f"Saved -> {args.output_path}")


if __name__ == "__main__":
    main()
