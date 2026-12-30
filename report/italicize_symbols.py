"""Italicize statistical and mathematical symbols (M, SD, n, k, p) in the report (APA 7).

Run after build_report.py:
    .venv\\Scripts\\python.exe report\\build_report.py
    .venv\\Scripts\\python.exe report\\italicize_symbols.py

The symbol list follows the APA 7 convention that statistical symbols are set
in italics: M (mean), SD (standard deviation), and n when it is used as a
sample-size symbol followed by an equals sign (e.g., "n = 4,050"). "F1" is
kept upright because it is the name of a score, not a statistical symbol.
"""

import copy
import re
import sys

from docx import Document
from docx.text.run import Run

SYMBOL = re.compile(r"(\bSD\b|\bM\b|\bn(?=\s*=)|\bk(?=\s*=)|\bp(?=\s*=))")


def italicize(run):
    """Split a run so that each statistical symbol sits in its own italic run."""
    text = run.text
    parts = SYMBOL.split(text)
    if len(parts) == 1:
        return 0
    last = run._r
    for index, part in enumerate(parts):
        if not part:
            continue
        element = copy.deepcopy(run._r)
        piece = Run(element, run._parent)
        piece.text = part
        if index % 2:
            piece.italic = True
        last.addnext(element)
        last = element
    run._r.getparent().remove(run._r)
    return len(parts) // 2


def italicize_paragraphs(paragraphs):
    total = 0
    for paragraph in paragraphs:
        for run in list(paragraph.runs):
            if run.text:
                total += italicize(run)
    return total


def main(path):
    """Apply italics to the body (before References) and to every table cell."""
    document = Document(path)
    body = []
    for paragraph in document.paragraphs:
        if paragraph.text.strip() == "References":
            break
        body.append(paragraph)
    total = italicize_paragraphs(body)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                total += italicize_paragraphs(cell.paragraphs)
    document.save(path)
    print(f"Italicized {total} symbols in {path}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "report/module_summary.docx")
