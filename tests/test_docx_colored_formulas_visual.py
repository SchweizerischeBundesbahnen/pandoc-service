"""Visual test for colored formulas in the PDF of a DOCX.

It converts its document through the service and compares the page of the PDF with the reference
(see tests/visual.py).
"""

from __future__ import annotations

import io

from pypdf import PdfReader

from tests.test_container import TestParameters
from tests.test_docx_formulas_in_tables_visual import _docx_to_pdf
from tests.visual import assert_pages_match


def test_colored_operators_of_a_formula(test_parameters: TestParameters):
    """The PDF showed the markers of the service, "PMCzzzFF0000zzz + zzzPMCENDzzz", for a colored operator.

    pandoc writes an operator into the DOCX as an upright run, and since 3.15 it reads that style back.
    Word shows a red plus.
    """
    formulas = ["\\color{red}{a + \\color{blue}{b + \\color{green}{c}} + d}", "x = \\frac{-b + \\sqrt{\\color{red}{b^2 - 4ac}}}{2a}", "\\color{blue}{\\alpha \\leq 2}"]
    body = "".join(f'<p>Formula:</p><p><script type="math/tex; mode=display">{formula}</script></p>' for formula in formulas)
    docx = test_parameters.request_session.post(f"{test_parameters.base_url}/convert/html/to/docx", data=f"<html><body>{body}</body></html>".encode())
    assert docx.status_code == 200, docx.text

    pdf = _docx_to_pdf(test_parameters, docx.content)

    text = "".join(page.extract_text() for page in PdfReader(io.BytesIO(pdf)).pages)
    assert "zzz" not in text, text
    assert_pages_match("colored_operators_of_a_formula", pdf)
