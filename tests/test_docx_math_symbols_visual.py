"""Visual test for the symbols of an equation in the PDF of a DOCX.

It converts its document through the service and compares the page of the PDF with the reference
(see tests/visual.py).
"""

from __future__ import annotations

from tests.test_container import TestParameters
from tests.test_docx_formulas_in_tables_visual import _docx_to_pdf
from tests.visual import assert_pages_match


def test_the_strokes_of_a_symbol_are_as_thick_as_each_other(test_parameters: TestParameters):
    """Word draws the lower bar of a plus-minus as thin as its upper one, and a down arrow with a whole head.

    The lower bar was more than twice as thick, and the head of the arrow was cut at the baseline.
    """
    formulas = ["x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}", "a \\mp b \\leq c \\geq d \\neq e", "a \\uparrow b \\downarrow c \\rightarrow d", "\\sum_{i=0}^{n} i^2 \\subseteq \\int_0^1 x\\,dx"]
    # assert_pages_match lets 0.2% of the pixels differ, more than the bars of a few symbols
    formulas += ["a" + " \\pm b \\mp c" * 8] * 12
    body = "".join(f'<p>Formula:</p><p><script type="math/tex; mode=display">{formula}</script></p>' for formula in formulas)
    docx = test_parameters.request_session.post(f"{test_parameters.base_url}/convert/html/to/docx", data=f"<html><body>{body}</body></html>".encode())
    assert docx.status_code == 200, docx.text

    assert_pages_match("symbols_of_equations", _docx_to_pdf(test_parameters, docx.content))
