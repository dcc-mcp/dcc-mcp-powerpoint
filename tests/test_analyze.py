"""Analyzer tests — defect deck must be flagged, healthy checks never guess."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

from PIL import ImageFont as _ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from dcc_mcp_powerpoint import analyze
from dcc_mcp_powerpoint.analyze import analyze_deck

ROOT = Path(__file__).resolve().parent.parent
EXAMPLE_DECK = ROOT / "examples/output/draft-dcc-mcp-framework-intro.pptx"


class _FakeFont:
    """Deterministic font metrics so tests do not depend on installed fonts."""

    def __init__(self, char_width_px: float = 20.0, line_height_px: int = 72) -> None:
        self.char_width_px = char_width_px
        self.line_height_px = line_height_px

    def getlength(self, text: str) -> float:
        if "→" in text:  # unsupported glyph, like the bitmap font on Pillow 10.0
            raise UnicodeEncodeError("latin-1", text, 0, 1, "unsupported glyph")
        return len(text) * self.char_width_px

    def getmetrics(self) -> tuple[int, int]:
        return self.line_height_px, 0


def _no_fonts() -> dict[str, str]:
    """Simulate a host without any named font: only the bundled fallback."""
    return {analyze.DEFAULT_FONT_KEY: analyze.DEFAULT_FONT_KEY}


def _build_single_run_deck(path: Path, text: str, width_in: float, height_in: float, size_pt: float) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(width_in), Inches(height_in))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size_pt)
    prs.save(str(path))


def _default_font(fake: _FakeFont):
    def factory(**kwargs):  # accept size=... on any Pillow version
        return fake

    return factory


def _build_defect_deck(path: Path) -> None:
    from PIL import Image

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # structure: text overflow (tiny box, long text)
    tiny = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(0.6), Inches(0.35))
    tiny.text_frame.text = "this is a long line that cannot possibly fit inside a tiny box"
    # structure: out-of-bounds (beyond the right slide edge)
    rogue = slide.shapes.add_textbox(Inches(12.5), Inches(2), Inches(2.0), Inches(0.5))
    rogue.text_frame.text = "rogue"
    # format: non-brand font
    odd = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(4), Inches(0.6))
    run = odd.text_frame.paragraphs[0].add_run()
    run.text = "Comic Sans text"
    run.font.name = "Comic Sans MS"
    # format: low contrast (white text on white fill)
    low = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(3), Inches(0.6))
    low.fill.solid()
    low.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    lrun = low.text_frame.paragraphs[0].add_run()
    lrun.text = "invisible text"
    lrun.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # content: picture without alt text
    png = path.parent / "pixel.png"
    Image.new("RGB", (32, 32), (77, 157, 224)).save(png)
    slide.shapes.add_picture(str(png), Inches(6), Inches(4), height=Inches(0.5))
    prs.save(str(path))


def test_analyzer_flags_all_defect_classes(tmp_path: Path) -> None:
    deck = tmp_path / "defects.pptx"
    _build_defect_deck(deck)
    report = analyze_deck(deck)
    assert report["success"], report
    assert report["count"] >= 5, report
    buckets = {issue["bucket"] for issue in report["issues"]}
    assert {"structure", "format", "content"} <= buckets, report["per_bucket"]
    for issue in report["issues"]:
        assert issue["path"].startswith("/slide["), issue
    structure = [i for i in report["issues"] if i["bucket"] == "structure"]
    overflow = [i for i in structure if "overflow" in i["message"]]
    bounds = [i for i in structure if "edge" in i["message"]]
    assert overflow and overflow[0]["hint"], "overflow issue missing with hint"
    assert bounds, "out-of-bounds issue missing"
    fmt = [i for i in report["issues"] if i["bucket"] == "format"]
    assert any("Comic Sans" in i["message"] for i in fmt), "brand-font issue missing"
    assert any("contrast" in i["message"] for i in fmt), "contrast issue missing"
    content = [i for i in report["issues"] if i["bucket"] == "content"]
    assert any("alt text" in i["message"] for i in content), "alt-text issue missing"


def test_analyzer_handles_missing_file() -> None:
    report = analyze_deck(tmp_path_fixture := Path("F:/github/dcc-mcp-PowerPoint") / "does-not-exist.pptx")
    assert not report["success"]
    assert "not found" in report["reason"]
    _ = tmp_path_fixture


def test_analyzer_runs_on_the_showcase_deck() -> None:
    if not EXAMPLE_DECK.is_file():
        import pytest

        pytest.skip("showcase deck not generated")
    report = analyze_deck(EXAMPLE_DECK)
    assert report["success"], report
    # The showcase deck is validated clean structurally; analysis must not
    # crash and every issue must carry a path.
    for issue in report["issues"]:
        assert issue["path"].startswith("/slide["), issue


def test_no_font_unsupported_glyph_does_not_abort_report(tmp_path: Path) -> None:
    """A bitmap font that cannot measure an arrow glyph must not abort the whole report."""
    deck = tmp_path / "arrow.pptx"
    _build_single_run_deck(deck, "Project → next", 6, 1, 18)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont())
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert report["count"] >= 1  # speaker-notes issue still reported


def test_no_font_does_not_false_positive_on_wide_box(tmp_path: Path) -> None:
    """A single short line fitting a 6x1in box must not be reported as overflow."""
    deck = tmp_path / "hello.pptx"
    _build_single_run_deck(deck, "Hello world", 6, 1, 18)
    # 11 chars * 20px(4x) / 4 = 55pt < 6in; one line at 72px(4x)/4 = 18pt < 1in
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont(char_width_px=20, line_height_px=72))
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert not [i for i in report["issues"] if "overflow" in i["message"]], report


def test_no_font_tall_text_still_flags_overflow(tmp_path: Path) -> None:
    """The bundled fallback must still flag genuine overflow (no false negatives)."""
    deck = tmp_path / "tall.pptx"
    _build_single_run_deck(deck, "Hello world", 6, 0.2, 18)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont(char_width_px=20, line_height_px=72))
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert [i for i in report["issues"] if "overflow" in i["message"]], report
