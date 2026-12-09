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

    def __init__(self, char_width_px: float = 20.0, line_height_px: int = 72, space_width_px: float | None = None) -> None:
        self.char_width_px = char_width_px
        self.line_height_px = line_height_px
        self.space_width_px = space_width_px if space_width_px is not None else char_width_px

    def getlength(self, text: str) -> float:
        if "→" in text:  # unsupported glyph, like the bitmap font on Pillow 10.0
            raise UnicodeEncodeError("latin-1", text, 0, 1, "unsupported glyph")
        return sum(self.space_width_px if ch == " " else self.char_width_px for ch in text)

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


def _build_deck(
    path: Path,
    text_chunks: list[str],
    width_in: float,
    height_in: float,
    *,
    word_wrap: bool = True,
) -> None:
    """Build a single-shape deck with one run per chunk in a single paragraph.

    ``word_wrap`` is set explicitly because python-pptx defaults new textboxes
    to ``wrap="none"`` while the overflow logic treats wrapping as the norm.
    """
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(width_in), Inches(height_in))
    tf = box.text_frame
    tf.word_wrap = word_wrap
    para = tf.paragraphs[0]
    for text in text_chunks:
        run = para.add_run()
        run.text = text
        run.font.size = Pt(18)
    prs.save(str(path))


def _has_overflow(report: dict) -> bool:
    return any("overflow" in i["message"] for i in report["issues"])


def _default_font(fake: _FakeFont):
    def factory(**kwargs):  # accept size=... on any Pillow version
        return fake

    return factory


def _build_mixed_size_deck(path: Path) -> None:
    """One paragraph with a 36pt run followed by a 12pt run."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # usable width 1.25in=90pt after margins; usable height 0.32in=23pt.
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(1.45), Inches(0.42))
    tf = box.text_frame
    tf.word_wrap = True
    for text, size_pt in (("WWWW", 36), ("iiiiiiii", 12)):
        run = tf.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(size_pt)
    prs.save(str(path))


def _size_aware_font(**kwargs):
    """36pt requests (>=100px at 4x) get wide/tall metrics; 12pt get narrow."""
    if kwargs.get("size", 0) >= 100:
        return _FakeFont(char_width_px=40, line_height_px=72)  # 10pt glyph, 18pt line
    return _FakeFont(char_width_px=10, line_height_px=24)  # 2.5pt glyph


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


def test_split_runs_on_one_line_do_not_double_height(tmp_path: Path) -> None:
    """Two runs in one paragraph do not imply two lines (no false positive)."""
    deck = tmp_path / "split_hi.pptx"
    _build_deck(deck, ["H", "i"], 6, 0.42, word_wrap=True)
    # Each glyph 20px(4x)=5pt, so "Hi"=10pt wide < 6in; height 72px(4x)=18pt.
    # 0.42in usable height (~30pt after margins) fits one 18pt line but not two.
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont(char_width_px=20, line_height_px=72))
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert not _has_overflow(report), report


def test_no_wrap_reports_horizontal_overflow(tmp_path: Path) -> None:
    """With wrapping disabled, an overlong line must be flagged even when tall."""
    deck = tmp_path / "no_wrap.pptx"
    # 10*5pt=50pt width > ~0.3in usable after margins; box is tall so only
    # the horizontal-overflow branch can flag it.
    _build_deck(deck, ["MMMMMMMMMM"], 0.5, 4, word_wrap=False)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont(char_width_px=20, line_height_px=72))
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert _has_overflow(report), report


def test_word_breaks_count_three_lines(tmp_path: Path) -> None:
    """Word packing must not lose unused line-end space (no false negative)."""
    deck = tmp_path / "words.pptx"
    # M=5pt, space=2.5pt. "MMMM MMMM MMMM" total=25pt; two words=12.5pt.
    # Usable width 0.2in=14.4pt after margins -> two words don't fit -> 3 lines.
    # 3 lines * 18pt = 54pt; box 0.6in=43.2pt after margins -> overflow.
    _build_deck(deck, ["MMMM MMMM MMMM"], 0.25, 0.6, word_wrap=True)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(_FakeFont(char_width_px=20, line_height_px=72, space_width_px=10))
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert _has_overflow(report), report


def test_pillow_10_bitmap_font_detects_overflow(tmp_path: Path) -> None:
    """Pillow 10.0's unscalable bitmap font must still detect real overflow."""
    from PIL import ImageFont as RealImageFont

    bitmap = RealImageFont.load_default()  # fixed bitmap font, no getmetrics

    def pillow10_load_default(**kwargs):
        if "size" in kwargs:  # Pillow 10.0 does not accept size=
            raise TypeError("unexpected keyword argument 'size'")
        return bitmap

    deck = tmp_path / "real_bitmap.pptx"
    _build_deck(deck, ["MMMMMMMMMM"], 0.35, 4, word_wrap=False)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", pillow10_load_default
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert _has_overflow(report), report


def test_pillow_10_bitmap_font_small_text_no_false_positive(tmp_path: Path) -> None:
    """The scaled bitmap font must not falsely flag text that fits."""
    from PIL import ImageFont as RealImageFont

    bitmap = RealImageFont.load_default()

    def pillow10_load_default(**kwargs):
        if "size" in kwargs:
            raise TypeError("unexpected keyword argument 'size'")
        return bitmap

    deck = tmp_path / "real_bitmap_fit.pptx"
    _build_deck(deck, ["Hi"], 6, 1, word_wrap=True)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", pillow10_load_default
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert not _has_overflow(report), report


def test_unreadable_font_file_does_not_abort_report(tmp_path: Path) -> None:
    """A discovered but corrupt/unreadable font must skip that run, not abort."""
    deck = tmp_path / "corrupt_font.pptx"
    _build_single_run_deck(deck, "Hello world", 6, 1, 18)

    fonts = {"arial.ttf": "/unreadable/font.ttf", analyze.DEFAULT_FONT_KEY: analyze.DEFAULT_FONT_KEY}

    def broken_truetype(path, size):
        raise OSError("cannot open resource")

    with patch.object(analyze, "_resolve_fonts", lambda: fonts), patch.object(
        _ImageFont, "truetype", broken_truetype
    ):
        report = analyze_deck(deck)
    assert report["success"], report  # honesty contract: undecidable run, no crash
    assert not _has_overflow(report), report


def test_unreadable_font_keeps_other_measurable_runs(tmp_path: Path) -> None:
    """A corrupt-font run is skipped but a sibling measurable run is still checked."""
    deck = tmp_path / "corrupt_font_mixed.pptx"
    _build_mixed_size_deck(deck)  # two runs, both would resolve to arial.ttf
    fonts = {"arial.ttf": "/unreadable/font.ttf", analyze.DEFAULT_FONT_KEY: analyze.DEFAULT_FONT_KEY}
    calls = []

    def broken_truetype(path, size):
        calls.append((path, size))
        if len(calls) == 1:  # only the first run's font file is unreadable
            raise OSError("cannot open resource")
        return _FakeFont(char_width_px=40, line_height_px=72)

    with patch.object(analyze, "_resolve_fonts", lambda: fonts), patch.object(
        _ImageFont, "truetype", broken_truetype
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert len(calls) == 2  # both runs attempted; one skipped, one measured


def test_mixed_font_sizes_do_not_false_positive(tmp_path: Path) -> None:
    """A wide 36pt run + narrow 12pt run must use each run's own font width.

    Measuring all text with the largest run's font would read "WWWWiiiiiiii"
    as 8 wide glyphs (two 90pt lines) when it really fits one 50pt line.
    """
    deck = tmp_path / "mixed_sizes.pptx"
    _build_mixed_size_deck(deck)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _size_aware_font
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert not _has_overflow(report), report


def test_overlong_word_after_leading_word_counts_three_lines() -> None:
    """An overlong word must consume the current line, not discard it."""
    # usable width 25pt: M=5pt, word of 10 M=50pt needs 2 lines on its own,
    # but after "M " it starts on the current line -> 3 total.
    font = _FakeFont(char_width_px=20, line_height_px=72)  # 5pt per glyph
    assert analyze._count_lines([("M ", font), ("MMMMMMMMMM", font)], 25 * 12700) == 3
    assert analyze._count_lines([("MMMMMMMMMM", font)], 25 * 12700) == 2


def test_overlong_word_packs_characters_not_width_division() -> None:
    """Character packing, not width/line-width division, decides wrapped lines.

    Each M is 6pt (24px at 4x) and the usable width is 10pt, so only one glyph
    fits per line: "MMMM" needs 4 lines. Dividing 24pt by 10pt rounds down to 3.
    """
    font = _FakeFont(char_width_px=24, line_height_px=72)  # 6pt glyph, 18pt line
    assert analyze._count_lines([("MMMM", font)], 10 * 12700) == 4


def test_overlong_word_after_occupied_line_checks_first_glyph() -> None:
    """The first glyph of an overlong word must fit the line's remaining space.

    A line already holding 8pt text plus a 1pt gap has only 1pt left. A 6pt
    first glyph cannot fit there and must wrap; using the word's own progress
    as the occupancy signal wrongly placed it and reported 2 lines instead of 3.
    """
    wide = _FakeFont(char_width_px=32)  # 8pt glyph
    gap = _FakeFont(char_width_px=4)  # 1pt space
    mid = _FakeFont(char_width_px=24)  # 6pt glyph
    segments = [("A", wide), (" ", gap), ("BB", mid)]  # 8pt + 1pt + 6pt+6pt
    assert analyze._count_lines(segments, 10 * 12700) == 3


def test_overlong_word_overflow_not_missed_end_to_end(tmp_path: Path) -> None:
    """The width-division undercount must not hide real vertical overflow.

    "MMMM" wraps to 4 lines * 18pt = 72pt, above a 60pt usable height; the old
    division estimate returned 3 lines (54pt) and missed the overflow.
    """
    from pptx.util import Emu

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # usable width 10pt = 127000 EMU; L/R margins add 2*91440 EMU.
    # usable height 60pt = 762000 EMU; T/B margins add 2*45720 EMU.
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Emu(309880), Emu(853440))
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = "MMMM"
    deck = tmp_path / "overlong_wrap.pptx"
    prs.save(str(deck))
    # 6pt glyph (24px at 4x), 18pt line (72px at 4x)
    font = _FakeFont(char_width_px=24, line_height_px=72)
    with patch.object(analyze, "_resolve_fonts", _no_fonts), patch.object(
        _ImageFont, "load_default", _default_font(font)
    ):
        report = analyze_deck(deck)
    assert report["success"], report
    assert _has_overflow(report), report
