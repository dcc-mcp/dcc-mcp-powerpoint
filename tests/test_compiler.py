"""Open XML compiler tests — Office-free, deterministic geometry."""

from __future__ import annotations

from hashlib import sha256
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from dcc_mcp_powerpoint.brand import LOGO_LIGHT, resolve_logo
from dcc_mcp_powerpoint.compiler import LAYOUTS, compile_deck
from dcc_mcp_powerpoint.deck_ir import (
    DeckEnvelope,
    Metadata,
    PresentationIr,
    Resource,
    Slide,
    load_deck_ir,
)

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"


def test_layout_registry_covers_example_deck() -> None:
    envelope = load_deck_ir(EXAMPLES / "dcc_mcp_framework_intro.json")
    used = {s.semantic_layout for s in envelope.document.slides}
    missing = used - set(LAYOUTS)
    assert not missing, f"layouts missing from registry: {missing}"


def test_compile_example_deck(tmp_path: Path) -> None:
    envelope = load_deck_ir(EXAMPLES / "dcc_mcp_framework_intro.json")
    out = compile_deck(envelope, tmp_path / "deck.pptx")
    assert out.is_file() and out.stat().st_size > 10_000
    reopened = Presentation(str(out))
    assert len(reopened.slides) == len(envelope.document.slides)
    # Speaker notes survive the compile step.
    first = reopened.slides[0]
    assert first.has_notes_slide
    assert "开场" in first.notes_slide.notes_text_frame.text
    # Title cover carries the packaged master logo (brand://dcc-mcp/*).
    pictures = [s for s in first.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pictures) == 1
    assert pictures[0].image.blob == LOGO_LIGHT.read_bytes()


@pytest.mark.parametrize(
    ("dark_background", "digest"),
    [
        (True, "afbc488f1710e8f2b68830ede2fa5bffa263ed5a0f8ff47ae47dd17fd344de43"),
        (False, "ddf673a1f2bfb0a7c9969f18d73b0a06675ea2e7135ecc845e7c8dadb0b959b5"),
    ],
)
def test_studio_master_registration(dark_background: bool, digest: str) -> None:
    from PIL import Image

    logo = resolve_logo("brand://dcc-mcp/default", dark_background=dark_background)
    assert logo is not None
    assert sha256(logo.read_bytes()).hexdigest() == digest
    with Image.open(logo) as image:
        assert image.size == (900, 400)
        assert image.mode == "RGBA"


def test_compile_rejects_unknown_layout(tmp_path: Path) -> None:
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:bad",
        metadata=Metadata(title="bad"),
        document=PresentationIr(slides=(Slide(semantic_layout="does_not_exist"),)),
    )
    with pytest.raises(KeyError, match="does_not_exist"):
        compile_deck(envelope, tmp_path / "bad.pptx")


def test_all_example_slides_compile(tmp_path: Path) -> None:
    """Every layout in the registry compiles to a slide without error."""
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:layouts",
        metadata=Metadata(title="layouts"),
        document=PresentationIr(
            slides=tuple(
                Slide(
                    semantic_layout=layout,
                    title=f"L {layout}",
                    content_blocks=({"type": "bullets", "items": [f"{layout} item {i}" for i in range(3)]},),
                )
                for layout in sorted(LAYOUTS)
            )
        ),
    )
    out = compile_deck(envelope, tmp_path / "layouts.pptx")
    reopened = Presentation(str(out))
    assert len(reopened.slides) == len(LAYOUTS)


@pytest.mark.parametrize("layout", ["two_columns", "comparison"])
def test_column_heading_and_body_contrast(tmp_path: Path, layout: str) -> None:
    slide = Slide(
        semantic_layout=layout,
        content_blocks=tuple(
            {"type": "bullets", "items": [label, "Detail"]} for label in ("Left", "Right")
        ),
    )
    deck = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:contrast",
        metadata=Metadata(title="Contrast"),
        document=PresentationIr(slides=(slide,)),
    )
    reopened = Presentation(str(compile_deck(deck, tmp_path / "contrast.pptx")))
    shapes = [shape for shape in reopened.slides[0].shapes if shape.has_text_frame]
    for label, fill in (("Left", "57D4F3"), ("Right", "59DDB1")):
        heading = next(shape for shape in shapes if shape.text == label)
        assert str(heading.fill.fore_color.rgb) == fill
        assert str(heading.text_frame.paragraphs[0].runs[0].font.color.rgb) == "102544"
    bodies = [shape for shape in shapes if shape.text.endswith("Detail")]
    assert len(bodies) == 2
    for body in bodies:
        assert str(body.fill.fore_color.rgb) == "142338"
        assert str(body.text_frame.paragraphs[0].runs[0].font.color.rgb) == "F1F7FC"


def test_image_left_text_right_places_real_image(tmp_path: Path) -> None:
    """The image layout embeds the referenced picture (real-file path)."""
    from PIL import Image

    image = tmp_path / "shot.png"
    Image.new("RGB", (320, 180), (77, 157, 224)).save(image)
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:image",
        metadata=Metadata(title="image"),
        document=PresentationIr(
            slides=(
                Slide(
                    semantic_layout="image_left_text_right",
                    title="Shot 010",
                    content_blocks=(
                        {"type": "image", "resource": str(image)},
                        {"type": "bullets", "items": ["版本: v12", "制作: li.ming"]},
                    ),
                ),
            )
        ),
    )
    out = compile_deck(envelope, tmp_path / "image.pptx")
    slide = Presentation(str(out)).slides[0]
    pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pictures) == 1


def test_image_layout_skips_missing_resource(tmp_path: Path) -> None:
    """A missing image degrades to a bullets note, never a broken picture."""
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:image",
        metadata=Metadata(title="image"),
        document=PresentationIr(
            slides=(
                Slide(
                    semantic_layout="image_left_text_right",
                    title="Shot 010",
                    content_blocks=(
                        {"type": "image", "resource": str(tmp_path / "nope.png")},
                        {"type": "bullets", "items": ["missing_asset: 渲染产物缺失"]},
                    ),
                ),
            )
        ),
    )
    out = compile_deck(envelope, tmp_path / "image.pptx")
    slide = Presentation(str(out)).slides[0]
    pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert pictures == []


def test_image_grid_places_cards_with_captions_and_alt_text(tmp_path: Path) -> None:
    """image_grid renders every Resource as a captioned card with alt text."""
    from PIL import Image
    from pptx.oxml.ns import qn

    images = []
    for i in range(4):
        path = tmp_path / f"img{i}.png"
        Image.new("RGBA", (320, 180), (77, 157, 224, 255)).save(path)
        images.append(Resource(id=f"案例 {i}", uri=str(path)))
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:grid",
        metadata=Metadata(title="grid"),
        document=PresentationIr(
            slides=(Slide(semantic_layout="image_grid", title="真实案例", images=tuple(images)),)
        ),
    )
    out = compile_deck(envelope, tmp_path / "grid.pptx")
    slide = Presentation(str(out)).slides[0]
    pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pictures) == 4
    for pic in pictures:
        c_nv_pr = pic._element.nvPicPr.find(qn("p:cNvPr"))
        assert c_nv_pr is not None and c_nv_pr.get("descr"), "picture missing alt text"
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            texts.append(shape.text_frame.text)
    assert "案例 0" in texts and "案例 3" in texts


def test_image_grid_degrades_missing_assets(tmp_path: Path) -> None:
    """A missing asset renders an explicit note, never a broken picture."""
    envelope = DeckEnvelope(
        schema_version="office-ir/1.0",
        kind="presentation",
        document_id="draft:grid",
        metadata=Metadata(title="grid"),
        document=PresentationIr(
            slides=(
                Slide(
                    semantic_layout="image_grid",
                    title="真实案例",
                    images=(Resource(id="缺失", uri=str(tmp_path / "nope.png")),),
                ),
            )
        ),
    )
    out = compile_deck(envelope, tmp_path / "grid.pptx")
    slide = Presentation(str(out)).slides[0]
    pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert pictures == []
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            texts.append(shape.text_frame.text)
    assert any("missing_asset" in t for t in texts)
