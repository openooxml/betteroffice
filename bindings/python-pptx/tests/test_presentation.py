import gc
import os
from pathlib import Path
import subprocess
import sys
import threading

import pytest

import betteroffice_pptx as bo

PPTX_MAGIC = b"PK\x03\x04"


@pytest.fixture
def deck(sample_bytes):
    return bo.Presentation.open(sample_bytes)


def test_open_exposes_slides(deck):
    assert deck.slide_count == len(deck) == 3
    assert len(deck.slide_ids) == 3
    assert [slide.index for slide in deck] == [0, 1, 2]
    assert deck.width_emu == 12192000 and deck.height_emu == 6858000


def test_open_path(sample_path):
    assert bo.Presentation.open_path(sample_path).slide_count == 3


def test_slide_lookup_by_index_and_id(deck):
    first = deck[0]
    assert deck.slide(first.id).index == 0
    assert deck[first.id].id == first.id

    snapshot = deck.snapshot()
    assert [slide.id for slide in snapshot.slides] == deck.slide_ids
    assert [slide.index for slide in snapshot.slides] == [0, 1, 2]
    assert len(snapshot) == 3


def test_shapes_carry_geometry_and_resolved_paint(deck):
    rail = deck[0].shapes[0]
    assert rail.name == "Cobalt rail"
    assert rail.kind == "shape"
    assert rail.geometry == "rect"
    assert (rail.x, rail.y, rail.width, rail.height) == (0, 0, 228600, 6858000)
    assert rail.fill_color == "#315EFB"

    card = next(s for s in deck[1].shapes if s.name == "DOCX card")
    assert card.geometry == "roundRect"
    assert card.outline_color == "#C7D1FF"
    assert card.adjustments


def test_shape_kinds_and_nesting(deck):
    kinds = {shape.kind for slide in deck for shape in slide.shapes}
    assert {"shape", "picture", "group", "graphicFrame"} <= kinds

    group = next(s for s in deck[0].shapes if s.kind == "group")
    assert len(group.children) == 14

    picture = next(s for s in deck[0].shapes if s.kind == "picture")
    assert picture.media_path == "ppt/media/betteroffice-mark.png"


def test_text_reads_through_stories(deck):
    title = next(s for s in deck[0].shapes if s.name == "Title")
    assert title.text == "Office files,\nwithout the office."
    assert [p.text for p in title.stories[0].paragraphs] == [
        "Office files,",
        "without the office.",
    ]
    assert "Office files," in deck[0].text
    assert len(deck[0]) == len(deck[0].shapes)


def test_story_reads_by_id(deck):
    story = next(s for s in deck[0].shapes if s.name == "Title").stories[0]
    assert deck.story(story.id).text == story.text
    assert deck.story(story.id).length == story.length


def test_media_parts_are_readable(deck, tmp_path):
    part = deck.media()[0]
    assert part.path == "ppt/media/betteroffice-mark.png"
    assert part.content_type == "image/png"
    assert part.bytes[:4] == b"\x89PNG"
    assert len(part) == len(part.bytes)

    target = tmp_path / "mark.png"
    part.write(target)
    assert target.read_bytes() == part.bytes


def test_layouts_are_the_paths_insert_slide_takes(deck):
    assert deck.layouts == ["ppt/slideLayouts/slideLayout1.xml"]
    edit = deck.insert_slide(1, layout=deck.layouts[0])
    assert deck.slide(edit.slide_id).layout == deck.layouts[0]


LAYOUT_DECK = Path(__file__).resolve().parents[3] / "crates" / "pptx-render" / "tests" / "fixtures" / "prstgeom.pptx"
TITLE_AND_CONTENT = "ppt/slideLayouts/slideLayout3.xml"


def test_insert_slide_with_placeholders_creates_editable_layout_text():
    deck = bo.Presentation.open(LAYOUT_DECK.read_bytes())
    blank = deck.insert_slide(1, layout=TITLE_AND_CONTENT)
    edit = deck.insert_slide(2, layout=TITLE_AND_CONTENT, placeholders=True)

    assert deck.slide(blank.slide_id).shapes == []
    shapes = deck.slide(edit.slide_id).shapes
    assert [(shape.placeholder, shape.text) for shape in shapes] == [("title", ""), ("body", "")]
    for shape, text in zip(shapes, ["Q3 results", "Revenue grew"]):
        deck.insert_text(shape.stories[0].id, 0, text)

    reopened = bo.Presentation.open(deck.save())
    assert reopened[1].shapes == []
    assert reopened[2].layout == TITLE_AND_CONTENT
    assert [(shape.placeholder, shape.text) for shape in reopened[2].shapes] == [
        ("title", "Q3 results"),
        ("body", "Revenue grew"),
    ]


def test_move_shape_reports_before_and_after(deck):
    shape = deck[0].shapes[0]
    edit = deck.move_shape(0, shape.id, 111, 222)

    assert (edit.before.x, edit.before.y) == (shape.x, shape.y)
    assert (edit.after.x, edit.after.y) == (111, 222)
    assert (deck[0].shapes[0].x, deck[0].shapes[0].y) == (111, 222)


def test_resize_shape(deck):
    shape = deck[0].shapes[0]
    edit = deck.resize_shape(0, shape.id, 4000, 5000)

    assert (edit.after.width, edit.after.height) == (4000, 5000)
    assert (deck[0].shapes[0].width, deck[0].shapes[0].height) == (4000, 5000)


def test_set_shape_rect_is_one_undo_step(deck):
    shape = deck[0].shapes[0]
    before = (shape.x, shape.y, shape.width, shape.height)

    edit = deck.set_shape_rect(0, shape.id, 111, 222, 4000, 5000)

    assert (edit.after.x, edit.after.y, edit.after.width, edit.after.height) == (
        111,
        222,
        4000,
        5000,
    )
    assert deck.undo() is True
    restored = deck[0].shapes[0]
    assert (restored.x, restored.y, restored.width, restored.height) == before
    assert deck.can_undo is False


def test_add_text_box_creates_an_editable_story(deck):
    before = len(deck[0].shapes)
    edit = deck.add_text_box(
        0, x=100, y=200, width=1000, height=500, text="Hello", bold=True
    )

    assert len(deck[0].shapes) == before + 1
    added = deck[0].shapes[edit.index]
    assert added.id == edit.shape_id
    assert (added.x, added.y, added.width, added.height) == (100, 200, 1000, 500)
    assert added.text == "Hello"
    assert added.stories[0].paragraphs[0].runs[0].bold is True


def test_add_text_box_supports_autofit_and_text_insets(deck):
    edit = deck.add_text_box(
        0,
        x=100,
        y=200,
        width=914400,
        height=457200,
        text="62%",
        font_size=72.0,
        autofit="normal",
        text_insets={"left": 0, "top": 0, "right": 0, "bottom": 0},
    )
    added = deck[0].shapes[edit.index]
    assert added.autofit == "normal"
    assert added.text_insets == {"left": 0, "top": 0, "right": 0, "bottom": 0}

    with pytest.raises(ValueError, match="autofit"):
        deck.add_text_box(0, x=0, y=0, width=100, height=100, text="x", autofit="shrink")
    with pytest.raises(ValueError, match="text_insets"):
        deck.add_text_box(0, x=0, y=0, width=100, height=100, text="x", text_insets={"bad": 0})
    with pytest.raises(TypeError, match="bool"):
        deck.add_text_box(0, x=0, y=0, width=100, height=100, text="x", text_insets={"left": True})
    with pytest.raises(ValueError, match=r"textInsets\.left"):
        deck.add_text_box(0, x=0, y=0, width=100, height=100, text="x", text_insets={"left": -1})


def test_text_insets_annotations_without_a_stub_only_type():
    annotation = bo.Presentation.add_text_box.__annotations__["text_insets"]
    assert annotation.strip("'\"") == "Mapping[str, object] | None"
    stub = Path(bo.__file__).with_name("_betteroffice_pptx.pyi").read_text(encoding="utf-8")
    assert "class TextInsets(" not in stub
    assert "text_insets: dict[str, Any] | None" in stub


def test_add_shape_applies_preset_defaults(deck):
    edit = deck.add_shape(
        0, "roundRect", x=0, y=0, width=1000, height=1000, fill="#123456"
    )
    added = deck[0].shapes[edit.index]

    assert added.geometry == "roundRect"
    assert added.fill_color == "#123456"
    assert "adj" in added.adjustments
    assert added.text_anchor is None


def test_add_shape_and_text_box_support_embedded_text_and_anchor(deck):
    card_edit = deck.add_shape(
        0,
        "roundRect",
        x=100_000,
        y=200_000,
        width=2_000_000,
        height=900_000,
        fill="#EEF2FF",
        name="Service Card",
        text="Service Node",
        bold=True,
        font_size=14.0,
        color="#1E1B4B",
        text_anchor="ctr",
    )
    footer_edit = deck.add_text_box(
        0,
        x=100_000,
        y=1_300_000,
        width=2_000_000,
        height=400_000,
        text="Bottom",
        name="Footer",
        text_anchor="b",
    )

    card = deck[0].shapes[card_edit.index]
    assert card.name == "Service Card"
    assert card.fill_color == "#EEF2FF"
    assert card.text == "Service Node"
    assert card.stories[0].paragraphs[0].runs[0].bold is True
    assert card.text_anchor == "ctr"

    footer = deck[0].shapes[footer_edit.index]
    assert footer.text_anchor == "b"

    reopened = bo.Presentation.open(deck.save())
    reloaded_card = next(s for s in reopened[0].shapes if s.name == "Service Card")
    assert reloaded_card.text == "Service Node"
    assert reloaded_card.text_anchor == "ctr"
    reloaded_footer = next(s for s in reopened[0].shapes if s.name == "Footer")
    assert reloaded_footer.text_anchor == "b"

    with pytest.raises(ValueError, match="text_anchor"):
        deck.add_text_box(0, x=0, y=0, width=100, height=100, text="x", text_anchor="middle")
    with pytest.raises(ValueError, match="require text"):
        deck.add_shape(0, "rect", x=0, y=0, width=100, height=100, text_anchor="ctr")
    with pytest.raises(ValueError, match="require text"):
        deck.add_shape(0, "rect", x=0, y=0, width=100, height=100, bold=True)


def test_remove_shape(deck):
    edit = deck.add_shape(0, "rect", x=0, y=0, width=10, height=10)
    deck.remove_shape(0, edit.shape_id)
    assert edit.shape_id not in [shape.id for shape in deck[0].shapes]


def test_set_shape_fill_and_stroke(deck):
    edit = deck.add_shape(0, "rect", x=0, y=0, width=10, height=10, fill="#123456")

    fill = deck.set_shape_fill(0, edit.shape_id, "#654321")
    assert (fill.before, fill.after) == ("#123456", "#654321")
    assert deck[0].shapes[edit.index].fill_color == "#654321"

    stroke = deck.set_shape_stroke(0, edit.shape_id, color="#000000", width_pt=3.0)
    assert stroke.before is None
    assert stroke.after.color == "#000000"
    assert stroke.after.width_pt == pytest.approx(3.0)
    assert deck[0].shapes[edit.index].outline_color == "#000000"

    dashed = deck.set_shape_stroke(
        0,
        edit.shape_id,
        dash="dashDot",
        head_end={"type": "oval", "width": "sm", "length": "sm"},
        tail_end={"type": "triangle", "width": "med", "length": "lg"},
    )
    assert dashed.after.dash == "dashDot"
    assert dashed.after.head_end == {"type": "oval", "width": "sm", "length": "sm"}
    assert dashed.after.tail_end == {"type": "triangle", "width": "med", "length": "lg"}

    cleared_head = deck.set_shape_stroke(0, edit.shape_id, head_end={"type": "none"})
    assert cleared_head.after.head_end is None
    assert cleared_head.after.tail_end == {"type": "triangle", "width": "med", "length": "lg"}


def test_add_line_round_trips_direction_dash_and_ends(deck):
    edit = deck.add_line(
        0,
        from_x=600_000,
        from_y=500_000,
        to_x=100_000,
        to_y=200_000,
        geometry="bentConnector3",
        name="Flow Arrow",
        color="#2563EB",
        width_pt=2.0,
        dash="dash",
        tail_end={"type": "stealth", "width": "med", "length": "lg"},
    )
    added = deck[0].shapes[edit.index]
    assert added.name == "Flow Arrow"
    assert added.geometry == "bentConnector3"
    assert (added.x, added.y, added.width, added.height) == (100_000, 200_000, 500_000, 300_000)
    assert (added.flip_h, added.flip_v) == (True, True)
    assert added.outline_color == "#2563EB"

    reopened = bo.Presentation.open(deck.save())
    reloaded = reopened[0].shapes[edit.index]
    assert reloaded.geometry == "bentConnector3"
    assert (reloaded.flip_h, reloaded.flip_v) == (True, True)

    with pytest.raises(ValueError, match="dash"):
        deck.set_shape_stroke(0, edit.shape_id, dash="zigzag")
    with pytest.raises(ValueError, match="tail_end"):
        deck.add_line(0, from_x=0, from_y=0, to_x=100, to_y=0, tail_end={"bad": "x"})
    with pytest.raises(ValueError, match="endpoints"):
        deck.add_line(0, from_x=100, from_y=100, to_x=100, to_y=100)


def test_add_line_supports_connector_side_routing_and_adjust_values(deck):
    uturn = deck.add_line(
        0,
        from_x=400_000,
        from_y=200_000,
        to_x=600_000,
        to_y=500_000,
        from_side="right",
        to_side="right",
        detour=200_000,
        name="Right UTurn",
    )
    uturn_shape = deck[0].shapes[uturn.index]
    assert uturn_shape.geometry == "bentConnector3"
    assert uturn_shape.rotation == pytest.approx(0.0)
    assert uturn_shape.adjustments["adj1"] == pytest.approx(2.0)

    override = deck.add_line(
        0,
        from_x=200_000,
        from_y=200_000,
        to_x=600_000,
        to_y=500_000,
        geometry="bentConnector3",
        from_side="bottom",
        to_side="top",
        adjust_values={"adj1": 1.75},
        name="Vertical Override",
    )
    override_shape = deck[0].shapes[override.index]
    assert override_shape.rotation == pytest.approx(90.0)
    assert override_shape.adjustments["adj1"] == pytest.approx(1.75)

    reopened = bo.Presentation.open(deck.save())
    assert reopened[0].shapes[uturn.index].adjustments["adj1"] == pytest.approx(2.0)
    assert reopened[0].shapes[override.index].rotation == pytest.approx(90.0)

    with pytest.raises(ValueError, match="from_side"):
        deck.add_line(0, from_x=0, from_y=0, to_x=500_000, to_y=500_000, from_side="center")
    with pytest.raises(ValueError, match="both fromSide and toSide"):
        deck.add_line(0, from_x=0, from_y=0, to_x=500_000, to_y=500_000, from_side="right")


def test_adjustments_are_clamped_not_rejected(deck):
    edit = deck.add_shape(0, "roundRect", x=0, y=0, width=1000, height=1000)
    adjust = deck.set_shape_adjust(0, edit.shape_id, {"adj": 0.9})

    assert adjust.after["adj"] == pytest.approx(0.5)
    assert deck[0].shapes[edit.index].adjustments["adj"] == pytest.approx(0.5)


def test_rotation_is_normalized_and_saved(deck):
    edit = deck.add_shape(0, "rect", x=0, y=0, width=1000, height=1000)
    rotation = deck.set_shape_rotation(0, edit.shape_id, -45)

    assert (rotation.before, rotation.after) == (0.0, 315.0)
    saved = bo.Presentation.open(deck.save())
    assert saved[0].shapes[edit.index].rotation == 315.0
    with pytest.raises(ValueError, match="rotation"):
        deck.set_shape_rotation(0, edit.shape_id, float("nan"))


def test_slide_lifecycle(deck):
    inserted = deck.insert_slide(1)
    assert deck.slide_count == 4
    assert deck.slide_ids[1] == inserted.slide_id
    assert inserted.from_index is None and inserted.to_index == 1

    moved = deck.move_slide(inserted.slide_id, 3)
    assert (moved.from_index, moved.to_index) == (1, 3)
    assert deck.slide_ids[3] == inserted.slide_id

    deleted = deck.delete_slide(inserted.slide_id)
    assert deleted.to_index is None
    assert deck.slide_count == 3
    assert inserted.slide_id not in deck.slide_ids


def test_insert_and_delete_text(deck):
    edit = deck.add_text_box(0, x=0, y=0, width=100, height=100, text="Hi")
    story = deck[0].shapes[edit.index].stories[0]

    inserted = deck.insert_text(story.id, 0, "Oh ")
    assert (inserted.start, inserted.end) == (0, 3)
    assert deck.story(story.id).text == "Oh Hi"

    removed = deck.delete_text(story.id, 0, 3)
    assert removed.text == "Oh "
    assert len(removed) == 3
    assert deck.story(story.id).text == "Hi"


def test_format_text_patches_only_what_is_passed(deck):
    edit = deck.add_text_box(0, x=0, y=0, width=100, height=100, text="Hi", bold=True)
    story = deck[0].shapes[edit.index].stories[0]

    deck.format_text(story.id, 0, 2, color="#ff0000")
    run = deck.story(story.id).paragraphs[0].runs[0]
    assert run.color == "#ff0000"
    assert run.bold is True


def test_insert_paragraph_break_splits_a_paragraph(deck):
    edit = deck.add_text_box(0, x=0, y=0, width=100, height=100, text="Hi")
    story = deck[0].shapes[edit.index].stories[0]
    assert len(deck.story(story.id).paragraphs) == 1

    deck.insert_paragraph_break(story.id, 1)
    assert [p.text for p in deck.story(story.id).paragraphs] == ["H", "i"]
    assert deck.story(story.id).text == "H\ni"


def test_delete_text_may_not_cross_a_paragraph_boundary(deck):
    story = next(s for s in deck[0].shapes if s.name == "Title").stories[0]
    assert len(story.paragraphs) == 2

    with pytest.raises(bo.RangeError, match="paragraph boundary"):
        deck.delete_text(story.id, 10, 20)
    assert deck.story(story.id).text == story.text


def test_format_text_may_cross_a_paragraph_boundary(deck):
    story = next(s for s in deck[0].shapes if s.name == "Title").stories[0]
    assert len(story.paragraphs) == 2

    edit = deck.format_text(story.id, 10, 20, color="#00ff00")
    assert (edit.start, edit.end) == (10, 20)

    formatted = deck.story(story.id)
    assert formatted.text == story.text
    assert [
        "".join(run.text for run in para.runs if run.color == "#00ff00")
        for para in formatted.paragraphs
    ] == ["es,", "withou"]


def test_render_slide_uses_the_bundled_fonts_without_registration(sample_bytes):
    assert len(bo.Presentation.open(sample_bytes).render_slide(0)) > 0


@pytest.mark.without_font_packs
def test_render_slide_needs_a_registered_font(deck):
    with pytest.raises(bo.RenderError, match="font"):
        deck.render_slide(0)


def test_render_slide_produces_a_display_list(deck, font_bytes, tmp_path):
    assert deck.register_font("Inter", font_bytes) == 0
    assert deck.register_font("Inter", font_bytes, bold=True) == 1

    layout = deck.render_slide(0)
    assert (layout.width, layout.height) == (1280.0, 720.0)
    assert len(layout) > 0
    assert layout.contract_version >= 1

    scene = layout.to_dict()
    assert scene["width"] == 1280.0
    assert len(scene["primitives"]) == len(layout)

    target = tmp_path / "slide.json"
    layout.write(target)
    assert target.read_text() == layout.json


def test_render_slide_accepts_a_slide_id(deck, font_bytes):
    deck.register_font("Inter", font_bytes)
    assert len(deck.render_slide(deck.slide_ids[0])) == len(deck.render_slide(0))


def test_save_round_trips_an_unedited_deck(deck):
    saved = deck.save()
    assert saved[:4] == PPTX_MAGIC

    reopened = bo.Presentation.open(saved)
    assert reopened.slide_count == 3
    assert reopened[0].text == deck[0].text


def test_save_path(deck, tmp_path):
    target = tmp_path / "out.pptx"
    deck.save_path(target)
    assert bo.Presentation.open_path(target).slide_count == 3


def test_a_moved_shape_survives_save_and_reopen(deck):
    shape_id = deck[0].shapes[0].id
    deck.move_shape(0, shape_id, 111, 222)

    reopened = bo.Presentation.open(deck.save())
    moved = reopened[0].shapes[0]
    assert (moved.x, moved.y) == (111, 222)


def test_an_inserted_slide_survives_save_and_reopen(deck, tmp_path):
    deck.insert_slide(1)

    target = tmp_path / "out.pptx"
    deck.save_path(target)
    assert bo.Presentation.open_path(target).slide_count == 4


def test_an_added_text_box_survives_save_and_reopen(deck):
    deck.add_text_box(0, x=0, y=0, width=10, height=10, text="written back")

    reopened = bo.Presentation.open(deck.save())
    assert "written back" in reopened[0].text


def test_is_edited_reports_accepted_edits(deck):
    assert deck.is_edited is False
    assert deck.save()[:4] == PPTX_MAGIC

    deck.move_shape(0, deck[0].shapes[0].id, 5, 5)
    assert deck.is_edited is True
    assert deck.save()[:4] == PPTX_MAGIC
    with pytest.raises(AttributeError):
        deck.is_edited = False


def _title_story_id(deck):
    return next(s for s in deck[0].shapes if s.name == "Title").stories[0].id


REFUSED_EDITS = [
    ("unknown slide", KeyError, lambda deck: deck.delete_slide("nope")),
    ("unknown shape", KeyError, lambda deck: deck.move_shape(0, "nope", 1, 1)),
    ("unknown story", KeyError, lambda deck: deck.insert_text("nope", 0, "x")),
    (
        "bad geometry",
        ValueError,
        lambda deck: deck.add_shape(0, "notashape", x=0, y=0, width=10, height=10),
    ),
    (
        "bad size",
        ValueError,
        lambda deck: deck.add_shape(0, "rect", x=0, y=0, width=0, height=10),
    ),
    (
        "bad colour",
        ValueError,
        lambda deck: deck.set_shape_fill(0, deck[0].shapes[0].id, "red"),
    ),
    ("insert out of range", bo.RangeError, lambda deck: deck.insert_slide(99)),
    ("move out of range", bo.RangeError, lambda deck: deck.move_slide(0, 99)),
    (
        "text across paragraphs",
        bo.RangeError,
        lambda deck: deck.delete_text(_title_story_id(deck), 10, 20),
    ),
]


@pytest.mark.parametrize(
    ("expected", "edit"),
    [case[1:] for case in REFUSED_EDITS],
    ids=[case[0] for case in REFUSED_EDITS],
)
def test_an_edit_the_engine_refused_leaves_the_deck_unedited(
    deck, tmp_path, expected, edit
):
    """Only an edit the engine accepted marks the deck edited."""
    with pytest.raises(expected):
        edit(deck)

    assert deck.is_edited is False
    assert deck.save()[:4] == PPTX_MAGIC
    deck.save_path(tmp_path / "out.pptx")


def test_a_peer_update_marks_the_replica_edited_and_saves_the_edit(sample_bytes):
    left = bo.Presentation.open_collaborative(sample_bytes, client_id=101)
    right = bo.Presentation.open_collaborative(sample_bytes, client_id=202)
    left.move_shape(0, left[0].shapes[0].id, 3, 4)

    right.apply_update(left.diff(right.state_vector()))
    assert right.is_edited is True
    reopened = bo.Presentation.open(right.save())
    moved = reopened[0].shapes[0]
    assert (moved.x, moved.y) == (3, 4)


GIL_PROBE = """
import os, sys, threading, time

import betteroffice_pptx as bo

mode, fifo, source = sys.argv[1:4]
data = open(source, "rb").read()


def feed():
    time.sleep(0.5)
    handle = os.open(fifo, os.O_WRONLY)
    written = 0
    while written < len(data):
        written += os.write(handle, data[written:])
    os.close(handle)


def drain():
    time.sleep(0.5)
    handle = os.open(fifo, os.O_RDONLY)
    while os.read(handle, 65536):
        pass
    os.close(handle)


if mode == "read":
    threading.Thread(target=feed).start()
    assert bo.Presentation.open_path(fifo).slide_count == 3
else:
    threading.Thread(target=drain).start()
    bo.Presentation.open(data).save_path(fifo)
"""


@pytest.mark.skipif(not hasattr(os, "mkfifo"), reason="needs POSIX FIFOs")
@pytest.mark.parametrize("mode", ["read", "write"])
def test_path_io_releases_the_gil(sample_path, tmp_path, mode):
    """A FIFO opens only once the peer thread runs, which needs the GIL back."""
    fifo = tmp_path / "deck.fifo"
    os.mkfifo(fifo)

    try:
        probe = subprocess.run(
            [sys.executable, "-c", GIL_PROBE, mode, str(fifo), str(sample_path)],
            capture_output=True,
            text=True,
            timeout=30,
        )
    except subprocess.TimeoutExpired:
        pytest.fail(f"{mode} deadlocked: the GIL was held across the file IO")
    assert probe.returncode == 0, probe.stderr


GIL_PROGRESS_PROBE = """
import ctypes
import json
import queue
import sys
import threading
import time

import betteroffice_pptx as bo

source, heavy_font_path, control = sys.argv[1:4]

data = open(source, "rb").read()
heavy_font = open(heavy_font_path, "rb").read()

template = bo.Presentation.open(data)
for _ in range(200):
    template.insert_slide(1)
for column in range(64):
    template.add_text_box(
        0, x=(column % 20) * 609_600, y=(column // 20) * 457_200,
        width=1_828_800, height=457_200,
        text="The quick brown fox jumps over the lazy dog. " * 8,
    )
saved = template.save()
del template

switch_interval = sys.getswitchinterval()
# Long on purpose. Releasing the GIL hands it over whatever this is set to, but
# plain bytecode no longer does, so the probe cannot slip into the handshake
# below and read an op that never let go as if it had.
sys.setswitchinterval(0.1)
jobs = queue.SimpleQueue()


def laborer():
    while True:
        op, started, finished, outcome = jobs.get()
        if op is None:
            return
        # Banked before the handshake, so subtracting the handoff below can
        # never eat into the probe's own reading.
        outcome["clock"] = time.perf_counter()
        started.set()
        try:
            op()
        except BaseException as error:
            outcome["error"] = error
        finally:
            outcome["elapsed"] = time.perf_counter() - outcome["clock"]
            finished.set()


worker = threading.Thread(target=laborer, daemon=True)
worker.start()

spin_steps = 100_000


def spin():
    for _ in range(spin_steps):
        pass


def timed_spin():
    clock = time.perf_counter()
    spin()
    return time.perf_counter() - clock


def once(op):
    started = threading.Event()
    finished = threading.Event()
    outcome = {}
    # The clock starts before the worker can claim the job: an op that keeps the
    # GIL strands this thread inside `started.wait()` for its whole run, and that
    # wait has to land inside the reading.
    clock = time.perf_counter()
    jobs.put((op, started, finished, outcome))
    started.wait()
    spin()
    blocked = time.perf_counter() - clock
    finished.wait()
    if "error" in outcome:
        raise outcome["error"]
    handoff = outcome["clock"] - clock
    return max(blocked - handoff, 0.0), outcome["elapsed"]


def measure(op, samples=4, best=min):
    \"\"\"How much of the op's own runtime this thread needed for one fixed slice
    of pure Python: near zero once the op lets go of the GIL, about one while it
    holds on. Reading it as a share is what survives a loaded machine, where a
    raw progress count collapses because this thread is slower too. Whether this
    thread can get through at all is the question, so an op that should release
    takes its best sample and one that should not takes its worst.\"\"\"
    trials = [once(op) for _ in range(samples)]
    blocked, run = best(trials, key=lambda trial: trial[0] / trial[1])
    return blocked / run, run


holder = {}
once(lambda: holder.update(
    deck=bo.Presentation.open(saved),
    peer=bo.Presentation.open_collaborative(saved),
    update=bo.Presentation.open_collaborative(saved).state_as_update(),
))

if control == "usleep":
    sleep_fn = ctypes.PyDLL(None).usleep
    held_call = lambda: sleep_fn(200_000)
else:
    sleep_fn = ctypes.PyDLL("kernel32").Sleep
    held_call = lambda: sleep_fn(200)

# One binding call each. Two calls in a window would let a build that never
# releases the GIL hand the probe the gap between them and read as if it had.
ops = {
    "open": lambda: bo.Presentation.open(saved),
    "register_font": lambda: holder["deck"].register_font("Probe", heavy_font),
    "render_slide": lambda: holder["deck"].render_slide(0),
    "render_png": lambda: holder["deck"].render_png({"slide": 0}),
    "export_pdf": lambda: holder["deck"].export_pdf(slides=[0]),
    "save": lambda: holder["deck"].save(),
    "apply_update": lambda: holder["peer"].apply_update(holder["update"]),
}

shares = {}
try:
    # Size the probe's slice against the shortest op there is to read, so the
    # share stays small on every one of them however fast the box is. The floor
    # keeps the slice longer than the worker's own run-up into the binding,
    # which a shorter one can slip through and read as released.
    shortest = min(once(op)[1] for _ in range(2) for op in ops.values())
    reference = min(timed_spin() for _ in range(5))
    spin_steps = max(1, round(spin_steps * max(shortest / 30, 2e-5) / reference))
    solo = min(timed_spin() for _ in range(5))

    for name, op in ops.items():
        shares[name] = measure(op)
    shares["held_sleep_control"] = measure(held_call, best=max)
finally:
    once(lambda: holder.clear())
    jobs.put((None, None, None, None))
    worker.join(timeout=5)
    sys.setswitchinterval(switch_interval)

print(json.dumps({name: round(share, 4) for name, (share, _) in shares.items()}))

for name in ops:
    share, run = shares[name]
    assert run > 4 * solo, (
        f"{name} ran {run * 1e3:.1f} ms, too short to read against a "
        f"{solo * 1e3:.3f} ms slice")
    assert share < 0.4, (
        f"{name} seems to hold the GIL: the probe thread needed "
        f"{share:.1%} of its runtime to finish")
control_share, control_run = shares["held_sleep_control"]
assert control_run > 4 * solo, f"control ran only {control_run * 1e3:.1f} ms"
assert control_share > 0.75, (
    f"the GIL-holding sleep let the probe thread through at {control_share:.1%}, "
    "so the control proves nothing")
"""


def held_sleep_control():
    """Name of a platform sleep that blocks 200ms without releasing the GIL, or None."""
    try:
        import ctypes
    except ImportError:
        return None
    try:
        ctypes.PyDLL(None).usleep
    except (OSError, AttributeError, TypeError):
        try:
            ctypes.PyDLL("kernel32").Sleep
        except (OSError, AttributeError):
            return None
        return "Sleep"
    return "usleep"


def test_heavy_ops_release_the_gil(sample_path, heavy_font_path):
    """Each op leaves a probe thread free to run; a GIL-holding sleep does not."""
    control = held_sleep_control()
    if control is None:
        pytest.skip("no GIL-holding sleep primitive on this platform")

    try:
        probe = subprocess.run(
            [sys.executable, "-c", GIL_PROGRESS_PROBE,
             str(sample_path), str(heavy_font_path), control],
            capture_output=True,
            text=True,
            timeout=120,
        )
    except subprocess.TimeoutExpired:
        pytest.fail("deadlocked: the GIL was held across a heavy op")
    assert probe.returncode == 0, probe.stderr
    print(probe.stdout.strip())


def test_missing_file_raises_file_not_found(tmp_path):
    missing = tmp_path / "nope.pptx"
    with pytest.raises(FileNotFoundError) as caught:
        bo.Presentation.open_path(missing)
    assert caught.value.errno is not None
    assert caught.value.filename == str(missing)


def test_unwritable_save_path_raises_oserror(deck, tmp_path):
    target = tmp_path / "missing-dir" / "out.pptx"
    with pytest.raises(OSError) as caught:
        deck.save_path(target)
    assert caught.value.filename == str(target)


def test_garbage_bytes_raise_parse_error():
    with pytest.raises(bo.ParseError):
        bo.Presentation.open(b"not a pptx")


def test_error_hierarchy_rolls_up_to_pptx_error():
    for subclass in (
        bo.ParseError,
        bo.RangeError,
        bo.RenderError,
        bo.InvalidUpdateError,
        bo.CollaborativeStateError,
        bo.NotCollaborativeError,
    ):
        assert issubclass(subclass, bo.PptxError)
    with pytest.raises(bo.PptxError):
        bo.Presentation.open(b"not a pptx")


def test_unknown_ids_raise_key_error(deck):
    with pytest.raises(KeyError):
        deck.delete_slide("nope")
    with pytest.raises(KeyError):
        deck.move_shape(0, "nope", 1, 1)
    with pytest.raises(KeyError):
        deck.story("nope")


def test_bool_is_not_a_slide_index(deck):
    for value in (True, False):
        with pytest.raises(TypeError, match="not bool"):
            deck.slide(value)


def test_out_of_range_slide_keys_raise_index_error(deck):
    for value in (-1, 99, 10**100):
        with pytest.raises(IndexError):
            deck.slide(value)


def test_bad_slide_key_type_raises_type_error(deck):
    with pytest.raises(TypeError):
        deck.slide(1.5)


def test_out_of_bounds_indices_raise_range_error(deck):
    with pytest.raises(bo.RangeError):
        deck.insert_slide(99)
    with pytest.raises(bo.RangeError):
        deck.move_slide(0, 99)

    edit = deck.add_text_box(0, x=0, y=0, width=100, height=100, text="Hi")
    story = deck[0].shapes[edit.index].stories[0]
    with pytest.raises(bo.RangeError):
        deck.insert_text(story.id, 999, "x")


@pytest.mark.parametrize(
    "call",
    [
        lambda deck: deck.add_shape(0, "notashape", x=0, y=0, width=10, height=10),
        lambda deck: deck.add_shape(0, "rect", x=0, y=0, width=0, height=10),
        lambda deck: deck.set_shape_fill(0, deck[0].shapes[0].id, "red"),
    ],
)
def test_invalid_shape_arguments_raise_value_error(deck, call):
    with pytest.raises(ValueError):
        call(deck)


def test_unknown_adjustment_guide_is_refused(deck):
    edit = deck.add_shape(0, "roundRect", x=0, y=0, width=10, height=10)
    with pytest.raises(ValueError, match="guide name"):
        deck.set_shape_adjust(0, edit.shape_id, {"bogus": 0.5})


def test_parse_limits_are_applied_and_validated(sample_bytes):
    with pytest.raises(ValueError, match="unknown parse limit"):
        bo.Presentation.open(sample_bytes, limits={"nope": 1})
    with pytest.raises(bo.ParseError, match="limit"):
        bo.Presentation.open(sample_bytes, limits={"max_shapes": 2})
    assert bo.Presentation.open(sample_bytes, limits={"max_shapes": 1000})


def test_origin_is_validated(deck):
    assert deck.origin == "local"
    deck.origin = "agent"
    assert deck.origin == "agent"
    with pytest.raises(ValueError, match="local, agent, remote, or system"):
        deck.origin = "sideways"


def test_author_round_trips(deck):
    assert deck.author == "python"
    deck.author = "ana"
    assert deck.author == "ana"


def test_declared_version_matches_runtime():
    import importlib.metadata as metadata

    assert metadata.version("betteroffice-pptx") == bo.__version__
    assert bo.__version__.count(".") == 2


def test_emu_constants_are_the_ooxml_ones():
    assert bo.EMU_PER_INCH == 914400
    assert bo.EMU_PER_CENTIMETER == 360000
    assert bo.EMU_PER_POINT == 12700


def test_replicas_converge(sample_bytes):
    left = bo.Presentation.open_collaborative(sample_bytes, client_id=101)
    right = bo.Presentation.open_collaborative(sample_bytes, client_id=202)
    assert (left.client_id, right.client_id) == (101, 202)

    shape = left[0].shapes[0].id
    left.move_shape(0, shape, 777, 888)
    merged = right.apply_update(left.diff(right.state_vector()))

    assert (merged.slides[0].shapes[0].x, merged.slides[0].shapes[0].y) == (777, 888)
    assert (right[0].shapes[0].x, right[0].shapes[0].y) == (777, 888)


def test_a_fresh_replica_catches_up_from_one_update(sample_bytes):
    source = bo.Presentation.open_collaborative(sample_bytes, client_id=101)
    source.move_shape(0, source[0].shapes[0].id, 555, 666)

    joiner = bo.Presentation.open_collaborative(sample_bytes, client_id=303)
    joiner.apply_update(source.state_as_update())
    assert (joiner[0].shapes[0].x, joiner[0].shapes[0].y) == (555, 666)


def test_collaborative_open_generates_read_only_client_ids(sample_bytes):
    left = bo.Presentation.open_collaborative(sample_bytes)
    right = bo.Presentation.open_collaborative(sample_bytes)

    assert left.client_id != right.client_id
    assert 0 < left.client_id < 2**53 - 1
    with pytest.raises(AttributeError):
        left.client_id = 99


def test_explicit_client_ids_are_validated(sample_bytes):
    for client_id in (0, 2**60):
        with pytest.raises(ValueError, match="client ID"):
            bo.Presentation.open_collaborative(sample_bytes, client_id=client_id)


@pytest.mark.parametrize("buffer_type", [bytearray, memoryview])
def test_collaboration_accepts_bytes_like_inputs(sample_bytes, buffer_type):
    assert bo.Presentation.open(buffer_type(sample_bytes)).slide_count == 3
    left = bo.Presentation.open_collaborative(buffer_type(sample_bytes), client_id=401)
    right = bo.Presentation.open_collaborative(buffer_type(sample_bytes), client_id=402)

    left.move_shape(0, left[0].shapes[0].id, 12, 34)
    update = left.diff(buffer_type(right.state_vector()))
    right.apply_update(buffer_type(update))
    assert right[0].shapes[0].x == 12


def test_oversized_update_is_rejected_before_copy(sample_bytes):
    class CopyGuard(bytearray):
        copied = False

        def __bytes__(self):
            self.copied = True
            raise AssertionError("oversized payload was copied")

    deck = bo.Presentation.open_collaborative(sample_bytes)
    update = CopyGuard(bo.MAX_COLLABORATION_BYTES + 1)

    with pytest.raises(bo.PptxError, match="exceeds the .*byte limit"):
        deck.apply_update(update)
    assert update.copied is False


def test_collaboration_errors_are_actionable(sample_bytes):
    deck = bo.Presentation.open_collaborative(sample_bytes)
    with pytest.raises(bo.InvalidUpdateError):
        deck.apply_update(b"\xff")
    with pytest.raises(bo.InvalidUpdateError):
        deck.diff(b"\xff\xff\xff")


def test_two_standalone_decks_cannot_be_synced_into_divergence(sample_bytes):
    """`open` decks share one client ID, so syncing them would never converge."""
    left = bo.Presentation.open(sample_bytes)
    right = bo.Presentation.open(sample_bytes)
    assert left.is_collaborative is False
    assert left.client_id == right.client_id

    left.move_shape(0, left[0].shapes[0].id, 100, 100)
    right.move_shape(0, right[0].shapes[0].id, 200, 200)

    for call in (
        left.state_vector,
        left.state_as_update,
        lambda: left.diff(b""),
        lambda: right.apply_update(b"\x00"),
    ):
        with pytest.raises(bo.NotCollaborativeError, match="open_collaborative"):
            call()


def test_collaborative_decks_are_the_ones_that_converge(sample_bytes):
    left = bo.Presentation.open_collaborative(sample_bytes, client_id=101)
    right = bo.Presentation.open_collaborative(sample_bytes, client_id=202)
    assert left.is_collaborative and right.is_collaborative

    left.move_shape(0, left[0].shapes[0].id, 100, 100)
    right.move_shape(0, right[0].shapes[0].id, 200, 200)
    left.apply_update(right.diff(left.state_vector()))
    right.apply_update(left.diff(right.state_vector()))

    assert left[0].shapes[0].x == right[0].shapes[0].x
    assert left.state_vector() == right.state_vector()


def test_is_collaborative_is_read_only(sample_bytes):
    deck = bo.Presentation.open(sample_bytes)
    with pytest.raises(AttributeError):
        deck.is_collaborative = True


def test_undo_redo_round_trip(deck):
    shape = deck[0].shapes[0]
    deck.move_shape(0, shape.id, 999, 999)

    assert deck.can_undo and not deck.can_redo
    assert deck.undo() is True
    assert (deck[0].shapes[0].x, deck[0].shapes[0].y) == (shape.x, shape.y)
    assert deck.can_redo

    assert deck.redo() is True
    assert deck[0].shapes[0].x == 999


def test_undo_barrier_splits_coalesced_edits(deck):
    shape = deck[0].shapes[0].id
    deck.move_shape(0, shape, 1, 1)
    deck.add_undo_barrier()
    deck.move_shape(0, shape, 2, 2)

    deck.undo()
    assert deck[0].shapes[0].x == 1


def test_undo_covers_local_edits_but_not_remote_ones(sample_bytes):
    left = bo.Presentation.open_collaborative(sample_bytes, client_id=101)
    right = bo.Presentation.open_collaborative(sample_bytes, client_id=202)
    shape = left[0].shapes[0]
    other = left[0].shapes[1]

    left.move_shape(0, shape.id, 700, 700)
    right.move_shape(0, other.id, 900, 900)
    left.apply_update(right.diff(left.state_vector()))

    left.undo()
    assert left[0].shapes[0].x == shape.x
    assert left[0].shapes[1].x == 900


def test_agent_edits_stay_out_of_local_undo(deck):
    deck.origin = "agent"
    deck.move_shape(0, deck[0].shapes[0].id, 321, 321)

    assert deck[0].shapes[0].x == 321
    assert deck.can_undo is False


def _on_a_worker_thread(work):
    thread = threading.Thread(target=work)
    thread.start()
    thread.join()


def test_touching_a_presentation_off_its_thread_escapes_except_exception(deck):
    """`unsendable` panics, and PanicException is not an `Exception`."""
    caught: list = []

    def work() -> None:
        try:
            deck.slide_count
        except Exception as error:
            caught.append(("Exception", error))
        except BaseException as error:
            caught.append(("BaseException", error))

    _on_a_worker_thread(work)

    assert len(caught) == 1, "the deck was reachable from another thread"
    where, error = caught[0]
    assert where == "BaseException"
    assert type(error).__name__ == "PanicException"
    assert not isinstance(error, Exception)
    assert deck.slide_count == 3


def test_dropping_a_presentation_off_its_thread_leaks_it(sample_bytes, monkeypatch):
    """pyo3 skips the Rust destructor and writes an unraisable error instead."""
    gc.collect()
    unraisable: list = []
    monkeypatch.setattr(sys, "unraisablehook", unraisable.append)
    holder = [bo.Presentation.open(sample_bytes)]

    gc.disable()
    try:
        _on_a_worker_thread(holder.clear)
    finally:
        gc.enable()

    assert [type(hook.exc_value).__name__ for hook in unraisable] == ["RuntimeError"]
    assert "unsendable" in str(unraisable[0].exc_value)


def test_collecting_a_cycle_off_the_owning_thread_leaks_it(sample_bytes, monkeypatch):
    """One deck per worker is not enough: the collector runs where it likes."""
    gc.collect()
    unraisable: list = []
    monkeypatch.setattr(sys, "unraisablehook", unraisable.append)

    gc.disable()
    try:
        cycle: dict = {"deck": bo.Presentation.open(sample_bytes)}
        cycle["self"] = cycle
        del cycle
        _on_a_worker_thread(gc.collect)
    finally:
        gc.enable()

    assert [type(hook.exc_value).__name__ for hook in unraisable] == ["RuntimeError"]
    assert "unsendable" in str(unraisable[0].exc_value)


def test_repr_is_python_shaped(deck):
    edit = deck.add_shape(0, "rect", x=0, y=0, width=10, height=10, fill="#123456")
    fill = deck.set_shape_fill(0, edit.shape_id, "#654321")
    stroke = deck.set_shape_stroke(0, edit.shape_id, color="#000000")
    cleared = deck.set_shape_fill(0, edit.shape_id, None)

    reprs = [
        repr(deck),
        repr(deck[0]),
        repr(deck[0].shapes[0]),
        repr(fill),
        repr(stroke),
        repr(cleared),
        repr(deck.insert_slide(0)),
    ]
    for text in reprs:
        assert "Some(" not in text, text
        assert "Nothing" not in text, text
    assert "before='#123456'" in repr(fill).replace('"', "'")
    assert "after=None" in repr(cleared)
    assert "from_index=None" in repr(deck.insert_slide(0))
    assert repr(deck).startswith("Presentation(slides=")


def test_a_new_deck_starts_neutral_on_legacy_comments(deck):
    assert deck.comments() == []
    assert deck.comment_flavor == "legacy"


def test_add_comment_round_trips_through_a_save(deck, tmp_path):
    edit = deck.add_comment(
        1,
        "Tighten this claim.",
        author="Ada Lovelace",
        initials="AL",
        created="2026-09-01T10:00:00.000",
        x=1_828_800,
        y=914_400,
    )
    assert edit.comment_id
    assert edit.parent_id is None
    assert edit.resolved is False

    out = tmp_path / "commented.pptx"
    deck.save_path(out)
    reopened = bo.Presentation.open_path(out)
    comments = reopened.comments()
    assert len(comments) == 1
    assert comments[0].text == "Tighten this claim."
    assert comments[0].author == "Ada Lovelace"
    assert comments[0].initials == "AL"
    assert comments[0].x == 1_828_800
    assert comments[0].y == 914_400
    assert comments[0].resolved is False
    assert reopened.comment_flavor == "legacy"


def test_comments_land_in_the_expected_parts(deck, tmp_path):
    import zipfile

    deck.add_comment(
        0,
        "Check this figure.",
        author="Ada Lovelace",
        initials="AL",
        created="2026-09-01T10:00:00.000",
    )
    out = tmp_path / "commented.pptx"
    deck.save_path(out)
    with zipfile.ZipFile(out) as archive:
        names = set(archive.namelist())
        assert "ppt/commentAuthors.xml" in names
        assert "ppt/comments/comment1.xml" in names
        content_types = archive.read("[Content_Types].xml").decode()
        assert "presentationml.comments+xml" in content_types
        assert "presentationml.commentAuthors+xml" in content_types
        slide_rels = archive.read("ppt/slides/_rels/slide1.xml.rels").decode()
        assert "../comments/comment1.xml" in slide_rels


def test_legacy_replies_thread_and_status_needs_modern_comments(deck, tmp_path):
    root = deck.add_comment(
        0,
        "Root.",
        author="Ada",
        initials="AL",
        created="2026-09-01T10:00:00.000",
    )
    reply = deck.reply_to_comment(
        root.comment_id, "Agreed.", author="Grace", initials="GH", created="2026-09-01T10:01:00.000"
    )
    assert reply.parent_id == root.comment_id
    with pytest.raises(ValueError):
        deck.set_comment_status(root.comment_id, True)

    out = tmp_path / "legacy-thread.pptx"
    deck.save_path(out)
    reopened = bo.Presentation.open_path(out)
    assert reopened.comment_flavor == "legacy"
    comments = reopened.comments()
    replies = [comment for comment in comments if comment.parent_id is not None]
    assert len(comments) == 2
    assert len(replies) == 1
    assert replies[0].text == "Agreed."


def test_modern_threads_resolve_and_reply(deck, tmp_path):
    assert deck.set_comment_flavor("modern") == "modern"
    root = deck.add_comment(
        0,
        "Root.",
        author="Ada",
        initials="AL",
        created="2026-09-01T10:00:00.000",
    )
    reply = deck.reply_to_comment(
        root.comment_id,
        "Agreed.",
        author="Grace",
        initials="GH",
        created="2026-09-01T10:01:00.000",
    )
    assert reply.parent_id == root.comment_id
    assert deck.set_comment_status(root.comment_id, True).resolved is True

    out = tmp_path / "threaded.pptx"
    deck.save_path(out)
    reopened = bo.Presentation.open_path(out)
    assert reopened.comment_flavor == "modern"
    comments = reopened.comments()
    assert len(comments) == 2
    roots = [comment for comment in comments if comment.parent_id is None]
    replies = [comment for comment in comments if comment.parent_id is not None]
    assert len(roots) == len(replies) == 1
    assert roots[0].resolved is True
    assert replies[0].text == "Agreed."


def test_the_comment_flavour_is_fixed_once_a_deck_has_comments(deck):
    deck.add_comment(
        0, "Root.", author="Ada", initials="AL", created="2026-09-01T10:00:00.000"
    )
    with pytest.raises(ValueError):
        deck.set_comment_flavor("modern")


def test_unknown_comment_flavor_is_rejected(deck):
    with pytest.raises(ValueError):
        deck.set_comment_flavor("threaded")


def test_remove_comment_drops_the_parts(deck, tmp_path):
    import zipfile

    edit = deck.add_comment(
        0, "Root.", author="Ada", initials="AL", created="2026-09-01T10:00:00.000"
    )
    deck = bo.Presentation.open(deck.save())
    edit = deck.comments()[0]
    deck.remove_comment(edit.id)
    assert deck.comments() == []
    out = tmp_path / "empty.pptx"
    deck.save_path(out)
    with zipfile.ZipFile(out) as archive:
        names = set(archive.namelist())
        assert "ppt/comments/comment1.xml" not in names
        assert "ppt/commentAuthors.xml" not in names


def test_removing_an_unknown_comment_raises(deck):
    with pytest.raises(KeyError):
        deck.remove_comment("comment:0:0")
