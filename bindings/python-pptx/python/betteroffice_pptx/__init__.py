"""Read, edit, and lay out PPTX presentations on the BetterOffice Rust engine."""

from __future__ import annotations

import os
import json
from typing import Any, TypedDict, Callable, Iterator, Literal, Mapping, Sequence, Union, overload

from .edits import (
    PptxAddTableStep,
    PptxEditFailure,
    PptxEditFailureCode,
    PptxEditHistory,
    PptxEditReceipt,
    PptxEditRefusal,
    PptxEditRequest,
    PptxEditResult,
    PptxEditSource,
    PptxEditStep,
    PptxFindMatch,
    PptxFindRequest,
    PptxFindResult,
    PptxFindScope,
    PptxParagraphText,
    PptxReadRequest,
    PptxReadResult,
    PptxGroupShapesStep,
    PptxShapeAdjustStep,
    PptxShapeRotationStep,
    PptxSlideBackgroundStep,
    PptxSlideSizeStep,
    PptxSlideHiddenStep,
    PptxUngroupShapesStep,
    PptxSlideTransitionStep,
    PptxShapeTarget,
    PptxSlideTarget,
    PptxStoryTarget,
    PptxStoryText,
    PptxTextRange,
    PptxTextTarget,
    PptxValidationResult,
)
from .exports import (
    PptxAnchor,
    PptxAnchorScope,
    PptxExportDiagnostic,
    PptxExportFailure,
    PptxExportFailureCode,
    PptxExportOptions,
    PptxExportRefusal,
    PptxMarkdownContent,
    PptxMarkdownResult,
    PptxStructuredContent,
    PptxStructuredResult,
)
from .proposals import Proposal, ProposalChange, ProposalPreview, ProposalStripEntry
from .render import (
    HitTestResult,
    MediaContent,
    MediaSummary,
    PresentationInspection,
    ProposalDiffSlide,
    ProposalShapeChange,
    ProposalTextChange,
    ShapeHit,
    SlideDisplayList,
    TextHit,
)

from ._betteroffice_pptx import (
    decode_font_face,
    font_substitute,
    AdjustEdit,
    RotationEdit,
    CaretAnchor,
    CollaborativeStateError,
    Comment,
    CommentEdit,
    Deck,
    DisplayList,
    ExportError,
    FillEdit,
    InvalidUpdateError,
    MAX_COLLABORATION_BYTES,
    Media,
    NotCollaborativeError,
    Paragraph,
    ParseError,
    PdfExport,
    PdfWarning,
    Png,
    RangeError,
    Rect,
    RenderError,
    Shape,
    ShapeEdit,
    Slide,
    SlideEdit,
    Story,
    StaleProposalError,
    Stroke,
    StrokeEdit,
    TextEdit,
    TextRun,
    TransformEdit,
    UpdateSubscription,
    export_pptx_markdown_json as _export_pptx_markdown_json,
    export_pptx_structured_json as _export_pptx_structured_json,
    inspect_presentation as _inspect_presentation,
    render_pptx_markdown_json as _render_pptx_markdown_json,
)
from ._betteroffice_pptx import Presentation as _Presentation
from ._betteroffice_pptx import PptxError, __version__

class PngTarget(TypedDict):
    slide: "int | str"


__all__ = [
    "PngTarget",
    "decode_font_face",
    "font_substitute",
    "AdjustEdit",
    "RotationEdit",
    "CaretAnchor",
    "PptxGroupShapesStep",
    "PptxShapeAdjustStep",
    "PptxShapeRotationStep",
    "PptxSlideBackgroundStep",
    "PptxSlideSizeStep",
    "PptxSlideHiddenStep",
    "PptxUngroupShapesStep",
    "PptxSlideTransitionStep",
    "CollaborativeStateError",
    "Comment",
    "CommentEdit",
    "Deck",
    "DisplayList",
    "EMU_PER_CENTIMETER",
    "EMU_PER_INCH",
    "EMU_PER_POINT",
    "ExportError",
    "FillEdit",
    "HitTestResult",
    "InvalidUpdateError",
    "MAX_COLLABORATION_BYTES",
    "Media",
    "MediaContent",
    "MediaSummary",
    "NotCollaborativeError",
    "Paragraph",
    "ParseError",
    "PdfExport",
    "PdfWarning",
    "Png",
    "PptxError",
    "Presentation",
    "PresentationInspection",
    "PptxAnchor",
    "PptxAnchorScope",
    "PptxAddTableStep",
    "PptxEditFailure",
    "PptxEditFailureCode",
    "PptxEditHistory",
    "PptxEditReceipt",
    "PptxEditRefusal",
    "PptxEditRequest",
    "PptxEditResult",
    "PptxEditSource",
    "PptxEditStep",
    "PptxExportDiagnostic",
    "PptxExportFailure",
    "PptxExportFailureCode",
    "PptxExportOptions",
    "PptxExportRefusal",
    "PptxFindMatch",
    "PptxFindRequest",
    "PptxFindResult",
    "PptxFindScope",
    "PptxMarkdownContent",
    "PptxMarkdownResult",
    "PptxParagraphText",
    "PptxReadRequest",
    "PptxReadResult",
    "PptxShapeTarget",
    "PptxSlideTarget",
    "PptxStoryTarget",
    "PptxStoryText",
    "PptxStructuredContent",
    "PptxStructuredResult",
    "PptxTextRange",
    "PptxTextTarget",
    "PptxValidationResult",
    "Proposal",
    "ProposalChange",
    "ProposalDiffSlide",
    "ProposalPreview",
    "ProposalShapeChange",
    "ProposalStripEntry",
    "ProposalTextChange",
    "StaleProposalError",
    "RangeError",
    "Rect",
    "RenderError",
    "Shape",
    "ShapeEdit",
    "ShapeHit",
    "SlideDisplayList",
    "TextHit",
    "Slide",
    "SlideEdit",
    "SlideKey",
    "Story",
    "Stroke",
    "StrokeEdit",
    "TextEdit",
    "TextRun",
    "TransformEdit",
    "UpdateSubscription",
    "__version__",
    "export_pptx_markdown",
    "export_pptx_structured",
    "inspect_presentation",
    "render_pptx_markdown",
]

EMU_PER_INCH = 914400
EMU_PER_CENTIMETER = 360000
EMU_PER_POINT = 12700

SlideKey = Union[int, str]


def inspect_presentation(
    data: "bytes | bytearray | memoryview", *, include_media: bool = True,
) -> PresentationInspection:
    """Parse package JSON; ``include_media=False`` omits media bytes."""
    return _inspect_presentation(_as_bytes(data), include_media=include_media)


class Presentation:
    """A PPTX presentation.

    Geometry is in English Metric Units; text offsets are UTF-16 code units.
    Pinned to the thread that opened it, and must be released there too.
    """

    __slots__ = ("_inner",)

    def __init__(self, inner: _Presentation) -> None:
        self._inner = inner

    @classmethod
    def open(
        cls,
        data: "bytes | bytearray | memoryview",
        *,
        limits: "Mapping[str, int] | None" = None,
    ) -> "Presentation":
        """Open from bytes. `limits` overrides individual parser bounds."""
        return cls(_Presentation.open(_as_bytes(data), limits=_as_limits(limits)))

    @classmethod
    def open_path(
        cls,
        path: "str | os.PathLike[str]",
        *,
        limits: "Mapping[str, int] | None" = None,
    ) -> "Presentation":
        """Open from a filesystem path."""
        return cls(_Presentation.open_path(os.fspath(path), limits=_as_limits(limits)))

    @classmethod
    def open_collaborative(
        cls,
        data: "bytes | bytearray | memoryview",
        *,
        client_id: "int | None" = None,
        limits: "Mapping[str, int] | None" = None,
    ) -> "Presentation":
        """Open a replica that exchanges Yrs updates.

        An omitted ``client_id`` is generated. Explicit IDs must be unique
        among peers because Yrs cannot detect duplicates after authoring.
        """
        return cls(
            _Presentation.open_collaborative(
                _as_bytes(data), client_id=client_id, limits=_as_limits(limits)
            )
        )

    @classmethod
    def open_from_update(
        cls,
        update: "bytes | bytearray | memoryview",
        *,
        client_id: int,
        source: "bytes | bytearray | memoryview | None" = None,
    ) -> "Presentation":
        """Join an update; matching source bytes also enable saving."""
        return cls(
            _Presentation.open_from_update(
                _as_bytes(update, max_length=MAX_COLLABORATION_BYTES),
                client_id=client_id,
                source=None if source is None else _as_bytes(source),
            )
        )

    @property
    def client_id(self) -> int:
        return self._inner.client_id

    @property
    def is_collaborative(self) -> bool:
        """Whether opened for sync or explicitly marked shared."""
        return self._inner.is_collaborative

    def set_collaborative(self) -> None:
        """Refuse structural table edits; use a collaborative constructor for state exchange."""
        self._inner.set_collaborative()

    def on_update(
        self, callback: Callable[[bytes, Literal["local", "remote"]], None],
    ) -> UpdateSubscription:
        """Deliver updates on this thread; re-raise the first callback error after flushing."""
        return self._inner.on_update(callback)

    @property
    def is_edited(self) -> bool:
        """True once the engine has accepted an edit since the deck opened."""
        return self._inner.is_edited

    @property
    def author(self) -> str:
        """Recorded on every edit this replica makes."""
        return self._inner.author

    @author.setter
    def author(self, author: str) -> None:
        self._inner.author = author

    @property
    def origin(self) -> str:
        """One of local, agent, remote, or system.

        Only ``local`` edits enter this replica's undo stack.
        """
        return self._inner.origin

    @origin.setter
    def origin(self, origin: str) -> None:
        self._inner.origin = origin

    @property
    def slide_count(self) -> int:
        return self._inner.slide_count

    @property
    def slide_ids(self) -> "list[str]":
        return self._inner.slide_ids

    @property
    def width_emu(self) -> int:
        return self._inner.width_emu

    @property
    def height_emu(self) -> int:
        return self._inner.height_emu

    def set_slide_size(self, width: int, height: int) -> bool:
        """Change the size of every slide, in EMU; shapes stay as they are. Returns whether it changed."""
        return self._inner.set_slide_size(width, height)

    @property
    def layouts(self) -> "list[str]":
        """Layout part paths, as ``insert_slide`` expects them."""
        return self._inner.layouts

    def snapshot(self) -> Deck:
        """The whole deck as plain data, as of now."""
        return self._inner.snapshot()

    def slide(self, slide: SlideKey) -> Slide:
        """One slide by ID or index."""
        return self._inner.slide(slide)

    def story(self, story_id: str) -> Story:
        """One text flow by ID. Raises ``KeyError`` if it does not exist."""
        return self._inner.story(story_id)

    def media(self) -> "list[Media]":
        """Every embedded binary part, such as slide images."""
        return self._inner.media()

    def media_bytes(self, asset_id: str) -> bytes:
        """Resolve a media path or an unsaved picture's ``pending-media:<shape_id>``."""
        return self._inner.media_bytes(asset_id)

    def search_text(
        self, query: str, *, case_sensitive: bool = False, limit: "int | None" = None,
    ) -> list[dict[str, Any]]:
        return self._inner.search_text(query, case_sensitive=case_sensitive, limit=limit)

    def anchor_caret(self, story_id: str, index: int) -> CaretAnchor:
        return self._inner.anchor_caret(story_id, index)

    def resolve_caret_anchor(self, anchor: CaretAnchor) -> "int | None":
        return self._inner.resolve_caret_anchor(anchor)

    def insert_slide(
        self, index: int, *, layout: "str | None" = None, placeholders: bool = False
    ) -> SlideEdit:
        """Insert a slide at ``index``; ``placeholders=True`` adds its layout's text placeholders."""
        return self._inner.insert_slide(index, layout=layout, placeholders=placeholders)

    def delete_slide(self, slide: SlideKey) -> SlideEdit:
        return self._inner.delete_slide(slide)

    def move_slide(self, slide: SlideKey, index: int) -> SlideEdit:
        return self._inner.move_slide(slide, index)

    def duplicate_slide(self, slide: SlideKey, index: int) -> SlideEdit:
        return self._inner.duplicate_slide(slide, index)

    def set_slide_notes(self, slide: SlideKey, text: str) -> None:
        self._inner.set_slide_notes(slide, text)

    def set_slide_hidden(self, slide: SlideKey, hidden: bool = True) -> bool:
        """Leave a slide out of the slide show, or put it back in; returns whether it changed."""
        return self._inner.set_slide_hidden(slide, hidden)

    def set_slide_layout(
        self, slide: SlideKey, layout: str, mapping: Sequence[tuple[str, int]] = (),
    ) -> None:
        self._inner.set_slide_layout(slide, layout, list(mapping))

    def set_slide_background(
        self, slide: SlideKey, background: "Mapping[str, Any] | None",
    ) -> dict[str, Any]:
        return self._inner.set_slide_background_json(
            slide, json.dumps(None if background is None else dict(background), allow_nan=False),
        )

    def set_slide_transition(
        self, slides: "SlideKey | Sequence[SlideKey]", transition: "Mapping[str, Any] | None",
    ) -> dict[str, Any]:
        """Give one or more slides the same transition, as one undo step; None removes it."""
        keys = [slides] if isinstance(slides, (int, str)) else list(slides)
        return self._inner.set_slide_transition_json(
            keys, json.dumps(None if transition is None else dict(transition), allow_nan=False),
        )

    def add_picture(
        self, slide: SlideKey, data: "bytes | bytearray | memoryview", *,
        content_type: str, x: int, y: int, width: int, height: int,
        name: "str | None" = None,
    ) -> ShapeEdit:
        return self._inner.add_picture(
            slide, _as_bytes(data), content_type=content_type,
            x=x, y=y, width=width, height=height, name=name,
        )

    def add_table(
        self, slide: SlideKey, rows: int, columns: int, *,
        x: int, y: int, width: int, height: int,
        cells: "list[list[str]] | None" = None,
        name: "str | None" = None,
    ) -> ShapeEdit:
        return self._inner.add_table(
            slide, rows, columns, x=x, y=y, width=width, height=height,
            cells=cells or [], name=name,
        )

    def add_text_box(
        self,
        slide: SlideKey,
        *,
        x: int,
        y: int,
        width: int,
        height: int,
        text: str = "",
        name: "str | None" = None,
        bold: "bool | None" = None,
        italic: "bool | None" = None,
        font_size: "float | None" = None,
        color: "str | None" = None,
        font_family: "str | None" = None,
        underline: "str | None" = None,
        strike: "str | None" = None,
        spacing_pt: "float | None" = None,
        baseline_pct: "float | None" = None,
        kern_pt: "float | None" = None,
        caps: "Literal['none', 'small', 'all'] | None" = None,
        text_anchor: "Literal['t', 'ctr', 'b'] | None" = None,
        autofit: "Literal['normal', 'none'] | None" = None,
        text_insets: "Mapping[str, object] | None" = None,
    ) -> ShapeEdit:
        """Add a text box. Geometry and ``text_insets`` are in EMU."""
        return self._inner.add_text_box(
            slide,
            x=x,
            y=y,
            width=width,
            height=height,
            text=text,
            name=name,
            bold=bold,
            italic=italic,
            font_size=font_size,
            color=color,
            font_family=font_family,
            underline=underline,
            strike=strike,
            spacing_pt=spacing_pt,
            baseline_pct=baseline_pct,
            kern_pt=kern_pt,
            caps=caps,
            text_anchor=text_anchor,
            autofit=autofit,
            text_insets=None if text_insets is None else dict(text_insets),
        )

    def add_shape(
        self,
        slide: SlideKey,
        geometry: str,
        *,
        x: int,
        y: int,
        width: int,
        height: int,
        fill: "str | None" = None,
        name: "str | None" = None,
        text: "str | None" = None,
        bold: "bool | None" = None,
        italic: "bool | None" = None,
        font_size: "float | None" = None,
        color: "str | None" = None,
        font_family: "str | None" = None,
        underline: "str | None" = None,
        strike: "str | None" = None,
        spacing_pt: "float | None" = None,
        baseline_pct: "float | None" = None,
        kern_pt: "float | None" = None,
        caps: "Literal['none', 'small', 'all'] | None" = None,
        text_anchor: "Literal['t', 'ctr', 'b'] | None" = None,
    ) -> ShapeEdit:
        """Add a preset shape such as ``rect``, ``ellipse``, or ``roundRect``."""
        return self._inner.add_shape(
            slide,
            geometry,
            x=x,
            y=y,
            width=width,
            height=height,
            fill=fill,
            name=name,
            text=text,
            bold=bold,
            italic=italic,
            font_size=font_size,
            color=color,
            font_family=font_family,
            underline=underline,
            strike=strike,
            spacing_pt=spacing_pt,
            baseline_pct=baseline_pct,
            kern_pt=kern_pt,
            caps=caps,
            text_anchor=text_anchor,
        )

    def add_line(
        self,
        slide: SlideKey,
        *,
        from_x: int,
        from_y: int,
        to_x: int,
        to_y: int,
        geometry: "str | None" = None,
        name: "str | None" = None,
        color: "str | None" = None,
        width_pt: "float | None" = None,
        dash: "str | None" = None,
        head_end: "Mapping[str, object] | None" = None,
        tail_end: "Mapping[str, object] | None" = None,
        from_side: "Literal['top', 'right', 'bottom', 'left'] | None" = None,
        to_side: "Literal['top', 'right', 'bottom', 'left'] | None" = None,
        detour: "int | None" = None,
        adjust_values: "Mapping[str, float] | None" = None,
    ) -> ShapeEdit:
        """Add a straight, bent, or curved connector line between two EMU points."""
        return self._inner.add_line(
            slide,
            from_x=from_x,
            from_y=from_y,
            to_x=to_x,
            to_y=to_y,
            geometry=geometry,
            name=name,
            color=color,
            width_pt=width_pt,
            dash=dash,
            head_end=None if head_end is None else dict(head_end),
            tail_end=None if tail_end is None else dict(tail_end),
            from_side=from_side,
            to_side=to_side,
            detour=detour,
            adjust_values=None if adjust_values is None else dict(adjust_values),
        )

    def set_shape_fill(
        self, slide: SlideKey, shape_id: str, color: "str | None"
    ) -> FillEdit:
        """Set a solid fill. ``None`` clears it."""
        return self._inner.set_shape_fill(slide, shape_id, color)

    def set_shape_stroke(
        self,
        slide: SlideKey,
        shape_id: str,
        *,
        color: "str | None" = None,
        width_pt: "float | None" = None,
        dash: "str | None" = None,
        head_end: "Mapping[str, object] | None" = None,
        tail_end: "Mapping[str, object] | None" = None,
    ) -> StrokeEdit:
        """Set the outline. Omitting all stroke arguments clears it."""
        return self._inner.set_shape_stroke(
            slide,
            shape_id,
            color=color,
            width_pt=width_pt,
            dash=dash,
            head_end=None if head_end is None else dict(head_end),
            tail_end=None if tail_end is None else dict(tail_end),
        )

    def set_shape_adjust(
        self, slide: SlideKey, shape_id: str, adjustments: "Mapping[str, float]"
    ) -> AdjustEdit:
        """Set preset geometry guides. Values are clamped into legal range."""
        return self._inner.set_shape_adjust(slide, shape_id, dict(adjustments))

    def group_shapes(self, slide: SlideKey, shape_ids: "list[str]") -> ShapeEdit:
        return self._inner.group_shapes(slide, shape_ids)

    def ungroup_shapes(self, slide: SlideKey, shape_id: str) -> "list[str]":
        return self._inner.ungroup_shapes(slide, shape_id)

    def set_shape_rotation(
        self, slide: SlideKey, shape_id: str, degrees: float
    ) -> RotationEdit:
        """Turn a shape around its center to ``degrees`` clockwise."""
        return self._inner.set_shape_rotation(slide, shape_id, degrees)

    def remove_shape(self, slide: SlideKey, shape_id: str) -> ShapeEdit:
        return self._inner.remove_shape(slide, shape_id)

    def bring_shape_to_front(self, slide: SlideKey, shape_id: str) -> dict[str, Any]:
        return self._inner.bring_shape_to_front(slide, shape_id)

    def send_shape_to_back(self, slide: SlideKey, shape_id: str) -> dict[str, Any]:
        return self._inner.send_shape_to_back(slide, shape_id)

    def bring_shape_forward(self, slide: SlideKey, shape_id: str) -> dict[str, Any]:
        return self._inner.bring_shape_forward(slide, shape_id)

    def send_shape_backward(self, slide: SlideKey, shape_id: str) -> dict[str, Any]:
        return self._inner.send_shape_backward(slide, shape_id)

    def insert_table_row(
        self, slide: SlideKey, shape_id: str, index: int,
        position: Literal["before", "after"], cells: Sequence[str] = (),
    ) -> dict[str, Any]:
        return self._inner.insert_table_row(slide, shape_id, index, position, list(cells))

    def delete_table_row(
        self, slide: SlideKey, shape_id: str, index: int,
    ) -> dict[str, Any]:
        return self._inner.delete_table_row(slide, shape_id, index)

    def insert_table_column(
        self, slide: SlideKey, shape_id: str, index: int,
        position: Literal["before", "after"], cells: Sequence[str] = (), *,
        width: "Literal['split', 'copy'] | None" = None,
    ) -> dict[str, Any]:
        return self._inner.insert_table_column(
            slide, shape_id, index, position, list(cells), width=width,
        )

    def delete_table_column(
        self, slide: SlideKey, shape_id: str, index: int,
    ) -> dict[str, Any]:
        return self._inner.delete_table_column(slide, shape_id, index)

    def check_table_edit(
        self,
        method: Literal[
            "insert_table_row", "delete_table_row", "insert_table_column", "delete_table_column",
        ],
        slide: SlideKey, shape_id: str, index: int,
        position: Literal["before", "after"] = "before", cells: Sequence[str] = (), *,
        width: "Literal['split', 'copy'] | None" = None,
    ) -> None:
        self._inner.check_table_edit(
            method, slide, shape_id, index, position, list(cells), width=width,
        )

    def move_shape(
        self, slide: SlideKey, shape_id: str, x: int, y: int
    ) -> TransformEdit:
        return self._inner.move_shape(slide, shape_id, x, y)

    def resize_shape(
        self, slide: SlideKey, shape_id: str, width: int, height: int
    ) -> TransformEdit:
        return self._inner.resize_shape(slide, shape_id, width, height)

    def set_shape_rect(
        self,
        slide: SlideKey,
        shape_id: str,
        x: int,
        y: int,
        width: int,
        height: int,
    ) -> TransformEdit:
        return self._inner.set_shape_rect(slide, shape_id, x, y, width, height)

    def insert_text(
        self,
        story_id: str,
        index: int,
        text: str,
        *,
        bold: "bool | None" = None,
        italic: "bool | None" = None,
        font_size: "float | None" = None,
        color: "str | None" = None,
        font_family: "str | None" = None,
        underline: "str | None" = None,
        strike: "str | None" = None,
        spacing_pt: "float | None" = None,
        baseline_pct: "float | None" = None,
        kern_pt: "float | None" = None,
        caps: "Literal['none', 'small', 'all'] | None" = None,
    ) -> TextEdit:
        """Insert text at a UTF-16 offset in a story."""
        return self._inner.insert_text(
            story_id,
            index,
            text,
            bold=bold,
            italic=italic,
            font_size=font_size,
            color=color,
            font_family=font_family,
            underline=underline,
            strike=strike,
            spacing_pt=spacing_pt,
            baseline_pct=baseline_pct,
            kern_pt=kern_pt,
            caps=caps,
        )

    def delete_text(self, story_id: str, start: int, end: int) -> TextEdit:
        """Delete a UTF-16 range; the receipt carries the removed text."""
        return self._inner.delete_text(story_id, start, end)

    def format_text(
        self,
        story_id: str,
        start: int,
        end: int,
        *,
        bold: "bool | None" = None,
        italic: "bool | None" = None,
        font_size: "float | None" = None,
        color: "str | None" = None,
        font_family: "str | None" = None,
        underline: "str | None" = None,
        strike: "str | None" = None,
        spacing_pt: "float | None" = None,
        baseline_pct: "float | None" = None,
    ) -> TextEdit:
        """Patch run styling over a UTF-16 range. None leaves a field unchanged."""
        return self._inner.format_text(
            story_id,
            start,
            end,
            bold=bold,
            italic=italic,
            font_size=font_size,
            color=color,
            font_family=font_family,
            underline=underline,
            strike=strike,
            spacing_pt=spacing_pt,
            baseline_pct=baseline_pct,
        )

    def insert_paragraph_break(self, story_id: str, index: int) -> TextEdit:
        return self._inner.insert_paragraph_break(story_id, index)

    def delete_paragraph_break(self, story_id: str, index: int) -> TextEdit:
        return self._inner.delete_paragraph_break(story_id, index)

    def set_paragraph_bullet(
        self, story_id: str, start: int, end: int, bullet: "dict[str, Any] | None",
    ) -> TextEdit:
        """Number or bullet the paragraphs a range touches.

        ``bullet`` is ``{"type": "autoNumber", "scheme": "arabicPeriod"}``,
        ``{"type": "character", "value": "•"}`` or ``{"type": "none"}``. ``None``
        restores the inherited bullet.
        """
        return self._inner.set_paragraph_bullet(story_id, start, end, json.dumps(bullet))

    def set_paragraph_alignment(
        self, story_id: str, start: int, end: int, alignment: "str | None",
    ) -> TextEdit:
        return self._inner.set_paragraph_alignment(story_id, start, end, alignment)

    def set_story_paragraphs(
        self, story_id: str, paragraphs: Sequence[Mapping[str, Any]],
    ) -> Story:
        return self._inner.set_story_paragraphs_json(
            story_id, json.dumps([dict(paragraph) for paragraph in paragraphs], allow_nan=False),
        )

    def add_comment(
        self,
        slide: SlideKey,
        text: str,
        *,
        author: str,
        initials: str = "",
        created: str,
        x: int = 0,
        y: int = 0,
    ) -> CommentEdit:
        """Add a slide comment at an EMU position."""
        return self._inner.add_comment(
            slide, text, author=author, initials=initials, created=created, x=x, y=y
        )

    def reply_to_comment(
        self,
        comment_id: str,
        text: str,
        *,
        author: str,
        initials: str = "",
        created: str,
    ) -> CommentEdit:
        """Reply to a comment thread, legacy or modern."""
        return self._inner.reply_to_comment(
            comment_id, text, author=author, initials=initials, created=created
        )

    def set_comment_status(self, comment_id: str, resolved: bool = True) -> CommentEdit:
        """Resolve or reopen a modern comment thread; legacy comments have no status."""
        return self._inner.set_comment_status(comment_id, resolved)

    def remove_comment(self, comment_id: str) -> CommentEdit:
        """Remove a comment; a thread root takes its replies with it."""
        return self._inner.remove_comment(comment_id)

    def set_comment_position(self, comment_id: str, x: int, y: int) -> CommentEdit:
        return self._inner.set_comment_position(comment_id, x, y)

    def comments(self) -> "list[Comment]":
        """Every comment on the deck, replies included."""
        return self._inner.comments()

    @property
    def comment_flavor(self) -> str:
        """Either ``legacy`` or ``modern``; a deck never carries both."""
        return self._inner.comment_flavor

    def set_comment_flavor(self, flavor: str) -> str:
        """Switch comment systems. Only legal while the deck has no comments."""
        return self._inner.set_comment_flavor(flavor)

    def register_font(
        self,
        family: str,
        data: "bytes | bytearray | memoryview",
        *,
        bold: bool = False,
        italic: bool = False,
    ) -> int:
        """Register a face for layout."""
        return self._inner.register_font(
            family, _as_bytes(data), bold=bold, italic=italic
        )

    def render_slide(self, slide: SlideKey) -> DisplayList:
        """Lay a slide out into the renderer's display list."""
        return self._inner.render_slide(slide)

    def register_fallback_font(
        self,
        family: str,
        data: "bytes | bytearray | memoryview",
        *,
        bold: bool = False,
        italic: bool = False,
    ) -> int:
        """Register a fallback face for missing glyphs."""
        return self._inner.register_fallback_font(
            family, _as_bytes(data), bold=bold, italic=italic
        )

    def hit_test(self, slide: SlideKey, x: float, y: float) -> HitTestResult | None:
        """Test display-list pixels from the slide's top-left corner."""
        return self._inner.hit_test(slide, x, y)

    def propose(
        self, agent_id: str, edits: Sequence[Mapping[str, object]], *,
        note: str | None = None,
    ) -> Proposal:
        """Stage edit objects without changing the presentation."""
        request = json.dumps(
            {"agentId": agent_id, "note": note, "edits": [dict(edit) for edit in edits]},
            allow_nan=False,
        )
        return Proposal._from_dict(json.loads(self._inner.propose_json(request)))

    def proposals(self) -> list[Proposal]:
        """Read pending proposals and their current stale targets."""
        return [
            Proposal._from_dict(value)
            for value in json.loads(self._inner.proposals_json())
        ]

    def list_proposals(self) -> list[Proposal]:
        """Alias of proposals, named as in the TypeScript API."""
        return self.proposals()

    def preview_proposal(self, proposal_id: str) -> ProposalPreview:
        """Preview edits against the current document without applying them."""
        return ProposalPreview._from_dict(
            json.loads(self._inner.preview_proposal_json(proposal_id))
        )

    def proposal_slide_strip(self, proposal_id: str) -> list[ProposalStripEntry]:
        """Read proposed slide order, including deleted slide ghosts."""
        return [
            ProposalStripEntry._from_dict(value)
            for value in json.loads(self._inner.proposal_slide_strip_json(proposal_id))
        ]

    def render_proposal(self, proposal_id: str, slide: SlideKey) -> DisplayList:
        """Render a proposed slide by ID or zero-based preview index."""
        return self._inner.render_proposal(proposal_id, slide)

    def layout_proposal_diff_slide(
        self, proposal_id: str, slide: SlideKey,
    ) -> ProposalDiffSlide:
        """Lay out proposal changes against the current slide."""
        return self._inner.layout_proposal_diff_slide(proposal_id, slide)

    def layout_proposal_diff_slide_by_id(
        self, proposal_id: str, slide_id: str,
    ) -> ProposalDiffSlide:
        """Lay out changes for a live, inserted, or deleted slide ID."""
        return self._inner.layout_proposal_diff_slide_by_id(proposal_id, slide_id)

    @overload
    def accept_proposal(
        self, proposal_id: str, *, force: bool = False, receipt: Literal[False] = False,
    ) -> bool: ...

    @overload
    def accept_proposal(
        self, proposal_id: str, *, force: bool = False, receipt: Literal[True],
    ) -> dict[str, Any]: ...

    @overload
    def accept_proposal(
        self, proposal_id: str, *, force: bool = False, receipt: bool,
    ) -> bool | dict[str, Any]: ...

    def accept_proposal(
        self, proposal_id: str, *, force: bool = False, receipt: bool = False,
    ) -> bool | dict[str, Any]:
        """Accept a proposal; receipt=True returns proposalId, applied, and snapshot."""
        return self._inner.accept_proposal(proposal_id, force=force, receipt=receipt)

    def reject_proposal(self, proposal_id: str) -> bool:
        """Remove a proposal without changing the presentation."""
        return self._inner.reject_proposal(proposal_id)

    def version(self) -> str:
        """This session's version token; every committed change, undo and redo included, moves it."""
        return self._inner.version()

    def read_content(self, request: "PptxReadRequest | None" = None) -> PptxReadResult:
        """Slides and their stories' text, with the version they were read at."""
        return json.loads(self._inner.read_content_json(_request_json(request or {})))

    def read_command_content(
        self, request: "PptxReadRequest | None" = None,
    ) -> dict[str, Any]:
        return json.loads(self._inner.read_command_content_json(_request_json(request or {})))

    def find_text(self, request: PptxFindRequest) -> PptxFindResult:
        """Exact, case-sensitive, paragraph-local search; overlapping matches all count."""
        return json.loads(self._inner.find_text_json(_request_json(request)))

    def export_structured(
        self,
        *,
        include_hidden_slides: bool = False,
        include_hidden_shapes: bool = False,
        include_notes: bool = False,
        include_comments: bool = False,
        include_formatting: bool = True,
        max_blocks: int = 10_000,
        max_bytes: int = 8_388_608,
    ) -> PptxStructuredResult:
        """Structured slide content and its version. ``max_bytes`` counts compact JSON bytes.

        Returns ``{"ok": True, "version", "content"}``, or ``{"ok": False, "version",
        "failure"}`` when the limits are unusable. Anchors belong to that version.
        """
        return json.loads(
            self._inner.export_structured_json(
                _export_options(
                    include_hidden_slides,
                    include_hidden_shapes,
                    include_notes,
                    include_comments,
                    include_formatting,
                    max_blocks,
                    max_bytes,
                )
            )
        )

    def export_markdown(
        self,
        *,
        include_hidden_slides: bool = False,
        include_hidden_shapes: bool = False,
        include_notes: bool = False,
        include_comments: bool = False,
        include_formatting: bool = True,
        max_blocks: int = 10_000,
        max_bytes: int | None = None,
        block_markers: bool = True,
    ) -> PptxMarkdownResult:
        """Export the committed deck as Markdown with versioned anchors.

        ``max_bytes`` counts UTF-8 bytes of Markdown text, including markers. The default is 8 MiB.
        Set ``block_markers=False`` to omit numbered comments and leave ``anchors`` empty.
        """
        return json.loads(
            self._inner.export_markdown_json(
                _export_options(
                    include_hidden_slides,
                    include_hidden_shapes,
                    include_notes,
                    include_comments,
                    include_formatting,
                    max_blocks,
                    max_bytes,
                ),
                _request_json({"blockMarkers": block_markers}),
            )
        )

    def validate_edits(self, request: PptxEditRequest) -> PptxValidationResult:
        """Run every check of ``apply_edits`` without changing anything."""
        return json.loads(self._inner.validate_edits_json(_request_json(request)))

    def apply_edits(self, request: PptxEditRequest) -> PptxEditResult:
        """Apply every step or none against ``expectVersion``, as one transaction.

        Policy failures come back as ``{"ok": False, ...}``; a malformed request raises
        ``ValueError``.
        """
        return json.loads(self._inner.apply_edits_json(_request_json(request)))

    def render_png(self, target: PngTarget, *, scale: float = 1.0,
                   background: str = "slide", max_shadow_pixels: "int | None" = None) -> Png:
        return self._inner.render_png(
            target, scale=scale, background=background, max_shadow_pixels=max_shadow_pixels
        )

    def export_pdf(
        self,
        *,
        slides: Sequence[int] | None = None,
        include_hidden: bool = False,
        title: str | None = None,
        author: str | None = None,
        max_bytes: int | None = None,
    ) -> PdfExport:
        """Export slides in deck order. Zero-based indexes count hidden slides."""
        return self._inner.export_pdf(
            slides=slides,
            include_hidden=include_hidden,
            title=title,
            author=author,
            max_bytes=max_bytes,
        )

    def save(self) -> bytes:
        """Serialize back to PPTX bytes, edits included."""
        return self._inner.save()

    def save_path(self, path: "str | os.PathLike[str]") -> None:
        """Serialize to a filesystem path, edits included."""
        self._inner.save_path(os.fspath(path))

    def state_vector(self) -> bytes:
        """This replica's state vector, to hand a peer so it can compute a diff.

        Raises ``NotCollaborativeError`` unless the deck is collaborative.
        """
        return self._inner.state_vector()

    def encode_state_vector(self) -> bytes:
        """Alias of state_vector, named as in the TypeScript API."""
        return self.state_vector()

    def state_as_update(self) -> bytes:
        """The whole document as one update, for a peer joining from nothing."""
        return self._inner.state_as_update()

    def encode_state_as_update(
        self, remote_state_vector: "bytes | bytearray | memoryview | None" = None,
    ) -> bytes:
        """Encode the full state, or a diff for the given remote state vector."""
        if remote_state_vector is None:
            return self.state_as_update()
        return self.diff(remote_state_vector)

    def diff(self, state_vector: "bytes | bytearray | memoryview") -> bytes:
        """The update carrying everything the peer's state vector is missing."""
        return self._inner.diff(
            _as_bytes(state_vector, max_length=MAX_COLLABORATION_BYTES)
        )

    def encode_diff(self, remote_state_vector: "bytes | bytearray | memoryview") -> bytes:
        """Alias of diff, named as in the TypeScript API."""
        return self.diff(remote_state_vector)

    def apply_update(self, update: "bytes | bytearray | memoryview") -> Deck:
        """Merge a peer's update and return the deck it produced."""
        return self._inner.apply_update(
            _as_bytes(update, max_length=MAX_COLLABORATION_BYTES)
        )

    @property
    def can_undo(self) -> bool:
        return self._inner.can_undo

    @property
    def can_redo(self) -> bool:
        return self._inner.can_redo

    def undo(self) -> bool:
        return self._inner.undo()

    def redo(self) -> bool:
        return self._inner.redo()

    def history_step(self, direction: Literal["undo", "redo"]) -> dict[str, Any]:
        return self._inner.history_step(direction)

    def add_undo_barrier(self) -> None:
        """Close the current undo step so the next edit starts a new one."""
        self._inner.add_undo_barrier()

    def add_undo_boundary(self) -> None:
        """Alias of add_undo_barrier, named as in the TypeScript API."""
        self.add_undo_barrier()

    @property
    def undo_capture_mode(self) -> Literal["auto", "manual"]:
        return self._inner.undo_capture_mode

    def set_undo_capture_mode(self, mode: Literal["auto", "manual"]) -> None:
        self._inner.set_undo_capture_mode(mode)

    def __getitem__(self, slide: SlideKey) -> Slide:
        return self._inner.slide(slide)

    def __iter__(self) -> Iterator[Slide]:
        return (self._inner.slide(index) for index in range(self.slide_count))

    def __len__(self) -> int:
        return self.slide_count

    def __repr__(self) -> str:
        return f"Presentation(slides={self.slide_count})"


def export_pptx_structured(
    data: "bytes | bytearray | memoryview",
    *,
    options: "PptxExportOptions | None" = None,
) -> PptxStructuredContent:
    """Export PPTX bytes as structured content whose anchors address this snapshot only.

    ``options`` uses the camelCase wire keys. Raises ``ExportError`` for refused options (its
    ``failure`` is the refusal) and ``ParseError`` for bytes that are not a readable PPTX.
    """
    return _content(_export_pptx_structured_json(_as_bytes(data), _request_json(options or {})))


def export_pptx_markdown(
    data: "bytes | bytearray | memoryview",
    *,
    options: "PptxExportOptions | None" = None,
    block_markers: bool = True,
) -> PptxMarkdownContent:
    """Export PPTX bytes as Markdown. ``maxBytes`` counts UTF-8 bytes of Markdown text.

    Set ``block_markers=False`` to omit numbered comments and leave ``anchors`` empty.
    """
    return _content(
        _export_pptx_markdown_json(
            _as_bytes(data),
            _request_json(options or {}),
            _request_json({"blockMarkers": block_markers}),
        )
    )


def render_pptx_markdown(
    content: "PptxStructuredContent | Mapping[str, Any]",
    *,
    max_bytes: int = 8_388_608,
    block_markers: bool = True,
) -> PptxMarkdownContent:
    """Render structured content as Markdown. ``max_bytes`` counts UTF-8 bytes of Markdown text.

    Set ``block_markers=False`` to omit numbered comments and leave ``anchors`` empty.
    Raises ``ExportError`` for a refused limit or content that contradicts itself, and
    ``ValueError`` for content that is not schema version 1.
    """
    return _content(
        _render_pptx_markdown_json(
            json.dumps(dict(content), allow_nan=False),
            _request_json({"maxBytes": max_bytes, "blockMarkers": block_markers}),
        )
    )


def _content(envelope: str) -> Any:
    outcome = json.loads(envelope)
    if not outcome["ok"]:
        error = ExportError(outcome["failure"]["message"])
        error.failure = outcome["failure"]
        raise error
    return outcome["content"]


def _export_options(
    include_hidden_slides: bool,
    include_hidden_shapes: bool,
    include_notes: bool,
    include_comments: bool,
    include_formatting: bool,
    max_blocks: int,
    max_bytes: int | None,
) -> str:
    return _request_json(
        {
            "includeHiddenSlides": include_hidden_slides,
            "includeHiddenShapes": include_hidden_shapes,
            "includeNotes": include_notes,
            "includeComments": include_comments,
            "includeFormatting": include_formatting,
            "maxBlocks": max_blocks,
            **({"maxBytes": max_bytes} if max_bytes is not None else {}),
        }
    )


def _request_json(request: "Mapping[str, object]") -> str:
    return json.dumps(dict(request), allow_nan=False)


def _as_limits(limits: "Mapping[str, int] | None") -> "dict[str, int] | None":
    return None if limits is None else dict(limits)


def _as_bytes(
    data: "bytes | bytearray | memoryview", *, max_length: "int | None" = None
) -> bytes:
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes, bytearray, or memoryview")
    length = memoryview(data).nbytes
    if max_length is not None and length > max_length:
        raise PptxError(
            f"collaboration payload is {length} bytes, exceeds the "
            f"{max_length}-byte limit"
        )
    return data if isinstance(data, bytes) else bytes(data)
