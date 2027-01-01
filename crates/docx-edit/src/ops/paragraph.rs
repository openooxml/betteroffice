//! Paragraph structure and properties: split, merge, attribute deltas, tab
//! stops, indent steps, style application, and paraId maintenance.
//!
//! A paragraph is not a container here. Its text is a plain run of story
//! units, and its identity and properties live on the pilcrow embed that
//! TERMINATES it — so splitting a paragraph is inserting one pilcrow, merging
//! two is removing one, and every property op writes to a pilcrow's map.
//!
//! Two consequences follow. First, splitting has to decide which half keeps
//! the original paraId: the new pilcrow takes it and terminates the FIRST
//! half, while the original pilcrow — now ending the second half — is
//! re-minted. Second, merging has to decide whose properties survive; a plain
//! merge lets the deleted mark's properties and paraId win, so the earlier
//! paragraph's identity carries over. Tracked-change resolution uses the
//! opposite rule, for the reasons its own module docs give.
//!
//! Style resolution stays outside the CRDT. Ops that apply a style take a
//! host-supplied [`ResolvedStyleProjection`] rather than reading `styles.xml`,
//! and reject an unknown style before touching the document.
//!
//! Spacing, indent and tab values are authored OOXML units — twips and
//! line-spacing units — never pixels.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use yrs::types::text::YChange;
use yrs::types::{Attrs, Delta};
use yrs::{
    Any, Assoc, ID, In, IndexedSequence, Map, MapPrelim, MapRef, Out, ReadTxn, StickyIndex, Text,
    TextRef, Transact, TransactionMut,
};

use crate::format::{PROTECTED_ATTRS, Patch};
use crate::identity::{
    self, IdAllocator, OOXML_PARA_ID, PARA_ORIGIN, PARAGRAPH_IDS, SOURCE_PARA_ID,
};
use crate::op::{OpError, OpResult, ParaBounds, Receipt, SplitReceipt, para_bounds};
use crate::ops::bookmarks::{Carry, Change};
use crate::ops::{
    Chunk, ChunkKind, SuggestionEnds, adjacent_paragraph_change_revision_id, adjacent_revision_id,
    adopt_pilcrow, block_embed_at, capture_pilcrow, needs_mark_before, paragraph_content_before,
    position_chunks, revision_id_in_range, snapshot_range, snapshot_ranges,
};
use crate::{
    DEL, EditCtx, EditingDoc, KIND_KEY, PARA_ID, PPR_CHANGE, PPR_DEL, PPR_INS, ParagraphId,
    ParagraphIdOrigin, Position, StoryRange, check_position, insertion_attrs, next_pilcrow,
    revision_value, story_ref,
};

/// The paragraph attributes a style definition owns. Applying a style resets
/// every one of them to the style's value, or clears it when the style has
/// none — an attribute here is never left over from the previous style.
pub const STYLE_CONTROLLED_PARA_ATTRS: [&str; 20] = [
    "alignment",
    "spaceBefore",
    "spaceBeforeLines",
    "spaceAfterLines",
    "beforeAutospacing",
    "afterAutospacing",
    "spaceAfter",
    "lineSpacing",
    "lineSpacingRule",
    "indentLeft",
    "indentRight",
    "indentFirstLine",
    "hangingIndent",
    "contextualSpacing",
    "keepNext",
    "keepLines",
    "widowControl",
    "pageBreakBefore",
    "outlineLevel",
    "defaultTextFormatting",
];

/// The run marks swept from a paragraph's text before the new style's own run
/// formatting is written, so direct formatting from the old style cannot
/// survive the switch.
pub const STYLE_CONTROLLED_MARKS: [&str; 7] = [
    "bold",
    "italic",
    "fontSize",
    "fontFamily",
    "textColor",
    "underline",
    "strike",
];

/// The only paragraph properties an EMPTY second half inherits on split —
/// pressing Enter at the end of a paragraph starts a clean one that keeps the
/// style and vertical rhythm but nothing else, with run defaults rebuilt from
/// the formatting at the caret.
const INHERITED_PARA_ATTRS: [&str; 11] = [
    "defaultTextFormatting",
    "pStyle",
    "lineSpacing",
    "lineSpacingRule",
    "spaceAfter",
    "spaceBefore",
    "spaceBeforeLines",
    "spaceAfterLines",
    "beforeAutospacing",
    "afterAutospacing",
    "contextualSpacing",
];

const BORDERS: &str = "borders";
pub(super) const TABS: &str = "tabs";
const INDENT_LEFT: &str = "indentLeft";
const DEFAULT_TEXT_FORMATTING: &str = "defaultTextFormatting";

/// Default half-inch indent step in twips.
pub const INDENT_STEP_TWIPS: f64 = 720.0;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum MergeDirection {
    /// Delete THIS paragraph's mark, merging it with the following paragraph.
    Forward,
    /// Delete the PREVIOUS paragraph's mark, merging this paragraph into it.
    Backward,
}

/// Which paragraphs an op targets. Every variant is resolved and validated
/// before any mutation, so an unknown id never leaves a partial edit.
#[derive(Clone, Debug, PartialEq)]
pub enum ParaSelector {
    One(ParagraphId),
    /// Resolved in the order given; an unknown id in the list is an error.
    Many(Vec<ParagraphId>),
    /// Every paragraph whose content or mark intersects the range.
    Range(StoryRange),
}

/// One tab stop; `pos` is in twips, `alignment` is the `w:tab` val (`left`, `center`, `right`,
/// `decimal`, `bar`), `leader` the optional leader character name.
#[derive(Clone, Debug, PartialEq)]
pub struct TabStop {
    pub pos: f64,
    pub alignment: String,
    pub leader: Option<String>,
}

impl TabStop {
    fn to_any(&self) -> Any {
        let mut map = HashMap::from([
            ("position".into(), Any::Number(self.pos)),
            ("alignment".into(), Any::from(self.alignment.as_str())),
        ]);
        if let Some(leader) = &self.leader {
            map.insert("leader".into(), Any::from(leader.as_str()));
        }
        Any::Map(Arc::new(map))
    }
}

/// A tri-state paragraph-property delta: [`Patch::Keep`] leaves the current
/// value, [`Patch::Clear`] removes the property, [`Patch::Set`] writes it.
/// Spacing and indent values are authored OOXML units, never pixels.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ParaAttrDelta {
    pub alignment: Patch<String>,
    pub line_spacing: Patch<f64>,
    pub line_spacing_rule: Patch<String>,
    pub space_before: Patch<f64>,
    pub space_after: Patch<f64>,
    pub indent_left: Patch<f64>,
    pub indent_right: Patch<f64>,
    pub indent_first_line: Patch<f64>,
    pub hanging_indent: Patch<f64>,
    pub bidi: Patch<bool>,
    pub tabs: Patch<Vec<TabStop>>,
    /// The paragraph-mark run defaults (`defaultTextFormatting`), as an opaque attr map.
    pub default_text_formatting: Patch<BTreeMap<String, Any>>,
    /// Every paragraph property without a typed field above, written as given;
    /// `None` clears the key. Schema-managed identity keys are rejected.
    pub other: BTreeMap<String, Option<Any>>,
}

/// A style definition already resolved by the host, injected because the
/// `styles.xml` cascade lives outside the CRDT.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ResolvedStyleProjection {
    pub style_id: String,
    /// Host-verified existence. `false` yields [`OpError::UnknownStyle`]
    /// before any mutation.
    pub known: bool,
    /// Values for the [`STYLE_CONTROLLED_PARA_ATTRS`] keys — a missing or null
    /// entry clears that attribute — plus any list attributes when the style
    /// defines numbering.
    pub paragraph_attrs: BTreeMap<String, Any>,
    /// The style's run formatting as story attribute values (`bold`,
    /// `fontSize`, …), applied after the [`STYLE_CONTROLLED_MARKS`] sweep.
    pub run_marks: BTreeMap<String, Any>,
}

struct TargetPara {
    story_id: String,
    story: TextRef,
    bounds: ParaBounds,
    map: MapRef,
}

fn all_targets<T: ReadTxn>(txn: &T) -> Vec<TargetPara> {
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return Vec::new();
    };
    let mut story_ids: Vec<&str> = crate::live_stories(&stories, txn)
        .map(|(id, _)| id)
        .collect();
    story_ids.sort_unstable();
    story_ids
        .into_iter()
        .flat_map(|story_id| story_targets(txn, story_id))
        .collect()
}

/// The paragraphs of the live story `story_id`, in order.
fn story_targets<T: ReadTxn>(txn: &T, story_id: &str) -> Vec<TargetPara> {
    let Some(story) = crate::story_text(txn, story_id) else {
        return Vec::new();
    };
    let mut pilcrow_maps: HashMap<u32, MapRef> = crate::pilcrows(&story, txn).into_iter().collect();
    para_bounds(&story, txn)
        .into_iter()
        .filter_map(|bounds| {
            let map = pilcrow_maps.remove(&bounds.pilcrow)?;
            Some(TargetPara {
                story_id: story_id.to_owned(),
                story: story.clone(),
                bounds,
                map,
            })
        })
        .collect()
}

/// Resolves a selector to pilcrow targets, validating BEFORE any mutation.
fn resolve_selector<T: ReadTxn>(txn: &T, selector: &ParaSelector) -> OpResult<Vec<TargetPara>> {
    match selector {
        ParaSelector::One(id) => {
            let target = all_targets(txn)
                .into_iter()
                .find(|target| target.bounds.para_id == *id)
                .ok_or_else(|| crate::empty_cells::unknown_paragraph(txn, id))?;
            Ok(vec![target])
        }
        ParaSelector::Many(ids) => {
            let mut by_id: HashMap<String, TargetPara> = all_targets(txn)
                .into_iter()
                .map(|target| (target.bounds.para_id.clone(), target))
                .collect();
            ids.iter()
                .map(|id| {
                    by_id
                        .remove(id)
                        .ok_or_else(|| crate::empty_cells::unknown_paragraph(txn, id))
                })
                .collect()
        }
        ParaSelector::Range(range) => {
            if range.end < range.start {
                return Err(OpError::InvalidRange {
                    start: range.start,
                    end: range.end,
                });
            }
            let mut targets = story_targets(txn, &range.story);
            targets.retain(|target| {
                target.bounds.start <= range.end && target.bounds.pilcrow >= range.start
            });
            if targets.is_empty() {
                return Err(match story_ref(txn, &range.story) {
                    Err(error @ crate::EditError::CellHasNoStory(_)) => error.into(),
                    _ => OpError::UnknownStory(range.story.clone()),
                });
            }
            Ok(targets)
        }
    }
}

fn set_or_remove(txn: &mut TransactionMut<'_>, map: &MapRef, key: &str, value: Option<Any>) {
    match value {
        Some(value) if value != Any::Null => {
            map.insert(txn, key.to_owned(), value);
        }
        _ => {
            map.remove(txn, key);
        }
    }
}

/// Writes a style's paragraph-attribute projection: each
/// [`STYLE_CONTROLLED_PARA_ATTRS`] key is reset to the projection's value or
/// cleared when it has none, and any extra key (list attributes) is applied as
/// given. Errors on a schema-managed identity key.
fn apply_paragraph_attr_projection(
    txn: &mut TransactionMut<'_>,
    map: &MapRef,
    attrs: &BTreeMap<String, Any>,
) -> OpResult<()> {
    for key in STYLE_CONTROLLED_PARA_ATTRS {
        set_or_remove(txn, map, key, attrs.get(key).cloned());
    }
    for (key, value) in attrs {
        if STYLE_CONTROLLED_PARA_ATTRS.contains(&key.as_str()) {
            continue;
        }
        if crate::is_identity_key(key) {
            return Err(OpError::ReservedKey(key.clone()));
        }
        set_or_remove(txn, map, key, Some(value.clone()));
    }
    if let Some(Out::Any(Any::Map(original))) = map.get(txn, "_originalFormatting") {
        let mut original = (*original).clone();
        for key in [
            "spaceBefore",
            "spaceAfter",
            "spaceBeforeLines",
            "spaceAfterLines",
            "beforeAutospacing",
            "afterAutospacing",
        ] {
            match attrs.get(key) {
                Some(value) if *value != Any::Null => {
                    original.insert(key.to_owned(), value.clone());
                }
                _ => {
                    original.remove(key);
                }
            }
        }
        map.insert(txn, "_originalFormatting", Any::Map(Arc::new(original)));
    }
    sync_original_formatting(
        txn,
        map,
        &[],
        &[
            "lineSpacing",
            "lineSpacingRule",
            "indentLeft",
            "indentLeftChars",
            "indentRight",
            "indentRightChars",
            "indentFirstLine",
            "indentFirstLineChars",
            "hangingIndent",
            "hangingIndentChars",
        ],
    );
    Ok(())
}

/// The run defaults a paragraph started at `at` carries, as Word carries the insertion point's
/// formatting: the unit before the caret's, or the mark's own when the paragraph is empty.
fn caret_run_formatting<T: ReadTxn>(
    chunks: &[Chunk],
    at: u32,
    txn: &T,
    props: &[(String, Any)],
) -> Option<Any> {
    let before = chunks
        .iter()
        .find(|chunk| chunk.start < at && at <= chunk.end())
        .filter(|chunk| match &chunk.kind {
            ChunkKind::Pilcrow(_) => false,
            ChunkKind::Embed(Some(map)) => !crate::map_string(map, txn, KIND_KEY)
                .is_some_and(|kind| crate::segments::is_block_embed(&kind)),
            _ => true,
        });
    match before {
        Some(chunk) => crate::seed::mark_run_formatting(&chunk.attrs),
        None => {
            let defaults = props
                .iter()
                .find(|(key, _)| key == DEFAULT_TEXT_FORMATTING)
                .map(|(_, defaults)| crate::seed::mark_run_attrs(defaults))?;
            crate::seed::mark_run_formatting(defaults.iter().map(|(key, value)| (key, value)))
        }
    }
}

impl EditingDoc {
    /// The paragraphs of `selector` for a change: those that no content control locks, and a
    /// refusal when it locks them all.
    fn paragraphs_to_change<T: ReadTxn>(
        &self,
        txn: &T,
        selector: &ParaSelector,
    ) -> OpResult<Vec<TargetPara>> {
        let mut targets = resolve_selector(txn, selector)?;
        let stories: BTreeSet<&str> = targets.iter().map(|target| &*target.story_id).collect();
        let locked: BTreeSet<String> = stories
            .into_iter()
            .filter(|story| self.refuse_locked(txn, story).is_err())
            .map(str::to_owned)
            .collect();
        if !locked.is_empty() {
            targets.retain(|target| !locked.contains(&*target.story_id));
            if targets.is_empty() {
                return Err(OpError::LockedSdt);
            }
        }
        Ok(targets)
    }

    /// Splits a paragraph by inserting exactly ONE pilcrow at `at`.
    ///
    /// The new pilcrow terminates the FIRST half, carrying the source
    /// paragraph's full properties, its ORIGINAL paraId and its Word
    /// paragraph ID; the original pilcrow is re-minted with a fresh paraId and
    /// a freshly allocated Word paragraph ID and becomes the second half's
    /// mark. What the second half then keeps depends on where the split fell:
    ///
    /// - mid-paragraph: it keeps its own properties;
    /// - at the paragraph end, so the second half is empty: only
    ///   the `INHERITED_PARA_ATTRS` subset survives, with `defaultTextFormatting`
    ///   rebuilt from the run formatting at the caret, so typing continues in it;
    /// - at the end WITH a `next_style`: it switches to that style's
    ///   projection outright instead.
    ///
    /// Paragraph borders are cleared in every case, because Word never
    /// propagates `w:pBdr` across a split. Suggesting mode stamps the inserted
    /// pilcrow `ins` and `pPrIns`, reusing an adjacent revision by the same
    /// author when there is one.
    ///
    /// Errors when `next_style` is not known, before any mutation, and when
    /// `at` does not address a position inside a story.
    pub fn split_paragraph(
        &self,
        ctx: &EditCtx,
        at: Position,
        next_style: Option<&ResolvedStyleProjection>,
    ) -> OpResult<SplitReceipt> {
        self.refuse_content_write(&at.story)?;
        let mut txn = self.transact_for(ctx);
        self.split_paragraph_in_transaction(ctx, &mut txn, at, next_style, None)
    }

    pub(crate) fn split_paragraph_in_transaction(
        &self,
        ctx: &EditCtx,
        txn: &mut TransactionMut<'_>,
        mut at: Position,
        next_style: Option<&ResolvedStyleProjection>,
        revision_id: Option<String>,
    ) -> OpResult<SplitReceipt> {
        if let Some(projection) = next_style
            && !projection.known
        {
            return Err(OpError::UnknownStyle(projection.style_id.clone()));
        }
        let story = story_ref(txn, &at.story)?;
        check_position(&story, txn, at.index)?;
        identity::promote_at(self, txn, &at.story, &story, at.index);
        let mut ids = IdAllocator::new(self, txn);
        let second_para_id = ids.session_key(self, txn);
        let chunks = position_chunks(&story, txn, &mut at.index);
        let revision_id = ctx.is_suggesting().then(|| {
            revision_id.unwrap_or_else(|| {
                adjacent_revision_id(&chunks, at.index, crate::INS, &ctx.author)
                    .or_else(|| {
                        adjacent_paragraph_change_revision_id(&chunks, at.index, txn, &ctx.author)
                    })
                    .unwrap_or_else(|| self.next_id(txn))
            })
        });
        let (orig_index, orig_map) =
            next_pilcrow(&story, txn, at.index).ok_or(OpError::ExpectedPilcrow {
                story: at.story.clone(),
                index: at.index,
            })?;
        let (first_para_id, mut props) = capture_pilcrow(&orig_map, txn);
        self.mark_provenance_key(txn, &first_para_id);
        self.mark_provenance_key(txn, &second_para_id);
        // A mark kept before a pending block carries that block's revision; the new mark does not,
        // and a suggested one carries no change but its own. What it does not take, the mark keeps.
        let block_revisions = snapshot_range(&story, txn, orig_index + 1, orig_index + 2)
            .first()
            .and_then(|chunk| chunk.block_revisions(txn))
            .unwrap_or_default();
        props.retain(|(key, value)| match key.as_str() {
            PPR_INS | PPR_DEL if ctx.is_suggesting() => false,
            PPR_INS => block_revisions[0].as_ref() != Some(value),
            PPR_DEL => block_revisions[1].as_ref() != Some(value),
            _ => true,
        });
        let second_half_empty = orig_index == at.index;

        let ins = revision_id
            .as_ref()
            .map(|id| revision_value(id, &ctx.revision_author()));
        let carry = Carry::capture(&story, txn, at.index, at.index, None);
        let ends =
            SuggestionEnds::around(&story, txn, at.index..at.index, &chunks, ins.as_ref(), None);
        let new_pilcrow = story.insert_embed_with_attributes(
            txn,
            at.index,
            MapPrelim::default(),
            insertion_attrs(ins, None),
        );
        ends.write(txn, &story, at.index + 1);
        new_pilcrow.insert(txn, KIND_KEY, crate::PILCROW_KIND);
        new_pilcrow.insert(txn, PARA_ID, first_para_id.as_str());
        for (key, value) in &props {
            new_pilcrow.insert(txn, key.clone(), value.clone());
        }
        if let Some(id) = revision_id.as_ref() {
            new_pilcrow.insert(txn, PPR_INS, revision_value(id, &ctx.revision_author()));
        }

        // The original pilcrow now terminates the second half: re-mint its identity, then apply
        // post-split inheritance.
        orig_map.insert(txn, PARA_ID, second_para_id.as_str());
        if second_half_empty {
            if let Some(next) = next_style {
                // A `w:next` switch starts from nothing: drop the source
                // properties before writing the projection.
                for (key, _) in &props {
                    orig_map.remove(txn, key);
                }
                orig_map.insert(txn, "pStyle", next.style_id.as_str());
                apply_paragraph_attr_projection(txn, &orig_map, &next.paragraph_attrs)?;
                orig_map.remove(txn, BORDERS);
            } else {
                // Blank-attr inheritance: keep only the inherited subset; borders fall out of it.
                for (key, _) in &props {
                    if !INHERITED_PARA_ATTRS.contains(&key.as_str()) {
                        orig_map.remove(txn, key);
                    }
                }
                let carried = caret_run_formatting(&chunks, at.index, &*txn, &props);
                set_or_remove(txn, &orig_map, DEFAULT_TEXT_FORMATTING, carried);
            }
        } else {
            // Mid-paragraph split keeps the second half's pPr; Word never propagates w:pBdr.
            orig_map.remove(txn, BORDERS);
        }
        orig_map.remove(txn, SOURCE_PARA_ID);
        orig_map.remove(txn, PARA_ORIGIN);
        ids.bind(txn, &orig_map, &second_para_id, ParagraphIdOrigin::Authored);
        if let Some(carry) = carry {
            carry.apply(
                txn,
                &[Change::Split { at: at.index }],
                &[(at.index, new_pilcrow)],
            );
        }
        Ok(SplitReceipt {
            first_para_id,
            second_para_id,
            revision_ids: revision_id.into_iter().collect(),
        })
    }

    /// Merges the paragraph with its neighbour by deleting the boundary
    /// pilcrow. The survivor adopts the deleted mark's properties and paraId,
    /// so the EARLIER paragraph's identity wins.
    ///
    /// Suggesting mode normally retains the mark, stamping it `del` and
    /// `pPrDel`. The exception is backspacing over this same author's still
    /// pending split: that retracts the suggestion, physically removing the
    /// pilcrow rather than authoring a second, contradictory revision.
    ///
    /// The receipt's range is the caret position after the merge. Errors when
    /// the paragraph is unknown, when merging forward from a story's last
    /// paragraph, and when merging backward from its first.
    pub fn merge_paragraphs(
        &self,
        ctx: &EditCtx,
        para: &str,
        direction: MergeDirection,
    ) -> OpResult<Receipt> {
        let mut txn = self.transact_for(ctx);
        let targets = all_targets(&txn);
        let index = targets
            .iter()
            .position(|target| target.bounds.para_id == para)
            .ok_or_else(|| crate::empty_cells::unknown_paragraph(&txn, para))?;
        let boundary_index = match direction {
            MergeDirection::Forward => {
                let is_last_in_story = targets
                    .get(index + 1)
                    .is_none_or(|next| next.story_id != targets[index].story_id);
                if is_last_in_story {
                    return Err(OpError::CannotMergeFinalParagraph(para.to_owned()));
                }
                index
            }
            MergeDirection::Backward => {
                let has_previous =
                    index > 0 && targets[index - 1].story_id == targets[index].story_id;
                if !has_previous {
                    return Err(OpError::NoParagraphBefore(para.to_owned()));
                }
                index - 1
            }
        };
        let boundary = &targets[boundary_index];
        self.refuse_locked(&txn, &boundary.story_id)?;
        let survivor = &targets[boundary_index + 1];
        let story = boundary.story.clone();
        let pilcrow_index = boundary.bounds.pilcrow;
        let needs_boundary = block_embed_at(&story, &txn, pilcrow_index + 1)
            && paragraph_content_before(&story, &txn, pilcrow_index)
            && needs_mark_before(&story, &txn, pilcrow_index + 1);
        let own_insert = ctx
            .is_suggesting()
            .then(|| paragraph_revision_id(&boundary.map, &txn, PPR_INS, &ctx.author))
            .flatten();
        let revision_id = (ctx.is_suggesting() && own_insert.is_none()).then(|| {
            let chunks = snapshot_range(
                &story,
                &txn,
                pilcrow_index.saturating_sub(1),
                pilcrow_index.saturating_add(1),
            );
            adjacent_revision_id(&chunks, pilcrow_index, DEL, &ctx.author)
                .unwrap_or_else(|| self.next_id(&txn))
        });

        // Ahead of a break that is itself suggested, the author's own split stays a suggestion.
        let waits = needs_boundary
            && own_insert.is_some()
            && snapshot_range(&story, &txn, pilcrow_index + 1, pilcrow_index + 2)
                .first()
                .and_then(|chunk| chunk.block_revisions(&txn))
                .is_some_and(|revisions| revisions.iter().any(Option::is_some));
        if waits {
            let caret = crate::op::loc_range_in_txn(
                &boundary.story_id,
                &story,
                &txn,
                pilcrow_index,
                pilcrow_index,
            )?;
            return Ok(Receipt {
                new_para_ids: Vec::new(),
                revision_ids: Vec::new(),
                range: Some(caret),
            });
        }
        if revision_id.is_some() || own_insert.is_some() || !needs_boundary {
            self.mark_provenance_key(&txn, &boundary.bounds.para_id);
        }
        if revision_id.is_none() && !needs_boundary {
            self.mark_provenance_key(&txn, &survivor.bounds.para_id);
        }
        let carry = (revision_id.is_none() && !needs_boundary)
            .then(|| Carry::capture(&story, &txn, pilcrow_index, pilcrow_index + 1, None))
            .flatten();
        if own_insert.is_some() {
            // Backspacing over this author's still-pending split retracts the
            // suggestion itself; it must not author a second pPrDel revision.
            if needs_boundary {
                // The mark stays; every stamp of the retracted revision goes with it.
                for key in [PPR_INS, PPR_DEL] {
                    if paragraph_revision_id(&boundary.map, &txn, key, &ctx.author) == own_insert {
                        boundary.map.remove(&mut txn, key);
                    }
                }
                let stamps = snapshot_range(&story, &txn, pilcrow_index, pilcrow_index + 1)
                    .first()
                    .map(|chunk| chunk.attrs.clone())
                    .unwrap_or_default();
                for key in [crate::INS, DEL] {
                    if stamps
                        .get(key)
                        .and_then(|stamp| super::revision_id_for_author(stamp, &ctx.author))
                        == own_insert
                    {
                        story.format(
                            &mut txn,
                            pilcrow_index,
                            1,
                            Attrs::from([(Arc::from(key), Any::Null)]),
                        );
                    }
                }
            } else {
                let (donor_id, mut donor_props) = capture_pilcrow(&boundary.map, &txn);
                let mark_revisions = [PPR_INS, PPR_DEL];
                donor_props.retain(|(key, _)| !mark_revisions.contains(&key.as_str()));
                story.remove_range(&mut txn, pilcrow_index, 1);
                adopt_pilcrow(
                    &mut txn,
                    &survivor.map,
                    &donor_id,
                    &donor_props,
                    &mark_revisions,
                );
                if let Some(carry) = carry {
                    carry.removed(&mut txn, pilcrow_index, pilcrow_index + 1);
                }
            }
        } else if let Some(id) = revision_id.as_ref() {
            let revision = revision_value(id, &ctx.revision_author());
            story.format(
                &mut txn,
                pilcrow_index,
                1,
                Attrs::from([(Arc::from(DEL), revision.clone())]),
            );
            boundary.map.insert(&mut txn, PPR_DEL, revision);
        } else if !needs_boundary {
            let (donor_id, donor_props) = capture_pilcrow(&boundary.map, &txn);
            story.remove_range(&mut txn, pilcrow_index, 1);
            adopt_pilcrow(&mut txn, &survivor.map, &donor_id, &donor_props, &[]);
            if let Some(carry) = carry {
                carry.removed(&mut txn, pilcrow_index, pilcrow_index + 1);
            }
        }
        let caret = crate::op::loc_range_in_txn(
            &boundary.story_id,
            &story,
            &txn,
            pilcrow_index,
            pilcrow_index,
        )?;
        Ok(Receipt {
            new_para_ids: Vec::new(),
            revision_ids: own_insert.into_iter().chain(revision_id).collect(),
            range: Some(caret),
        })
    }

    pub(crate) fn set_paragraph_language(
        &self,
        ctx: &EditCtx,
        target: &crate::ParagraphTarget,
        patch: &Any,
    ) -> OpResult<()> {
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &target.story)?;
        let map = crate::pilcrows(&story, &txn)
            .into_iter()
            .map(|(_, map)| map)
            .find(|map| {
                crate::map_string(map, &txn, PARA_ID).as_deref() == Some(target.para_id.as_str())
            })
            .ok_or_else(|| OpError::UnknownPara(target.para_id.clone()))?;
        let previous = map.get(&txn, "language").and_then(|value| match value {
            Out::Any(value) => Some(value),
            _ => None,
        });
        let language = crate::format::merge_language(previous.as_ref(), patch);
        if previous.as_ref() != Some(&language) {
            map.insert(&mut txn, "language", language);
            identity::promote(self, &mut txn, &map);
        }
        Ok(())
    }

    /// Applies a tri-state paragraph attribute delta to the selected
    /// paragraphs in one transaction. In suggesting mode a `pPrChange` record
    /// capturing the before and after property maps is appended to every
    /// paragraph the delta actually changed, and the receipt carries its
    /// revision id; a delta that changes nothing stamps nothing. Errors when
    /// the delta names a schema-managed identity key, before any mutation.
    pub fn set_paragraph_attrs(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        delta: &ParaAttrDelta,
    ) -> OpResult<Receipt> {
        self.set_paragraph_attrs_with_restyle(ctx, selector, delta, None)
    }

    /// Applies a paragraph style while preserving direct character formatting.
    pub fn restyle_paragraphs(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        style_id: &str,
        styles: &crate::seed::StyleResolver,
    ) -> OpResult<Receipt> {
        let mut delta = ParaAttrDelta::default();
        delta
            .other
            .insert("pStyle".to_owned(), Some(Any::from(style_id)));
        self.set_paragraph_attrs_with_restyle(ctx, selector, &delta, Some((style_id, styles)))
    }

    fn set_paragraph_attrs_with_restyle(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        delta: &ParaAttrDelta,
        restyle: Option<(&str, &crate::seed::StyleResolver)>,
    ) -> OpResult<Receipt> {
        for key in delta.other.keys() {
            if crate::is_identity_key(key) {
                return Err(OpError::ReservedKey(key.clone()));
            }
        }
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        let mut snapshots = HashMap::new();
        if restyle.is_some() || ctx.is_suggesting() {
            let mut ranges: HashMap<&str, (&TextRef, Vec<(u32, u32)>)> = HashMap::new();
            for target in &targets {
                ranges
                    .entry(target.story_id.as_str())
                    .or_insert_with(|| (&target.story, Vec::new()))
                    .1
                    .push((target.bounds.start, target.bounds.pilcrow + 1));
            }
            for (story_id, (story, mut ranges)) in ranges {
                snapshots.insert(story_id, snapshot_ranges(story, &txn, &mut ranges));
            }
        }
        let revision_id = ctx.is_suggesting().then(|| {
            targets
                .iter()
                .find_map(|target| {
                    revision_id_in_range(
                        paragraph_chunks(&snapshots[target.story_id.as_str()], &target.bounds),
                        target.bounds.start,
                        target.bounds.pilcrow + 1,
                        crate::INS,
                        &ctx.author,
                    )
                })
                .unwrap_or_else(|| self.next_id(&txn))
        });
        let mut changed = false;
        let mut inherited = RestyleInheritanceCache::new();
        for target in &targets {
            let previous = paragraph_formatting(&target.map, &txn);
            if !ctx.is_suggesting()
                && let Some((style_id, styles)) = restyle
            {
                rebase_paragraph_runs(
                    &mut txn,
                    target,
                    paragraph_chunks(&snapshots[target.story_id.as_str()], &target.bounds),
                    style_id,
                    styles,
                    &mut inherited,
                );
            }
            if matches!(delta.other.get("numPr"), Some(None))
                && !delta.other.contains_key("pStyle")
                && let Some(num_pr) = numbering_off(previous.get("numPr"))
                && let Some(Any::String(style)) = previous.get("pStyle")
                && let Some(source) = self.source_metadata()
            {
                let original = previous.get("_originalFormatting");
                let styles = source.story_styles(&target.story_id);
                let before = inherited_indents(&styles, style, Some(&num_pr));
                let after = inherited_indents(&styles, style, None);
                let unchanged = |key: &str| {
                    previous.get(key) == before[key].as_ref()
                        && !direct_indent(original, key)
                        && !delta.other.contains_key(key)
                };
                let restore_first = delta.indent_first_line == Patch::Keep
                    && delta.hanging_indent == Patch::Keep
                    && unchanged("indentFirstLine")
                    && unchanged("hangingIndent");
                for (key, restored) in after {
                    let restore = match key {
                        INDENT_LEFT => delta.indent_left == Patch::Keep && unchanged(key),
                        "indentFirstLine" | "hangingIndent" => restore_first,
                        _ => false,
                    };
                    if restore && before[key] != restored {
                        set_or_remove(&mut txn, &target.map, key, restored);
                    }
                }
            }
            apply_para_delta(&mut txn, &target.map, delta);
            if delta.tabs != Patch::Keep {
                self.clear_style_tab_stops(&mut txn, target, &previous);
            }
            let current = paragraph_formatting(&target.map, &txn);
            if previous != current {
                identity::promote(self, &mut txn, &target.map);
            }
            if let Some(id) = revision_id.as_ref()
                && previous != current
            {
                append_paragraph_property_change(
                    &mut txn,
                    &target.map,
                    id,
                    &ctx.revision_author(),
                    previous,
                    current,
                );
                changed = true;
            }
        }
        Ok(Receipt {
            revision_ids: revision_id.filter(|_| changed).into_iter().collect(),
            ..Receipt::default()
        })
    }

    /// Adds a tab stop to the selected paragraphs, replacing any existing stop
    /// at the same position. Stops stay sorted by position.
    pub fn add_tab_stop(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        stop: &TabStop,
    ) -> OpResult<Receipt> {
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            let previous = paragraph_formatting(&target.map, &txn);
            let mut stops = read_tab_stops(&target.map, &txn);
            stops.retain(|existing| existing_pos(existing) != Some(stop.pos));
            stops.push(stop.to_any());
            sort_tab_stops(&mut stops);
            target
                .map
                .insert(&mut txn, TABS, Any::Array(Arc::from(stops)));
            sync_original_formatting(&mut txn, &target.map, &[TABS], &[]);
            self.clear_style_tab_stops(&mut txn, target, &previous);
        }
        Ok(Receipt::default())
    }

    /// Removes the tab stop at `pos` twips from the selected paragraphs,
    /// dropping the `tabs` attribute entirely once none are left.
    pub fn remove_tab_stop(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        pos: f64,
    ) -> OpResult<Receipt> {
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            let previous = paragraph_formatting(&target.map, &txn);
            let mut stops = read_tab_stops(&target.map, &txn);
            stops.retain(|existing| existing_pos(existing) != Some(pos));
            if stops.is_empty() {
                target.map.remove(&mut txn, TABS);
            } else {
                target
                    .map
                    .insert(&mut txn, TABS, Any::Array(Arc::from(stops)));
            }
            sync_original_formatting(&mut txn, &target.map, &[TABS], &[]);
            self.clear_style_tab_stops(&mut txn, target, &previous);
        }
        Ok(Receipt::default())
    }

    /// Saves each tab stop of the paragraph's style that `previous` had and the paragraph no
    /// longer has as cleared: without that entry the style brings the stop back.
    fn clear_style_tab_stops(
        &self,
        txn: &mut TransactionMut<'_>,
        target: &TargetPara,
        previous: &HashMap<String, Any>,
    ) {
        let Some(Out::Any(Any::Map(original))) = target.map.get(txn, "_originalFormatting") else {
            return;
        };
        let mut stops = read_tab_stops(&target.map, txn);
        let mut gone = tab_stop_positions(previous.get(TABS));
        if let Some(Any::Map(saved)) = previous.get("_originalFormatting") {
            gone.extend(tab_stop_positions(saved.get(TABS)));
        }
        gone.retain(|pos| !stops.iter().any(|stop| existing_pos(stop) == Some(*pos)));
        let Some(source) = self.source_metadata().filter(|_| !gone.is_empty()) else {
            return;
        };
        let styled = style_tab_stops(&source, txn, &target.story_id, &target.map);
        let mut cleared = tab_stop_positions(styled.as_ref());
        cleared.retain(|pos| gone.contains(pos));
        if cleared.is_empty() {
            return;
        }
        stops.extend(cleared.into_iter().map(|pos| {
            TabStop {
                pos,
                alignment: "clear".to_owned(),
                leader: None,
            }
            .to_any()
        }));
        sort_tab_stops(&mut stops);
        let mut original = (*original).clone();
        original.insert(TABS.to_owned(), Any::Array(Arc::from(stops)));
        target
            .map
            .insert(txn, "_originalFormatting", Any::Map(Arc::new(original)));
    }

    /// Increases `indentLeft` by `step` twips, defaulting to
    /// [`INDENT_STEP_TWIPS`].
    pub fn increase_indent(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        step: Option<f64>,
    ) -> OpResult<Receipt> {
        let step = step.unwrap_or(INDENT_STEP_TWIPS);
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            let current = number_prop(&target.map, &txn, INDENT_LEFT).unwrap_or(0.0);
            target
                .map
                .insert(&mut txn, INDENT_LEFT, Any::Number(current + step));
            sync_original_formatting(&mut txn, &target.map, &[INDENT_LEFT], &["indentLeftChars"]);
        }
        Ok(Receipt::default())
    }

    /// Decreases `indentLeft` by `step` twips, defaulting to
    /// [`INDENT_STEP_TWIPS`] and clamping at zero. Reaching zero removes the
    /// attribute, except on a paragraph with direct formatting, which keeps an
    /// explicit zero so a style or list indent does not return on save.
    pub fn decrease_indent(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        step: Option<f64>,
    ) -> OpResult<Receipt> {
        let step = step.unwrap_or(INDENT_STEP_TWIPS);
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            let current = number_prop(&target.map, &txn, INDENT_LEFT).unwrap_or(0.0);
            let next = (current - step).max(0.0);
            let direct = matches!(
                target.map.get(&txn, "_originalFormatting"),
                Some(Out::Any(Any::Map(_)))
            );
            if next > 0.0 || (direct && current != 0.0) {
                target.map.insert(&mut txn, INDENT_LEFT, Any::Number(next));
            } else if direct {
                continue;
            } else {
                target.map.remove(&mut txn, INDENT_LEFT);
            }
            sync_original_formatting(&mut txn, &target.map, &[INDENT_LEFT], &["indentLeftChars"]);
        }
        Ok(Receipt::default())
    }

    /// Sets (or clears) the paragraph-mark run defaults (`defaultTextFormatting`).
    pub fn set_paragraph_default_format(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        formatting: Option<&BTreeMap<String, Any>>,
    ) -> OpResult<Receipt> {
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            match formatting {
                Some(map) if !map.is_empty() => {
                    let value: HashMap<String, Any> =
                        map.iter().map(|(k, v)| (k.clone(), v.clone())).collect();
                    target
                        .map
                        .insert(&mut txn, DEFAULT_TEXT_FORMATTING, Any::Map(Arc::new(value)));
                }
                _ => {
                    target.map.remove(&mut txn, DEFAULT_TEXT_FORMATTING);
                }
            }
        }
        Ok(Receipt::default())
    }

    /// Applies a host-resolved paragraph style in ONE transaction: writes the
    /// style id, resets every [`STYLE_CONTROLLED_PARA_ATTRS`] entry to the
    /// projection's value or clears it, sweeps the [`STYLE_CONTROLLED_MARKS`]
    /// from the paragraph's text, and writes the style's run formats over it.
    ///
    /// Errors before any mutation when the style is not known, and when the
    /// projection's run marks include a protected attribute such as a
    /// hyperlink or a tracked-change stamp.
    pub fn apply_paragraph_style(
        &self,
        ctx: &EditCtx,
        selector: &ParaSelector,
        projection: &ResolvedStyleProjection,
    ) -> OpResult<Receipt> {
        if !projection.known {
            return Err(OpError::UnknownStyle(projection.style_id.clone()));
        }
        for key in projection.run_marks.keys() {
            if PROTECTED_ATTRS.contains(&key.as_str()) {
                return Err(OpError::InvalidFormatValue(format!(
                    "attribute {key:?} is not a formatting attribute"
                )));
            }
        }
        let mut txn = self.transact_for(ctx);
        let targets = self.paragraphs_to_change(&txn, selector)?;
        for target in &targets {
            target
                .map
                .insert(&mut txn, "pStyle", projection.style_id.as_str());
            apply_paragraph_attr_projection(&mut txn, &target.map, &projection.paragraph_attrs)?;
            let len = target.bounds.len();
            if len > 0 {
                let mut attrs: Attrs = STYLE_CONTROLLED_MARKS
                    .iter()
                    .map(|key| (Arc::from(*key), Any::Null))
                    .collect();
                for (key, value) in &projection.run_marks {
                    attrs.insert(Arc::from(key.as_str()), value.clone());
                }
                target
                    .story
                    .format(&mut txn, target.bounds.start, len, attrs);
            }
        }
        Ok(Receipt::default())
    }

    /// Restores unique paraIds and Word paragraph IDs after divergent replicas
    /// merged or a paragraph was copied: the first occurrence in document
    /// order keeps a duplicated paraId and a later one takes a key derived
    /// from its mark, and a duplicated Word paragraph ID stays with its owner
    /// while the others take fresh ones, identically on every replica.
    /// Applying an update or raw ops already runs this. Returns the
    /// `(old, new)` key pairs.
    pub fn dedupe_para_ids(&self, _now_iso: &str) -> OpResult<Vec<(ParagraphId, ParagraphId)>> {
        let renamed = self.repair_paragraph_identities();
        if !renamed.is_empty() {
            let txn = self.yrs_doc().transact();
            for (old, new) in &renamed {
                self.mark_provenance_key(&txn, old);
                self.mark_provenance_key(&txn, new);
            }
        }
        Ok(renamed)
    }
}

/// One complete paragraph for [`EditingDoc::insert_paragraph_records`].
pub(crate) struct ParagraphRecord {
    pub text: String,
    /// Replaces `text` when not empty: runs formatted over `run`.
    pub runs: Vec<crate::ops::text::OverlayRun>,
    /// Pilcrow properties other than the schema identity keys.
    pub properties: Vec<(String, Any)>,
    /// Formatting attributes for the paragraph's text.
    pub run: Vec<(String, Any)>,
}

/// The pilcrow and run changes that apply one resolved paragraph style.
pub(crate) struct StylePlan {
    pub para_id: String,
    pub pilcrow: u32,
    /// `None` removes the key.
    pub properties: Vec<(String, Option<Any>)>,
    /// `(start, len, attrs)` run reformats; a null value clears the attribute.
    pub formats: Vec<(u32, u32, Vec<(String, Any)>)>,
}

impl StylePlan {
    pub fn is_empty(&self) -> bool {
        self.properties.is_empty() && self.formats.is_empty()
    }
}

/// The `_originalFormatting` key of a style-resolved pilcrow key.
fn formatting_key(key: &str) -> &str {
    match key {
        DEFAULT_TEXT_FORMATTING => "runProperties",
        key => key,
    }
}

fn present(value: Option<&Any>) -> Option<&Any> {
    value.filter(|value| !matches!(value, Any::Null | Any::Undefined))
}

fn numbering_off(num_pr: Option<&Any>) -> Option<serde_json::Value> {
    let value = serde_json::to_value(num_pr?).ok()?;
    crate::list_definitions::is_numbering_off(&value).then_some(value)
}

fn inherited_indents(
    styles: &crate::seed::StyleResolver,
    style_id: &str,
    direct_num_pr: Option<&serde_json::Value>,
) -> BTreeMap<&'static str, Option<Any>> {
    let mut defaults = styles.paragraph_defaults(Some(style_id), direct_num_pr);
    let keys = [
        INDENT_LEFT,
        "indentRight",
        "indentFirstLine",
        "hangingIndent",
    ];
    keys.into_iter()
        .map(|key| {
            let value = defaults
                .remove(key)
                .and_then(|value| crate::seed::any_from_value(value).ok());
            (key, value)
        })
        .collect()
}

fn direct_indent(original: Option<&Any>, key: &str) -> bool {
    matches!(original, Some(Any::Map(original))
        if present(original.get(key)).is_some()
            || (key == "hangingIndent" && present(original.get("indentFirstLine")).is_some()))
}

fn rebase_style_attr(
    current: Option<&Any>,
    previous: Option<&Any>,
    next: Option<&Any>,
    direct: Option<&Any>,
) -> Option<Any> {
    if present(direct).is_some_and(|value| !matches!(value, Any::Map(_))) {
        return current.cloned();
    }
    let maps = [current, previous, next, direct].map(|value| match value {
        Some(Any::Map(value)) => Some(value),
        _ => None,
    });
    if maps.iter().any(Option::is_some) {
        let keys: BTreeSet<_> = maps.iter().flatten().flat_map(|map| map.keys()).collect();
        let merged: HashMap<_, _> = keys
            .into_iter()
            .filter_map(|key| {
                let [current, previous, next, direct] =
                    maps.map(|map| map.and_then(|map| present(map.get(key))));
                rebase_style_attr(current, previous, next, direct).map(|value| (key.clone(), value))
            })
            .collect();
        return (!merged.is_empty()).then(|| Any::Map(Arc::new(merged)));
    }
    if current == previous {
        next.cloned()
    } else {
        current.cloned()
    }
}

fn direct_run_attrs(formatting: &Any) -> BTreeMap<String, Any> {
    let mut attrs: BTreeMap<_, _> = crate::seed::mark_run_attrs(formatting)
        .into_iter()
        .collect();
    let Any::Map(formatting) = formatting else {
        return attrs;
    };
    for key in ["boldCs", "italicCs"] {
        if let Some(value @ Any::Bool(_)) = formatting.get(key) {
            attrs.insert(key.to_owned(), value.clone());
        }
    }
    for (property, mark) in [
        ("bold", "bold"),
        ("italic", "italic"),
        ("underline", "underline"),
        ("strike", "strike"),
        ("doubleStrike", "strike"),
        ("color", "textColor"),
        ("highlight", "highlight"),
        ("shading", "highlight"),
        ("allCaps", "allCaps"),
        ("smallCaps", "smallCaps"),
        ("emboss", "emboss"),
        ("imprint", "imprint"),
        ("shadow", "textShadow"),
        ("outline", "textOutline"),
        ("hidden", "hidden"),
        ("rtl", "rtl"),
        ("vertAlign", "superscript"),
        ("vertAlign", "subscript"),
    ] {
        if present(formatting.get(property)).is_some() {
            attrs.entry(mark.to_owned()).or_insert(Any::Bool(true));
        }
    }
    attrs
}

struct DirectRunFormatting {
    start: u32,
    end: u32,
    attrs: BTreeMap<String, Any>,
}

const EDITED_NUMBERED_PARAGRAPH: &str = "set_paragraph_style cannot preserve direct formatting after text edits; restyle this numbered paragraph before editing its text, or save and reopen first";
const MISSING_RUN_PROVENANCE: &str = "set_paragraph_style cannot verify direct run formatting; save and reopen this numbered paragraph before restyling";

fn original_run_formatting(
    chunks: &[Chunk],
    properties: &BTreeMap<String, Any>,
    retained: Option<&Any>,
    node_start: u32,
    pilcrow: u32,
) -> Result<Vec<DirectRunFormatting>, &'static str> {
    let Some(Any::Array(boundaries)) = properties.get("_originalRunBoundaries").or(retained) else {
        return Err(MISSING_RUN_PROVENANCE);
    };
    let mut source = String::new();
    let mut runs = Vec::new();
    let mut offset = node_start;
    for boundary in boundaries.iter() {
        let Any::Map(boundary) = boundary else {
            return Err(MISSING_RUN_PROVENANCE);
        };
        let Some(Any::String(text)) = boundary.get("storyText").or_else(|| boundary.get("text"))
        else {
            return Err(MISSING_RUN_PROVENANCE);
        };
        let start = offset;
        source.push_str(text);
        offset += text.encode_utf16().count() as u32;
        if start < offset {
            runs.push(DirectRunFormatting {
                start,
                end: offset,
                attrs: boundary
                    .get("formatting")
                    .map(direct_run_attrs)
                    .unwrap_or_default(),
            });
        }
    }
    let mut live = String::new();
    for chunk in chunks {
        if chunk.start < node_start || chunk.start >= pilcrow {
            continue;
        }
        match &chunk.kind {
            ChunkKind::Text(text) => live.push_str(text),
            _ => live.push('\u{fffc}'),
        }
    }
    if source != live {
        return Err(EDITED_NUMBERED_PARAGRAPH);
    }
    Ok(runs)
}

fn run_signature(attrs: &BTreeMap<String, Any>) -> BTreeMap<String, Any> {
    fn normalized(value: &Any) -> Option<Any> {
        match value {
            Any::Null | Any::Undefined => None,
            Any::Map(map) => Some(Any::Map(Arc::new(
                map.iter()
                    .filter_map(|(key, value)| normalized(value).map(|value| (key.clone(), value)))
                    .collect(),
            ))),
            _ => Some(value.clone()),
        }
    }
    attrs
        .iter()
        .filter(|(key, _)| {
            !PROTECTED_ATTRS.contains(&key.as_str())
                && !matches!(key.as_str(), "boldCs" | "italicCs")
        })
        .filter_map(|(key, value)| normalized(value).map(|value| (key.clone(), value)))
        .collect()
}

fn restyle_run_keys<'a>(
    keys: &[&'a str],
    previous: &'a BTreeMap<String, Any>,
    next: &'a BTreeMap<String, Any>,
    direct_numbering: bool,
) -> BTreeSet<&'a str> {
    keys.iter()
        .copied()
        .chain(previous.keys().map(String::as_str))
        .chain(next.keys().map(String::as_str))
        .chain(
            ["boldCs", "italicCs"]
                .into_iter()
                .filter(|_| direct_numbering),
        )
        .filter(|key| !PROTECTED_ATTRS.contains(key))
        .collect()
}

fn rebased_run_attr(
    key: &str,
    current: Option<&Any>,
    previous: Option<&Any>,
    next: Option<&Any>,
    direct: Option<&Any>,
) -> Option<Any> {
    let effective = if matches!(key, "boldCs" | "italicCs") {
        current.or(direct).or(previous)
    } else {
        current
    };
    rebase_style_attr(effective, previous, next, direct)
}

fn marks_key_live_cs(boundary: &HashMap<String, Any>) -> [Option<bool>; 2] {
    let mut expected = [None, None];
    let Some(Any::String(marks_key)) = boundary.get("marksKey") else {
        return expected;
    };
    for part in marks_key.split('|') {
        let Some((name, rest)) = part.split_once(':') else {
            continue;
        };
        let slot = match name {
            "boldCs" => &mut expected[0],
            "italicCs" => &mut expected[1],
            _ => continue,
        };
        *slot = serde_json::from_str::<serde_json::Value>(rest)
            .ok()
            .and_then(|value| value.get("value").and_then(serde_json::Value::as_bool));
    }
    expected
}

fn cs_matches(
    attrs: &BTreeMap<String, Any>,
    direct: &BTreeMap<String, Any>,
    previous: &BTreeMap<String, Any>,
    expected_live: [Option<bool>; 2],
) -> bool {
    [("boldCs", expected_live[0]), ("italicCs", expected_live[1])]
        .into_iter()
        .all(|(key, expected)| {
            let current = present(attrs.get(key));
            if let Some(flag) = expected {
                return current == Some(&Any::Bool(flag));
            }
            let Some(current) = current else {
                return true;
            };
            present(direct.get(key)).or_else(|| present(previous.get(key))) == Some(current)
        })
}

fn is_authored_paragraph<T: ReadTxn>(
    chunks: &[Chunk],
    txn: &T,
    para_id: &str,
    pilcrow: u32,
) -> bool {
    let Some(ChunkKind::Pilcrow(map)) = chunks
        .iter()
        .find(|chunk| chunk.start == pilcrow)
        .map(|chunk| &chunk.kind)
    else {
        return false;
    };
    if crate::map_string(map, txn, SOURCE_PARA_ID).is_some() {
        return false;
    }
    let Some(ooxml_id) = crate::map_string(map, txn, OOXML_PARA_ID) else {
        return false;
    };
    let Some(claims) = txn.get_map(PARAGRAPH_IDS) else {
        return false;
    };
    let key = format!("{ooxml_id}/{para_id}");
    let authored = ParagraphIdOrigin::Authored.as_str();
    matches!(
        claims.get(txn, key.as_str()),
        Some(Out::Any(Any::Map(claim)))
            if matches!(
                claim.get("origin"),
                Some(Any::String(origin)) if origin.as_ref() == authored
            )
    )
}

fn authored_content_unchanged<T: ReadTxn>(
    txn: &T,
    story: &TextRef,
    start: u32,
    pilcrow: u32,
) -> bool {
    let Some(mark) = story
        .sticky_index(txn, pilcrow, Assoc::After)
        .and_then(|index| index.id().copied())
    else {
        return false;
    };
    let Some(len) = pilcrow.checked_sub(start) else {
        return false;
    };
    let Some(first) = mark.clock.checked_sub(len) else {
        return false;
    };
    let snapshot = txn.snapshot();
    if snapshot.state_map.get(&mark.client) <= mark.clock
        || snapshot
            .delete_set
            .get(&mark.client)
            .is_some_and(|deleted| {
                deleted
                    .ranges()
                    .any(|range| range.start <= mark.clock && first < range.end)
            })
    {
        return false;
    }
    if !StickyIndex::from_id(ID::new(mark.client, first), Assoc::After)
        .get_offset(txn)
        .is_some_and(|offset| {
            offset.index == start
                && offset.branch.id() == AsRef::<yrs::branch::Branch>::as_ref(story).id()
        })
    {
        return false;
    }
    if len == 0 {
        return true;
    }
    let first_id = ID::new(mark.client, first);
    let last_id = ID::new(mark.client, mark.clock - 1);
    story
        .sticky_index(txn, start, Assoc::After)
        .and_then(|index| index.id().copied())
        == Some(first_id)
        && story
            .sticky_index(txn, pilcrow - 1, Assoc::After)
            .and_then(|index| index.id().copied())
            == Some(last_id)
}

fn aligned_run_formatting<T: ReadTxn>(
    chunks: &[Chunk],
    boundaries: Option<&Any>,
    source: &crate::seed::SourceMetadata,
    story: &str,
    previous_style: Option<&str>,
    node_start: u32,
    pilcrow: u32,
    txn: &T,
) -> Option<Result<Vec<DirectRunFormatting>, &'static str>> {
    let Any::Array(boundaries) = boundaries? else {
        return None;
    };
    let mut expected_text = String::new();
    let mut entries = Vec::new();
    let mut offset = node_start;
    for boundary in boundaries.iter() {
        let Any::Map(boundary) = boundary else {
            return None;
        };
        let Any::String(text) = boundary.get("storyText").or_else(|| boundary.get("text"))? else {
            return None;
        };
        let start = offset;
        expected_text.push_str(text);
        offset += text.encode_utf16().count() as u32;
        if start == offset {
            continue;
        }
        let formats_run = boundary.get("formatsRun") != Some(&Any::Bool(false));
        let formatting = boundary.get("formatting");
        let signature = if formats_run {
            let seeded: BTreeMap<_, _> = source
                .seeded_run_attrs(story, previous_style, formatting)
                .ok()?
                .into_iter()
                .collect();
            Some(run_signature(&seeded))
        } else {
            None
        };
        entries.push((
            DirectRunFormatting {
                start,
                end: offset,
                attrs: formatting.map(direct_run_attrs).unwrap_or_default(),
            },
            signature,
            marks_key_live_cs(boundary),
        ));
    }
    let mut live = String::new();
    for chunk in chunks {
        if chunk.start < node_start || chunk.start >= pilcrow {
            continue;
        }
        match &chunk.kind {
            ChunkKind::Text(text) => live.push_str(text),
            _ => live.push('\u{fffc}'),
        }
    }
    if expected_text != live {
        return None;
    }
    let mut inherited_cache: HashMap<Option<&str>, BTreeMap<String, Any>> = HashMap::new();
    let mut matches = true;
    for chunk in chunks {
        let formats_run = matches!(chunk.kind, ChunkKind::Text(_)) || is_note_reference(chunk, txn);
        if !formats_run || chunk.start < node_start || chunk.end() > pilcrow {
            continue;
        }
        let run_style = match chunk.attrs.get("runStyle") {
            Some(Any::Map(style)) => match style.get("styleId") {
                Some(Any::String(style)) => Some(style.as_ref()),
                _ => None,
            },
            _ => None,
        };
        let previous = inherited_cache.entry(run_style).or_insert_with(|| {
            crate::seed::payload(source.patch_inheritance(story, previous_style, run_style).1)
                .unwrap_or_default()
                .into_iter()
                .collect()
        });
        let signature = run_signature(&chunk.attrs);
        let first = entries.partition_point(|(run, _, _)| run.end <= chunk.start);
        let last = entries.partition_point(|(run, _, _)| run.start < chunk.end());
        if first == last {
            return None;
        }
        for (run, expected_sig, marks_key_cs) in &entries[first..last] {
            if ["boldCs", "italicCs"]
                .into_iter()
                .zip(marks_key_cs)
                .any(|(key, expected)| {
                    expected.is_some() && present(chunk.attrs.get(key)).is_none()
                })
            {
                return Some(Err(EDITED_NUMBERED_PARAGRAPH));
            }
            matches &= expected_sig.as_ref() == Some(&signature)
                && cs_matches(&chunk.attrs, &run.attrs, previous, *marks_key_cs);
        }
    }
    matches.then(|| Ok(entries.into_iter().map(|(run, _, _)| run).collect()))
}

fn verify_edited_run_marks<T: ReadTxn>(
    chunks: &[Chunk],
    boundaries: Option<&Any>,
    story: &TextRef,
    node_start: u32,
    pilcrow: u32,
    txn: &T,
) -> Result<(), &'static str> {
    let Some(Any::Array(boundaries)) = boundaries else {
        return Ok(());
    };
    let mut recorded = Vec::new();
    let mut len = 0;
    for boundary in boundaries.iter() {
        let Any::Map(boundary) = boundary else {
            return Err(MISSING_RUN_PROVENANCE);
        };
        let Some(Any::String(text)) = boundary.get("storyText").or_else(|| boundary.get("text"))
        else {
            return Err(MISSING_RUN_PROVENANCE);
        };
        let start = len;
        len += crate::ops::utf16_len(text);
        let expected = marks_key_live_cs(boundary);
        if start != len && expected.iter().any(Option::is_some) {
            recorded.push((start, text, expected));
        }
    }
    if recorded.is_empty() {
        return Ok(());
    }
    let mark = story
        .sticky_index(txn, pilcrow, Assoc::After)
        .and_then(|index| index.id().copied())
        .ok_or(EDITED_NUMBERED_PARAGRAPH)?;
    let first = mark
        .clock
        .checked_sub(len)
        .ok_or(EDITED_NUMBERED_PARAGRAPH)?;
    let snapshot = txn.snapshot();
    let mut deleted = snapshot
        .delete_set
        .get(&mark.client)
        .into_iter()
        .flat_map(|deleted| deleted.ranges())
        .peekable();
    let branch = AsRef::<yrs::branch::Branch>::as_ref(story).id();
    for (start, text, expected) in recorded {
        let mut clock = first + start;
        for ch in text.chars() {
            let id = ID::new(mark.client, clock);
            clock += ch.len_utf16() as u32;
            while deleted.next_if(|range| range.end <= id.clock).is_some() {}
            if deleted
                .peek()
                .is_some_and(|range| range.contains(&id.clock))
            {
                continue;
            }
            let live = StickyIndex::from_id(id, Assoc::After)
                .get_offset(txn)
                .filter(|live| {
                    live.branch.id() == branch
                        && (node_start..pilcrow).contains(&live.index)
                        && story
                            .sticky_index(txn, live.index, Assoc::After)
                            .and_then(|index| index.id().copied())
                            == Some(id)
                })
                .ok_or(EDITED_NUMBERED_PARAGRAPH)?;
            let index = chunks.partition_point(|chunk| chunk.end() <= live.index);
            let chunk = chunks.get(index).ok_or(EDITED_NUMBERED_PARAGRAPH)?;
            if !matches!(chunk.kind, ChunkKind::Text(_))
                || ["boldCs", "italicCs"]
                    .into_iter()
                    .zip(expected)
                    .any(|(key, flag)| {
                        flag.is_some_and(|flag| {
                            present(chunk.attrs.get(key)) != Some(&Any::Bool(flag))
                        })
                    })
            {
                return Err(EDITED_NUMBERED_PARAGRAPH);
            }
        }
    }
    Ok(())
}

fn edited_run_formatting<T: ReadTxn>(
    chunks: &[Chunk],
    boundaries: Option<&Any>,
    source: &crate::seed::SourceMetadata,
    story: &str,
    previous_style: Option<&str>,
    next_style: &str,
    keys: &[&str],
    node_start: u32,
    pilcrow: u32,
    txn: &T,
) -> Result<Vec<DirectRunFormatting>, &'static str> {
    let Some(Any::Array(boundaries)) = boundaries else {
        return Err(MISSING_RUN_PROVENANCE);
    };
    let mut originals = Vec::new();
    for boundary in boundaries.iter() {
        let Any::Map(boundary) = boundary else {
            return Err(MISSING_RUN_PROVENANCE);
        };
        if boundary.get("formatsRun") == Some(&Any::Bool(false)) {
            continue;
        }
        let formatting = boundary.get("formatting");
        let seeded = source
            .seeded_run_attrs(story, previous_style, formatting)
            .map_err(|_| MISSING_RUN_PROVENANCE)?
            .into_iter()
            .collect();
        originals.push((
            run_signature(&seeded),
            formatting.map(direct_run_attrs).unwrap_or_default(),
            marks_key_live_cs(boundary),
        ));
    }
    let mut runs = Vec::new();
    for chunk in chunks {
        let formats_run = matches!(chunk.kind, ChunkKind::Text(_)) || is_note_reference(chunk, txn);
        if !formats_run || chunk.start < node_start || chunk.end() > pilcrow {
            continue;
        }
        let run_style = match chunk.attrs.get("runStyle") {
            Some(Any::Map(style)) => match style.get("styleId") {
                Some(Any::String(style)) => Some(style.as_ref()),
                _ => None,
            },
            _ => None,
        };
        let inherited = |style| {
            crate::seed::payload(source.patch_inheritance(story, style, run_style).1)
                .unwrap_or_default()
                .into_iter()
                .collect::<BTreeMap<_, _>>()
        };
        let previous = inherited(previous_style);
        let next = inherited(Some(next_style));
        let signature = run_signature(&chunk.attrs);
        let mut matches = originals.iter().filter(|(attrs, direct, marks_key_cs)| {
            *attrs == signature && cs_matches(&chunk.attrs, direct, &previous, *marks_key_cs)
        });
        let Some((_, direct, _)) = matches.next() else {
            return Err(EDITED_NUMBERED_PARAGRAPH);
        };
        let keys = restyle_run_keys(keys, &previous, &next, true);
        for (_, candidate, _) in matches {
            if candidate == direct {
                continue;
            }
            for key in &keys {
                let old = present(previous.get(*key));
                let new = present(next.get(*key));
                if chunk.attr_active(crate::format::HYPERLINK)
                    && matches!(*key, "textColor" | "underline")
                {
                    continue;
                }
                let current = present(chunk.attrs.get(*key));
                if rebased_run_attr(key, current, old, new, direct.get(*key))
                    != rebased_run_attr(key, current, old, new, candidate.get(*key))
                {
                    return Err(EDITED_NUMBERED_PARAGRAPH);
                }
            }
        }
        runs.push(DirectRunFormatting {
            start: chunk.start,
            end: chunk.end(),
            attrs: direct.clone(),
        });
    }
    Ok(runs)
}

fn rebase_attrs(
    current: &BTreeMap<String, Any>,
    old: &BTreeMap<String, Any>,
    new: &BTreeMap<String, Any>,
) -> BTreeMap<String, Any> {
    old.keys()
        .chain(new.keys())
        .filter(|key| !PROTECTED_ATTRS.contains(&key.as_str()))
        .filter_map(|key| {
            let value = present(current.get(key));
            let next = present(new.get(key));
            (value == present(old.get(key)) && value != next)
                .then(|| (key.clone(), next.cloned().unwrap_or(Any::Null)))
        })
        .collect()
}

fn paragraph_chunks<'a>(chunks: &'a [Chunk], bounds: &ParaBounds) -> &'a [Chunk] {
    let start = chunks.partition_point(|chunk| chunk.end() <= bounds.start);
    let end = chunks.partition_point(|chunk| chunk.start <= bounds.pilcrow);
    &chunks[start..end]
}

struct RestyleInheritance {
    previous: BTreeMap<String, Any>,
    current: BTreeMap<String, Any>,
    previous_defaults: BTreeMap<String, Any>,
    current_defaults: BTreeMap<String, Any>,
}

type RestyleInheritanceCache =
    HashMap<(Option<String>, String, Option<String>), RestyleInheritance>;

fn restyle_inheritance<'a>(
    cache: &'a mut RestyleInheritanceCache,
    styles: &crate::seed::StyleResolver,
    previous_style: Option<&str>,
    current_style: &str,
    run_style: Option<&str>,
) -> &'a RestyleInheritance {
    cache
        .entry((
            previous_style.map(str::to_owned),
            current_style.to_owned(),
            run_style.map(str::to_owned),
        ))
        .or_insert_with(|| {
            let inherited = |paragraph_style| {
                crate::seed::payload(styles.run_attrs(paragraph_style, run_style))
                    .unwrap_or_default()
                    .into_iter()
                    .collect()
            };
            RestyleInheritance {
                previous: inherited(previous_style),
                current: inherited(Some(current_style)),
                previous_defaults: styles.default_run_attrs(previous_style, run_style),
                current_defaults: styles.default_run_attrs(Some(current_style), run_style),
            }
        })
}

/// Text, and the inline atoms seeded with their run's resolved marks.
fn carries_run_formatting<T: ReadTxn>(chunk: &Chunk, txn: &T) -> bool {
    match &chunk.kind {
        ChunkKind::Text(_) => true,
        ChunkKind::Embed(Some(map)) => match crate::map_string(map, txn, KIND_KEY).as_deref() {
            Some("noteRef" | "break") => true,
            Some("field") => crate::map_string(map, txn, "modelKind").as_deref() == Some("field"),
            _ => false,
        },
        _ => false,
    }
}

fn field_run_formatting<T: ReadTxn>(chunk: &Chunk, txn: &T) -> Option<BTreeMap<String, Any>> {
    let ChunkKind::Embed(Some(map)) = &chunk.kind else {
        return None;
    };
    if crate::map_string(map, txn, KIND_KEY).as_deref() != Some("field")
        || crate::map_string(map, txn, "modelKind").as_deref() != Some("field")
    {
        return None;
    }
    let data = crate::map_string(map, txn, "fieldData")?;
    let field: serde_json::Value = serde_json::from_str(&data).ok()?;
    if !matches!(
        field.get("type").and_then(serde_json::Value::as_str),
        Some("simpleField" | "complexField")
    ) {
        return None;
    }
    let formatting = crate::seed::field_result_formatting(&field)
        .cloned()
        .map(crate::seed::any_from_value)
        .transpose()
        .ok()?;
    Some(
        formatting
            .as_ref()
            .map(direct_run_attrs)
            .unwrap_or_default(),
    )
}

/// The direct formatting of a field's result, for a chunk that is a field.
fn recorded_field_formatting<T: ReadTxn>(chunk: &Chunk, txn: &T) -> Option<Option<Any>> {
    field_run_formatting(chunk, txn)?;
    let ChunkKind::Embed(Some(map)) = &chunk.kind else {
        return None;
    };
    let field: serde_json::Value =
        serde_json::from_str(&crate::map_string(map, txn, "fieldData")?).ok()?;
    Some(
        crate::seed::field_result_formatting(&field)
            .and_then(|formatting| crate::seed::any_from_value(formatting.clone()).ok()),
    )
}

fn is_note_reference<T: ReadTxn>(chunk: &Chunk, txn: &T) -> bool {
    matches!(&chunk.kind, ChunkKind::Embed(Some(map))
        if crate::map_string(map, txn, KIND_KEY).as_deref() == Some("noteRef"))
}

fn rebase_paragraph_runs(
    txn: &mut TransactionMut<'_>,
    target: &TargetPara,
    chunks: &[Chunk],
    style_id: &str,
    styles: &crate::seed::StyleResolver,
    cache: &mut RestyleInheritanceCache,
) {
    let old_style = crate::map_string(&target.map, txn, "pStyle");
    for chunk in chunks {
        if !carries_run_formatting(chunk, &*txn) {
            continue;
        }
        let run_style = match chunk.attrs.get("runStyle") {
            Some(Any::Map(value)) => match value.get("styleId") {
                Some(Any::String(value)) => Some(value.as_ref()),
                _ => None,
            },
            _ => None,
        };
        let inherited =
            restyle_inheritance(cache, styles, old_style.as_deref(), style_id, run_style);
        let changes = rebase_attrs(&chunk.attrs, &inherited.previous, &inherited.current);
        if !changes.is_empty() {
            let start = chunk.start.max(target.bounds.start);
            let end = chunk.end().min(target.bounds.pilcrow);
            target.story.format(
                txn,
                start,
                end - start,
                changes
                    .into_iter()
                    .map(|(key, value)| (Arc::from(key), value))
                    .collect(),
            );
        }
    }
    let mut defaults: BTreeMap<String, Any> = match target.map.get(txn, DEFAULT_TEXT_FORMATTING) {
        Some(Out::Any(Any::Map(value))) => value
            .iter()
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect(),
        _ => BTreeMap::new(),
    };
    let run_style = match defaults.get("styleId") {
        Some(Any::String(value)) => Some(value.as_ref()),
        _ => None,
    };
    let inherited = restyle_inheritance(cache, styles, old_style.as_deref(), style_id, run_style);
    let changes = rebase_attrs(
        &defaults,
        &inherited.previous_defaults,
        &inherited.current_defaults,
    );
    if changes.is_empty() {
        if defaults.is_empty() {
            target.map.remove(txn, DEFAULT_TEXT_FORMATTING);
        }
        return;
    }
    for (key, value) in changes {
        if value == Any::Null {
            defaults.remove(&key);
        } else {
            defaults.insert(key, value);
        }
    }
    if defaults.is_empty() {
        target.map.remove(txn, DEFAULT_TEXT_FORMATTING);
    } else {
        target.map.insert(
            txn,
            DEFAULT_TEXT_FORMATTING,
            Any::Map(Arc::new(defaults.into_iter().collect())),
        );
    }
}

/// The pilcrow keys that number a paragraph.
const LIST_KEYS: [&str; 17] = [
    "numPr",
    "numPrFromStyle",
    crate::LIST_DEF,
    crate::list_definitions::LIST_LEVEL_INDENTS,
    "listNumFmt",
    "listIsBullet",
    "listMarker",
    "listMarkerHidden",
    "listMarkerBold",
    "listMarkerItalic",
    "listMarkerColor",
    "listLevelNumFmts",
    "listAbstractNumId",
    "listStartOverride",
    "listMarkerFontFamily",
    "listMarkerFontSize",
    "listMarkerSuffix",
];

/// Plans applying `style` to one paragraph: every style-resolved pilcrow key takes the style's
/// value or clears, the source direct formatting drops those keys, the controlled run marks take
/// the style's values, and other run marks that matched the previous style follow the new one.
pub(crate) fn plan_paragraph_style<T: ReadTxn>(
    chunks: &[crate::ops::Chunk],
    para_id: &str,
    pilcrow: u32,
    node_start: u32,
    properties: &BTreeMap<String, Any>,
    previous: &crate::seed::StyledParagraph,
    next: &crate::seed::StyledParagraph,
    style_id: &str,
    source: &crate::seed::SourceMetadata,
    story_id: &str,
    story: &TextRef,
    txn: &T,
) -> Result<StylePlan, &'static str> {
    let target: HashMap<&str, &Any> = next
        .properties
        .iter()
        .map(|(key, value)| (key.as_str(), value))
        .collect();
    let direct_numbering = present(properties.get("numPr")).is_some_and(|_| {
        match properties.get("_originalFormatting") {
            Some(Any::Map(original)) => {
                present(original.get("numPr")).is_some()
                    && present(original.get("numPrFromStyle")) != present(original.get("numPr"))
            }
            _ => present(properties.get("numPrFromStyle"))
                .is_none_or(|style| Some(style) != present(properties.get("numPr"))),
        }
    });
    let direct_numbering = direct_numbering
        || matches!(
            crate::resolve_list_identity(properties),
            Some(crate::ListIdentity::Created { .. })
        );
    let retained_num_pr = properties.get("numPr").filter(|_| direct_numbering);
    let indents = if let Some(num_pr) = numbering_off(retained_num_pr) {
        let styles = source.story_styles(story_id);
        inherited_indents(&styles, style_id, Some(&num_pr))
    } else {
        BTreeMap::new()
    };
    let clears_numbering =
        present(properties.get("numPr")).is_some() && !target.contains_key("numPr");
    let mut changes = Vec::new();
    for key in crate::seed::style_resolved_keys() {
        if direct_numbering && key == DEFAULT_TEXT_FORMATTING {
            let direct = match properties.get("_originalFormatting") {
                Some(Any::Map(original)) => present(original.get("runProperties")),
                _ => None,
            };
            let current = present(properties.get(key));
            let previous = previous
                .properties
                .iter()
                .find_map(|(name, value)| (name == key).then_some(value));
            let wanted = rebase_style_attr(
                current,
                present(previous),
                present(target.get(key).copied()),
                direct,
            );
            if wanted.as_ref() != current {
                changes.push((key.to_owned(), wanted));
            }
            continue;
        }
        let wanted = if let Some(indent) = indents.get(key) {
            if direct_indent(properties.get("_originalFormatting"), key) {
                continue;
            }
            indent.as_ref()
        } else {
            if direct_numbering
                && matches!(properties.get("_originalFormatting"), Some(Any::Map(original))
                    if present(original.get(formatting_key(key))).is_some())
            {
                continue;
            }
            present(target.get(key).copied())
        };
        if wanted != present(properties.get(key)) {
            changes.push((key.to_owned(), wanted.cloned()));
        }
    }
    if !direct_numbering {
        if clears_numbering {
            for key in LIST_KEYS {
                if present(properties.get(key)).is_some() {
                    changes.push((key.to_owned(), None));
                }
            }
        }
    }
    if present(properties.get("pStyle")) != Some(&Any::from(style_id)) {
        changes.push(("pStyle".to_owned(), Some(Any::from(style_id))));
    }
    let original = match properties.get("_originalFormatting") {
        Some(Any::Map(original)) => Some(original),
        _ => None,
    };
    let mut direct = original.map_or_else(HashMap::new, |original| (**original).clone());
    if !direct_numbering {
        for key in crate::seed::style_resolved_keys() {
            direct.remove(formatting_key(key));
        }
        if clears_numbering {
            direct.remove("numPr");
            direct.remove("numPrFromStyle");
        }
    }
    direct.insert("styleId".to_owned(), Any::from(style_id));
    if original.is_none_or(|original| direct != **original) {
        changes.push((
            "_originalFormatting".to_owned(),
            Some(Any::Map(Arc::new(direct))),
        ));
    }
    let old_run: HashMap<&str, &Any> = previous
        .run
        .iter()
        .map(|(key, value)| (key.as_str(), value))
        .collect();
    let new_run: HashMap<&str, &Any> = next
        .run
        .iter()
        .map(|(key, value)| (key.as_str(), value))
        .collect();
    let mut keys: Vec<&str> = STYLE_CONTROLLED_MARKS
        .iter()
        .copied()
        .chain(old_run.keys().copied())
        .chain(new_run.keys().copied())
        .filter(|key| !PROTECTED_ATTRS.contains(key))
        .collect();
    keys.sort_unstable();
    keys.dedup();
    let retained = direct_numbering
        .then(|| source.restyle_run_boundaries(story_id, para_id))
        .flatten();
    let previous_style = match properties.get("pStyle") {
        Some(Any::String(style)) => Some(style.as_ref()),
        _ => None,
    };
    let authored = !source.is_seeded_paragraph(txn, story, story_id, pilcrow)
        && is_authored_paragraph(chunks, txn, para_id, pilcrow);
    let direct_runs = if direct_numbering {
        let boundaries = properties
            .get("_originalRunBoundaries")
            .or(retained.as_ref());
        Some(
            if source.paragraph_content_unchanged(txn, story, story_id, node_start, pilcrow) {
                original_run_formatting(chunks, properties, retained.as_ref(), node_start, pilcrow)?
            } else {
                let aligned = if authored
                    && properties.contains_key("_originalRunBoundaries")
                    && authored_content_unchanged(txn, story, node_start, pilcrow)
                {
                    aligned_run_formatting(
                        chunks,
                        boundaries,
                        source,
                        story_id,
                        previous_style,
                        node_start,
                        pilcrow,
                        txn,
                    )
                    .transpose()?
                } else {
                    None
                };
                match aligned {
                    Some(runs) => runs,
                    None => {
                        if authored {
                            verify_edited_run_marks(
                                chunks, boundaries, story, node_start, pilcrow, txn,
                            )?;
                        }
                        edited_run_formatting(
                            chunks,
                            boundaries,
                            source,
                            story_id,
                            previous_style,
                            style_id,
                            &keys,
                            node_start,
                            pilcrow,
                            txn,
                        )?
                    }
                }
            },
        )
    } else {
        None
    };
    let mut inheritance = HashMap::new();
    let mut formats = Vec::new();
    for chunk in chunks {
        if chunk.start < node_start || chunk.end() > pilcrow {
            continue;
        }
        let text = chunk.is_run_text(txn);
        let field_formatting = (direct_numbering || !text)
            .then(|| field_run_formatting(chunk, txn))
            .flatten();
        let formats_run = text
            || field_formatting.is_some()
            || (direct_numbering && is_note_reference(chunk, txn));
        if !formats_run {
            continue;
        }
        let linked = chunk.attr_active(crate::format::HYPERLINK);
        let run_style = match chunk
            .attrs
            .get("runStyle")
            .filter(|_| field_formatting.is_none())
        {
            Some(Any::Map(style)) => match style.get("styleId") {
                Some(Any::String(style)) => Some(style.as_ref()),
                _ => None,
            },
            _ => None,
        };
        let (old_inherited, new_inherited) = inheritance.entry(run_style).or_insert_with(|| {
            let attrs = |style| {
                crate::seed::payload(source.patch_inheritance(story_id, style, run_style).1)
                    .unwrap_or_default()
                    .into_iter()
                    .collect::<BTreeMap<_, _>>()
            };
            (attrs(previous_style), attrs(Some(style_id)))
        });
        let run_keys = restyle_run_keys(&keys, old_inherited, new_inherited, direct_numbering);
        let run_keys: Vec<_> = run_keys
            .into_iter()
            .filter(|key| field_formatting.is_none() || !matches!(*key, "boldCs" | "italicCs"))
            .collect();
        let ranges: Vec<_> = match (&field_formatting, &direct_runs) {
            (Some(direct), _) => vec![(chunk.start, chunk.end(), Some(direct))],
            (None, Some(runs)) => {
                let start = runs.partition_point(|run| run.end <= chunk.start);
                let end = runs.partition_point(|run| run.start < chunk.end());
                runs[start..end]
                    .iter()
                    .map(|run| {
                        (
                            chunk.start.max(run.start),
                            chunk.end().min(run.end),
                            Some(&run.attrs),
                        )
                    })
                    .collect()
            }
            (None, None) => vec![(chunk.start, chunk.end(), None)],
        };
        for (start, end, direct) in ranges {
            let mut attrs = Vec::new();
            for key in &run_keys {
                if linked && matches!(*key, "textColor" | "underline") {
                    continue;
                }
                let current = present(chunk.attrs.get(*key));
                let wanted = if direct_numbering || field_formatting.is_some() {
                    rebased_run_attr(
                        key,
                        current,
                        present(old_inherited.get(*key)),
                        present(new_inherited.get(*key)),
                        direct.and_then(|direct| direct.get(*key)),
                    )
                } else {
                    let follows_style = STYLE_CONTROLLED_MARKS.contains(key)
                        || current == present(old_run.get(key).copied());
                    if follows_style {
                        present(new_run.get(key).copied()).cloned()
                    } else {
                        current.cloned()
                    }
                };
                if wanted.as_ref() != current {
                    attrs.push(((*key).to_owned(), wanted.unwrap_or(Any::Null)));
                }
            }
            if !attrs.is_empty() {
                formats.push((start, end - start, attrs));
            }
        }
    }
    Ok(StylePlan {
        para_id: para_id.to_owned(),
        pilcrow,
        properties: changes,
        formats,
    })
}

impl EditingDoc {
    /// Inserts complete paragraph records at story index `at` in one transaction and returns
    /// their session keys. Each is authored: allocated a key and a claimed Word paragraph ID. An
    /// insertion at or after the final paragraph mark authors into an editor-only final
    /// paragraph, as a split there does. Existing paragraphs keep their identity and properties.
    pub(crate) fn insert_paragraph_records(
        &self,
        story_id: &str,
        at: u32,
        records: &[ParagraphRecord],
    ) -> OpResult<Vec<ParagraphId>> {
        let mut txn = self.transact_for(&EditCtx::local(String::new(), String::new()));
        let story = story_ref(&txn, story_id)?;
        check_position(&story, &txn, at)?;
        if !records.is_empty()
            && let Some(bounds) = crate::op::para_bounds(&story, &txn)
                .into_iter()
                .find(|bounds| {
                    bounds.start < at
                        && at <= bounds.pilcrow
                        && crate::ops::past_leading_blocks(&story, &txn, bounds.start) < at
                })
        {
            self.mark_provenance_key(&txn, &bounds.para_id);
        }
        if at + 1 >= story.len(&txn) {
            identity::promote_story(self, &mut txn, story_id);
        }
        if records.is_empty() {
            return Ok(Vec::new());
        }
        let mut allocator = IdAllocator::new(self, &txn);
        let mut deltas: Vec<Delta<In>> = Vec::new();
        if at > 0 {
            deltas.push(Delta::Retain(at, None));
        }
        let mut index = at;
        let mut pilcrow_indices = Vec::with_capacity(records.len());
        let mut formats: Vec<(u32, u32, Attrs)> = Vec::new();
        for record in records {
            let plain = [crate::ops::text::RunSlice::plain(&record.text)];
            let runs: Vec<_> = if record.runs.is_empty() {
                plain.to_vec()
            } else {
                record.runs.iter().map(|run| run.slice()).collect()
            };
            let mut full_text = String::new();
            for run in runs.iter().filter(|run| !run.text.is_empty()) {
                let len = crate::ops::utf16_len(run.text);
                let mut attrs: Attrs = crate::ops::text::overlaid(&record.run, *run)
                    .into_iter()
                    .filter(|(key, _)| !PROTECTED_ATTRS.contains(&key.as_str()))
                    .map(|(key, value)| (Arc::from(key.as_str()), value))
                    .collect();
                attrs.extend(insertion_attrs(None, None));
                formats.push((index, len, attrs));
                full_text.push_str(run.text);
                index += len;
            }
            if !full_text.is_empty() {
                deltas.push(Delta::Inserted(
                    In::Any(Any::String(Arc::from(full_text))),
                    None,
                ));
            }
            deltas.push(Delta::Inserted(In::Map(MapPrelim::default()), None));
            pilcrow_indices.push(index);
            formats.push((index, 1, insertion_attrs(None, None)));
            index += 1;
        }
        story.apply_delta(&mut txn, deltas);
        let mut pilcrows = Vec::with_capacity(records.len());
        let mut next = 0;
        let mut offset = 0;
        for diff in story.diff(&txn, YChange::identity) {
            let len = crate::out_len(&diff.insert);
            if next < pilcrow_indices.len() && offset == pilcrow_indices[next] {
                let Out::YMap(map) = diff.insert else {
                    return Err(OpError::ExpectedPilcrow {
                        story: story_id.to_owned(),
                        index: offset,
                    });
                };
                pilcrows.push(map);
                next += 1;
            }
            offset += len;
        }
        if pilcrows.len() != records.len() {
            return Err(OpError::ExpectedPilcrow {
                story: story_id.to_owned(),
                index: pilcrow_indices[pilcrows.len()],
            });
        }
        let mut ids = Vec::with_capacity(records.len());
        for (pilcrow, record) in pilcrows.into_iter().zip(records) {
            let para_id = allocator.session_key(self, &txn);
            pilcrow.insert(&mut txn, KIND_KEY, crate::PILCROW_KIND);
            pilcrow.insert(&mut txn, PARA_ID, para_id.as_str());
            for (key, value) in &record.properties {
                if !crate::is_identity_key(key) {
                    pilcrow.insert(&mut txn, key.clone(), value.clone());
                }
            }
            allocator.bind(&mut txn, &pilcrow, &para_id, ParagraphIdOrigin::Authored);
            ids.push(para_id);
        }
        for (start, len, attrs) in formats {
            story.format(&mut txn, start, len, attrs);
        }
        Ok(ids)
    }

    /// Removes the complete paragraph records in `[start, end)` without transferring any
    /// property or identity to a neighbour.
    pub(crate) fn remove_paragraph_records(
        &self,
        story_id: &str,
        start: u32,
        end: u32,
    ) -> OpResult<()> {
        let mut txn = self.transact_for(&EditCtx::local(String::new(), String::new()));
        let story = story_ref(&txn, story_id)?;
        check_position(&story, &txn, end)?;
        let len = end
            .checked_sub(start)
            .ok_or(OpError::InvalidRange { start, end })?;
        if len > 0 {
            self.mark_provenance_range(&txn, &story, start, end - 1);
            story.remove_range(&mut txn, start, len);
        }
        Ok(())
    }

    /// Applies a [`StylePlan`] computed against this state in one transaction.
    pub(crate) fn apply_style_plan(&self, story_id: &str, plan: &StylePlan) -> OpResult<()> {
        let mut txn = self.transact_for(&EditCtx::local(String::new(), String::new()));
        let story = story_ref(&txn, story_id)?;
        let map = crate::pilcrows(&story, &txn)
            .into_iter()
            .find_map(|(index, map)| (index == plan.pilcrow).then_some(map))
            .ok_or(OpError::ExpectedPilcrow {
                story: story_id.to_owned(),
                index: plan.pilcrow,
            })?;
        if crate::map_string(&map, &txn, PARA_ID).as_deref() != Some(plan.para_id.as_str()) {
            return Err(OpError::UnknownPara(plan.para_id.clone()));
        }
        for (key, value) in &plan.properties {
            set_or_remove(&mut txn, &map, key, value.clone());
        }
        for (start, len, attrs) in &plan.formats {
            let attrs: Attrs = attrs
                .iter()
                .map(|(key, value)| (Arc::from(key.as_str()), value.clone()))
                .collect();
            story.format(&mut txn, *start, *len, attrs);
        }
        Ok(())
    }
}

fn paragraph_revision_id<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
    key: &str,
    author: &str,
) -> Option<String> {
    let Some(Out::Any(Any::Map(revision))) = map.get(txn, key) else {
        return None;
    };
    if !matches!(revision.get("author"), Some(Any::String(value)) if value.as_ref() == author) {
        return None;
    }
    match revision.get("id").or_else(|| revision.get("revisionId")) {
        Some(Any::String(id)) => Some(id.to_string()),
        Some(Any::Number(id)) if id.is_finite() => Some(id.to_string()),
        Some(Any::BigInt(id)) => Some(id.to_string()),
        _ => None,
    }
}

fn apply_para_delta(txn: &mut TransactionMut<'_>, map: &MapRef, delta: &ParaAttrDelta) {
    fn apply<T, F: Fn(&T) -> Any>(
        txn: &mut TransactionMut<'_>,
        map: &MapRef,
        key: &str,
        patch: &Patch<T>,
        lower: F,
    ) {
        match patch {
            Patch::Keep => {}
            Patch::Clear => {
                map.remove(txn, key);
            }
            Patch::Set(value) => {
                map.insert(txn, key.to_owned(), lower(value));
            }
        }
    }
    apply(txn, map, "alignment", &delta.alignment, |v| {
        Any::from(v.as_str())
    });
    apply(txn, map, "lineSpacing", &delta.line_spacing, |v| {
        Any::Number(*v)
    });
    apply(txn, map, "lineSpacingRule", &delta.line_spacing_rule, |v| {
        Any::from(v.as_str())
    });
    apply(txn, map, "spaceBefore", &delta.space_before, |v| {
        Any::Number(*v)
    });
    apply(txn, map, "spaceAfter", &delta.space_after, |v| {
        Any::Number(*v)
    });
    for (patch, key, lines_key, auto_key) in [
        (
            &delta.space_before,
            "spaceBefore",
            "spaceBeforeLines",
            "beforeAutospacing",
        ),
        (
            &delta.space_after,
            "spaceAfter",
            "spaceAfterLines",
            "afterAutospacing",
        ),
    ] {
        match patch {
            Patch::Keep => continue,
            Patch::Clear => {
                map.remove(txn, lines_key);
                map.remove(txn, auto_key);
            }
            Patch::Set(_) => {
                map.insert(txn, lines_key, Any::Number(0.0));
                map.insert(txn, auto_key, Any::Bool(false));
            }
        }
        sync_original_formatting(txn, map, &[key, lines_key, auto_key], &[]);
    }
    apply(txn, map, INDENT_LEFT, &delta.indent_left, |v| {
        Any::Number(*v)
    });
    apply(txn, map, "indentRight", &delta.indent_right, |v| {
        Any::Number(*v)
    });
    apply(txn, map, "indentFirstLine", &delta.indent_first_line, |v| {
        Any::Number(*v)
    });
    apply(txn, map, "hangingIndent", &delta.hanging_indent, |v| {
        Any::Number(*v)
    });
    if delta.line_spacing != Patch::Keep || delta.line_spacing_rule != Patch::Keep {
        sync_original_formatting(txn, map, &["lineSpacing", "lineSpacingRule"], &[]);
    }
    if delta.indent_left != Patch::Keep {
        sync_original_formatting(txn, map, &[INDENT_LEFT], &["indentLeftChars"]);
    }
    if delta.indent_right != Patch::Keep {
        sync_original_formatting(txn, map, &["indentRight"], &["indentRightChars"]);
    }
    if delta.indent_first_line == Patch::Clear {
        sync_original_formatting(
            txn,
            map,
            &[],
            &[
                "indentFirstLine",
                "indentFirstLineChars",
                "hangingIndent",
                "hangingIndentChars",
            ],
        );
    }
    apply(txn, map, "bidi", &delta.bidi, |v| Any::Bool(*v));
    let stops = map.get(txn, TABS);
    apply(txn, map, TABS, &delta.tabs, |stops| {
        Any::Array(Arc::from(
            stops.iter().map(TabStop::to_any).collect::<Vec<_>>(),
        ))
    });
    if map.get(txn, TABS) != stops {
        sync_original_formatting(txn, map, &[TABS], &[]);
    }
    apply(
        txn,
        map,
        DEFAULT_TEXT_FORMATTING,
        &delta.default_text_formatting,
        |dtf| {
            let value: HashMap<String, Any> =
                dtf.iter().map(|(k, v)| (k.clone(), v.clone())).collect();
            Any::Map(Arc::new(value))
        },
    );
    let flag = crate::list_definitions::LIST_LEVEL_INDENTS;
    let named = crate::list_definitions::LIST_REFERENCE_KEYS
        .iter()
        .any(|key| delta.other.contains_key(*key));
    let before = (named && !delta.other.contains_key(flag)).then(|| list_keys(txn, map));
    for (key, value) in &delta.other {
        set_or_remove(txn, map, key, value.clone());
    }
    let moved = before
        .is_some_and(|before| !crate::list_definitions::same_list(&before, &list_keys(txn, map)));
    if moved {
        set_or_remove(txn, map, flag, None);
    }
}

/// The attributes of the pilcrow `map` that name its list.
fn list_keys(txn: &TransactionMut<'_>, map: &MapRef) -> BTreeMap<String, Any> {
    crate::list_definitions::LIST_REFERENCE_KEYS
        .into_iter()
        .filter_map(|key| match map.get(txn, key) {
            Some(Out::Any(value)) => Some((key.to_owned(), value)),
            _ => None,
        })
        .collect()
}

/// Mirrors the current values of `keys` into the pilcrow's `_originalFormatting`, the direct
/// formatting a save writes, and drops `dropped` from it.
pub(super) fn sync_original_formatting(
    txn: &mut TransactionMut<'_>,
    map: &MapRef,
    keys: &[&str],
    dropped: &[&str],
) {
    let Some(Out::Any(Any::Map(original))) = map.get(txn, "_originalFormatting") else {
        return;
    };
    let mut original = (*original).clone();
    for key in keys {
        match map.get(txn, key) {
            Some(Out::Any(value)) if value != Any::Null => {
                original.insert((*key).to_owned(), value);
            }
            _ => {
                original.remove(*key);
            }
        }
    }
    for key in dropped {
        original.remove(*key);
    }
    map.insert(txn, "_originalFormatting", Any::Map(Arc::new(original)));
}

pub(super) fn paragraph_formatting<T: ReadTxn>(map: &MapRef, txn: &T) -> HashMap<String, Any> {
    map.iter(txn)
        .filter_map(|(key, value)| {
            if crate::is_identity_key(key) || matches!(key.as_ref(), PPR_INS | PPR_DEL | PPR_CHANGE)
            {
                return None;
            }
            match value {
                Out::Any(value) if value != Any::Null => Some((key.to_string(), value)),
                _ => None,
            }
        })
        .collect()
}

/// Appends one `paragraphPropertyChange` record to the pilcrow's `pPrChange`
/// array, holding the revision info plus the complete property maps from
/// before and after — what rejection needs to rewind the paragraph.
fn append_paragraph_property_change(
    txn: &mut TransactionMut<'_>,
    map: &MapRef,
    revision_id: &str,
    author: &crate::Author,
    previous: HashMap<String, Any>,
    current: HashMap<String, Any>,
) {
    let mut changes = match map.get(txn, PPR_CHANGE) {
        Some(Out::Any(Any::Array(changes))) => changes.to_vec(),
        _ => Vec::new(),
    };
    let info = revision_value(revision_id, author);
    changes.push(Any::Map(Arc::new(HashMap::from([
        ("type".to_owned(), Any::from("paragraphPropertyChange")),
        ("info".to_owned(), info),
        (
            "previousFormatting".to_owned(),
            Any::Map(Arc::new(previous)),
        ),
        ("currentFormatting".to_owned(), Any::Map(Arc::new(current))),
    ]))));
    map.insert(txn, PPR_CHANGE, Any::Array(Arc::from(changes)));
}

fn read_tab_stops<T: ReadTxn>(map: &MapRef, txn: &T) -> Vec<Any> {
    match map.get(txn, TABS) {
        Some(Out::Any(Any::Array(stops))) => stops
            .iter()
            .map(|stop| {
                let Any::Map(values) = stop else {
                    return stop.clone();
                };
                let mut values = values.as_ref().clone();
                for (legacy, canonical) in [("pos", "position"), ("val", "alignment")] {
                    if let Some(value) = values.remove(legacy) {
                        values.entry(canonical.to_owned()).or_insert(value);
                    }
                }
                Any::Map(Arc::new(values))
            })
            .collect(),
        _ => Vec::new(),
    }
}

/// The tab stops the paragraph has from its style and the document defaults.
fn style_tab_stops<T: ReadTxn>(
    source: &crate::seed::SourceMetadata,
    txn: &T,
    story_id: &str,
    map: &MapRef,
) -> Option<Any> {
    let style = match map.get(txn, "pStyle") {
        Some(Out::Any(Any::String(style))) => Some(style),
        _ => None,
    };
    source
        .story_styles(story_id)
        .paragraph_defaults(style.as_deref(), None)
        .remove(TABS)
        .and_then(|tabs| crate::seed::any_from_value(tabs).ok())
}

/// Lays the direct tab stops of the pilcrow over those of its style.
pub(super) fn inherit_tab_stops(
    source: &crate::seed::SourceMetadata,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    map: &MapRef,
) {
    let Some(Any::Array(styled)) = style_tab_stops(source, txn, story_id, map) else {
        return;
    };
    let stops =
        docx_parse::tabs::cascade_tab_stops(&styled, &read_tab_stops(map, txn), existing_pos);
    map.insert(txn, TABS, Any::Array(Arc::from(stops)));
}

/// Moves runs from one paragraph style to another: a value that seeding took from the first style
/// becomes what seeding takes from the second, so direct formatting stays, also where it equals the
/// style.
struct RunRebase<'a> {
    source: &'a crate::seed::SourceMetadata,
    story_id: &'a str,
    from: Option<&'a str>,
    to: Option<&'a str>,
    seeded: HashMap<String, [BTreeMap<String, Any>; 2]>,
}

impl RunRebase<'_> {
    fn seeded(&mut self, formatting: Option<&Any>) -> &[BTreeMap<String, Any>; 2] {
        let key = formatting
            .and_then(|formatting| serde_json::to_string(formatting).ok())
            .unwrap_or_default();
        self.seeded.entry(key).or_insert_with(|| {
            [self.from, self.to].map(|style| {
                self.source
                    .seeded_run_attrs(self.story_id, style, formatting)
                    .unwrap_or_default()
                    .into_iter()
                    .collect()
            })
        })
    }

    fn changes(
        &mut self,
        attrs: &BTreeMap<String, Any>,
        formatting: Option<&Any>,
    ) -> BTreeMap<String, Any> {
        let [old, new] = self.seeded(formatting);
        rebase_attrs(attrs, old, new)
    }

    /// The changes for a run read with one of `candidates`: only those all of them agree on.
    fn common_changes(
        &mut self,
        attrs: &BTreeMap<String, Any>,
        candidates: &[Option<Any>],
    ) -> BTreeMap<String, Any> {
        let signature = run_signature(attrs);
        let mut matching: Vec<_> = candidates
            .iter()
            .filter(|formatting| run_signature(&self.seeded(formatting.as_ref())[0]) == signature)
            .collect();
        if matching.is_empty() {
            matching = candidates.iter().collect();
        }
        let mut matching = matching.into_iter();
        let mut common = match matching.next() {
            Some(formatting) => self.changes(attrs, formatting.as_ref()),
            None => return BTreeMap::new(),
        };
        for formatting in matching {
            let changes = self.changes(attrs, formatting.as_ref());
            common.retain(|key, value| changes.get(key) == Some(value));
        }
        common
    }

    /// The tracked formatting changes of a run with their earlier attributes moved too. A change of
    /// this session names only effective formatting as the earlier one, so `candidates` stand in.
    fn tracked(
        &mut self,
        attrs: &BTreeMap<String, Any>,
        candidates: &[Option<Any>],
    ) -> Option<Any> {
        let Some(Any::Array(changes)) = attrs.get(crate::format::RPR_CHANGE) else {
            return None;
        };
        let changes: Vec<_> = changes
            .iter()
            .map(|change| {
                let Any::Map(fields) = change else {
                    return change.clone();
                };
                let Some(Any::Map(earlier)) = fields.get("previousAttributes") else {
                    return change.clone();
                };
                let mut earlier: BTreeMap<_, _> = earlier
                    .iter()
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect();
                let moved = if is_file_revision(change) {
                    self.changes(&earlier, present(fields.get("previousFormatting")))
                } else {
                    self.common_changes(&earlier, candidates)
                };
                earlier.extend(moved);
                earlier.retain(|_, value| *value != Any::Null);
                let mut fields = fields.as_ref().clone();
                fields.insert(
                    "previousAttributes".to_owned(),
                    Any::Map(Arc::new(earlier.into_iter().collect())),
                );
                Any::Map(Arc::new(fields))
            })
            .collect();
        Some(Any::Array(Arc::from(changes)))
    }
}

/// Maps surviving text to its original runs and limits new text to the runs at each edit.
fn placed_runs(
    boundaries: Option<&Any>,
    chunks: &[Chunk],
    start: u32,
    story: &TextRef,
    txn: &impl ReadTxn,
    seed: Option<(&crate::seed::SourceMetadata, &str)>,
) -> Vec<(u32, u32, Vec<Option<Any>>)> {
    let mut recorded = String::new();
    let mut runs = Vec::new();
    let mut offset = 0;
    if let Some(Any::Array(boundaries)) = boundaries {
        for boundary in boundaries.iter() {
            if let Any::Map(boundary) = boundary
                && let Some(Any::String(text)) =
                    boundary.get("storyText").or_else(|| boundary.get("text"))
                && !text.is_empty()
            {
                recorded.push_str(text);
                let end = offset + crate::ops::utf16_len(text);
                runs.push((offset, end, present(boundary.get("formatting")).cloned()));
                offset = end;
            }
        }
    }
    let live: String = chunks
        .iter()
        .map(|chunk| match &chunk.kind {
            ChunkKind::Text(text) => text.as_str(),
            _ => "\u{fffc}",
        })
        .collect();
    if recorded == live {
        return runs
            .into_iter()
            .map(|(from, to, fmt)| (start + from, start + to, vec![fmt]))
            .collect();
    }
    let mut placed = Vec::new();
    let gap = |from: u32, to: u32, left: u32, right: u32| {
        let first = runs.partition_point(|(_, end, _)| *end < left);
        let last = runs.partition_point(|(begin, _, _)| *begin <= right);
        let candidates = runs[first..last]
            .iter()
            .map(|(_, _, fmt)| fmt.clone())
            .collect();
        (start + from, start + to, candidates)
    };
    let length = crate::ops::utf16_len(&live);
    // Seeded characters precede the pilcrow in the original Yrs clock. Their ids distinguish
    // repeated text, including identical letters inserted on both sides of a run.
    // A split creates a new pilcrow. Only the original mark can locate the seeded runs.
    let mark = seed
        .filter(|(source, id)| source.is_seeded_paragraph(txn, story, id, start + length))
        .and_then(|_| story.sticky_index(txn, start + length, Assoc::After))
        .and_then(|index| index.id().copied())
        .and_then(|id| Some((id.client, id.clock.checked_sub(offset)?)));
    let mut matches = Vec::new();
    if let Some((client, first)) = mark {
        let units: Vec<_> = recorded.encode_utf16().collect();
        let mut at = 0;
        let mut next = 0;
        for ch in live.chars() {
            let len = ch.len_utf16() as u32;
            if let Some(id) = story
                .sticky_index(txn, start + at, Assoc::After)
                .and_then(|i| i.id().copied())
                && id.client == client
                && let Some(old) = id.clock.checked_sub(first)
                && old >= next
                && old < offset
                && units.get(old as usize..(old + len) as usize)
                    == Some(ch.encode_utf16(&mut [0; 2]))
            {
                matches.push((old, at, len));
                next = old + len;
            }
            at += len;
        }
    }
    if matches.is_empty() {
        use ooxml_diff::{DiffKind, DiffLimits, LimitFallback, diff_tokens};
        let old: Vec<_> = recorded.chars().collect();
        let new: Vec<_> = live.chars().collect();
        let limits = DiffLimits::new(65536, 1_000_000, LimitFallback::ReplaceMiddle);
        if let Ok(diff) = diff_tokens(&old, &new, limits) {
            let (mut original, mut at) = (0, 0);
            for hunk in diff.hunks {
                if hunk.kind == DiffKind::Equal {
                    for ch in &old[hunk.old] {
                        let len = ch.len_utf16() as u32;
                        matches.push((original, at, len));
                        original += len;
                        at += len;
                    }
                } else {
                    original += old[hunk.old]
                        .iter()
                        .map(|ch| ch.len_utf16() as u32)
                        .sum::<u32>();
                    at += new[hunk.new]
                        .iter()
                        .map(|ch| ch.len_utf16() as u32)
                        .sum::<u32>();
                }
            }
        }
    }
    let (mut left, mut from, mut run) = (0, 0, 0);
    for (old, at, len) in matches {
        if at > from {
            placed.push(gap(from, at, left, old));
        }
        let previous = run;
        while runs[run].1 <= old {
            run += 1;
        }
        if from > 0
            && at == from
            && previous == run
            && let Some(last) = placed.last_mut()
        {
            last.1 += len;
        } else {
            placed.push((start + at, start + at + len, vec![runs[run].2.clone()]));
        }
        left = old + len;
        from = at + len;
    }
    if from < length {
        placed.push(gap(from, length, left, offset));
    }
    placed
}

/// The key of a paragraph change that lists the direct formatting of the runs once a change of
/// them was rejected: the runs recorded with the paragraph still have the rejected formatting.
pub(super) const RUN_FORMATTING: &str = "runFormatting";

fn is_file_revision(change: &Any) -> bool {
    let Any::Map(change) = change else {
        return false;
    };
    matches!(change.get("info"), Some(Any::Map(info)) if !matches!(info.get("id"), Some(Any::String(_))))
}

/// The recorded formatting of the paragraph's runs: a list kept with one of `changes`, or the runs
/// read with the paragraph.
fn recorded_runs(
    source: &crate::seed::SourceMetadata,
    story_id: &str,
    map: &MapRef,
    txn: &TransactionMut<'_>,
    changes: &[Any],
) -> (Option<Any>, bool) {
    let kept = changes.iter().rev().find_map(|change| match change {
        Any::Map(change) => change.get(RUN_FORMATTING).cloned(),
        _ => None,
    });
    let listed = kept.is_some();
    let runs = kept
        .or_else(|| match map.get(txn, "_originalRunBoundaries") {
            Some(Out::Any(runs)) => present(Some(&runs)).cloned(),
            _ => None,
        })
        .or_else(|| {
            source.restyle_run_boundaries(story_id, &crate::map_string(map, txn, PARA_ID)?)
        });
    (runs, listed)
}

/// Lists the direct formatting the runs in `chunks` have once their file changes that `rejects`
/// selects within `span` are rejected, with each of the paragraph's own `changes`.
#[allow(clippy::too_many_arguments)]
pub(super) fn keep_rejected_run_formatting(
    story: &TextRef,
    source: &crate::seed::SourceMetadata,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    map: &MapRef,
    chunks: &[Chunk],
    span: (u32, u32),
    rejects: impl Fn(&Any) -> bool,
) {
    let Some(Out::Any(Any::Array(changes))) = map.get(txn, PPR_CHANGE) else {
        return;
    };
    let rejected = |chunk: &Chunk| {
        let Some(Any::Array(changes)) = chunk.attrs.get(crate::format::RPR_CHANGE) else {
            return None;
        };
        let change = changes.iter().find(|change| rejects(change))?;
        let Any::Map(fields) = change else {
            return None;
        };
        (chunk.start < span.1 && chunk.end() > span.0 && is_file_revision(change))
            .then(|| present(fields.get("previousFormatting")).cloned())
    };
    if !chunks.iter().any(|chunk| rejected(chunk).is_some()) {
        return;
    }
    let (runs, listed) = recorded_runs(source, story_id, map, txn, &changes);
    let style = crate::map_string(map, txn, "pStyle");
    let reads_as = |formatting: &Option<Any>, attrs: &BTreeMap<String, Any>| {
        source
            .seeded_run_attrs(story_id, style.as_deref(), formatting.as_ref())
            .is_ok_and(|seeded| {
                run_signature(&seeded.into_iter().collect()) == run_signature(attrs)
            })
    };
    let start = chunks.first().map_or(0, |chunk| chunk.start);
    let seed = (!listed).then_some((source, story_id));
    let placed = placed_runs(runs.as_ref(), chunks, start, story, txn, seed);
    let mut list = Vec::new();
    for chunk in chunks {
        let earlier = rejected(chunk);
        let field = (!listed)
            .then(|| recorded_field_formatting(chunk, &*txn))
            .flatten();
        let units: Vec<u16> = match &chunk.kind {
            ChunkKind::Text(text) => text.encode_utf16().collect(),
            _ => vec![0xfffc],
        };
        let is_tab = matches!(&chunk.kind, ChunkKind::Embed(Some(map))
            if crate::map_string(map, &*txn, KIND_KEY).as_deref() == Some("tab"));
        for (from, to, candidates) in &placed {
            let (from, to) = (chunk.start.max(*from), chunk.end().min(*to));
            if from >= to {
                continue;
            }
            let formatting = field.clone().unwrap_or_else(|| {
                candidates
                    .iter()
                    .find(|formatting| candidates.len() == 1 || reads_as(formatting, &chunk.attrs))
                    .or(candidates.first())
                    .cloned()
                    .unwrap_or_else(|| present(chunk.attrs.get("runStyle")).cloned())
            });
            let cuts = match &earlier {
                Some(_) => [from, span.0.clamp(from, to), span.1.clamp(from, to), to],
                None => [from, to, to, to],
            };
            for (index, cut) in cuts.windows(2).enumerate() {
                if cut[0] >= cut[1] {
                    continue;
                }
                let text = String::from_utf16_lossy(
                    &units[(cut[0] - chunk.start) as usize..(cut[1] - chunk.start) as usize],
                );
                let (formatting, kept) = match &earlier {
                    Some(earlier) if index == 1 => (earlier.clone(), false),
                    _ => (formatting.clone(), true),
                };
                let shown = if is_tab {
                    "\t".to_owned()
                } else {
                    text.clone()
                };
                list.push(Any::Map(Arc::new(HashMap::from([
                    ("text".to_owned(), Any::from(shown)),
                    ("storyText".to_owned(), Any::from(text)),
                    ("formatting".to_owned(), formatting.unwrap_or(Any::Null)),
                    ("kept".to_owned(), Any::Bool(kept)),
                ]))));
            }
        }
    }
    let list = Any::Array(Arc::from(list));
    let changes: Vec<_> = changes
        .iter()
        .map(|change| match change {
            Any::Map(fields) => {
                let mut fields = fields.as_ref().clone();
                fields.insert(RUN_FORMATTING.to_owned(), list.clone());
                Any::Map(Arc::new(fields))
            }
            _ => change.clone(),
        })
        .collect();
    map.insert(txn, PPR_CHANGE, Any::Array(Arc::from(changes)));
}

fn restore_run_styles(
    rebase: &mut RunRebase<'_>,
    txn: &mut TransactionMut<'_>,
    story: &TextRef,
    chunks: &[Chunk],
    (boundaries, listed): (Option<&Any>, bool),
    start: u32,
) {
    let seed = (!listed).then_some((rebase.source, rebase.story_id));
    let placed = placed_runs(boundaries, chunks, start, story, txn, seed);
    for chunk in chunks {
        if !carries_run_formatting(chunk, &*txn) {
            continue;
        }
        let field = (!listed)
            .then(|| recorded_field_formatting(chunk, &*txn))
            .flatten()
            .map(|formatting| vec![(chunk.start, chunk.end(), vec![formatting])]);
        for (from, to, candidates) in field.as_ref().unwrap_or(&placed) {
            let (from, to) = (chunk.start.max(*from), chunk.end().min(*to));
            if from >= to {
                continue;
            }
            let unknown = [present(chunk.attrs.get("runStyle")).cloned()];
            let candidates = if candidates.is_empty() {
                unknown.as_slice()
            } else {
                candidates.as_slice()
            };
            let mut changes = rebase.common_changes(&chunk.attrs, candidates);
            if let Some(tracked) = rebase.tracked(&chunk.attrs, candidates) {
                changes.insert(crate::format::RPR_CHANGE.to_owned(), tracked);
            }
            if !changes.is_empty() {
                let attrs = changes
                    .into_iter()
                    .map(|(key, value)| (Arc::from(key), value))
                    .collect();
                story.format(txn, from, to - from, attrs);
            }
        }
    }
}

/// Moves the paragraph that ends at `pilcrow` from its style to the one of `earlier`, the direct
/// formatting that the pilcrow already holds again.
#[allow(clippy::too_many_arguments)]
pub(super) fn restore_paragraph_style(
    source: &crate::seed::SourceMetadata,
    txn: &mut TransactionMut<'_>,
    story_id: &str,
    story: &TextRef,
    chunks: &[Chunk],
    pilcrow: u32,
    map: &MapRef,
    earlier: &HashMap<String, Any>,
    change: &Any,
) {
    let style = match earlier.get("styleId") {
        Some(Any::String(style)) => Some(style.as_ref()),
        _ => None,
    };
    let live = crate::map_string(map, txn, "pStyle");
    let previous = paragraph_formatting(map, txn);
    let original = match previous.get("_originalFormatting") {
        Some(Any::Map(original)) => original.as_ref().clone(),
        _ => live
            .iter()
            .map(|style| ("styleId".to_owned(), Any::from(style.as_str())))
            .collect(),
    };
    let before = &chunks[..chunks.partition_point(|chunk| chunk.start < pilcrow)];
    let first = before
        .iter()
        .rposition(|chunk| {
            matches!(chunk.kind, ChunkKind::Pilcrow(_)) || chunk.is_block_embed(&*txn)
        })
        .map_or(0, |last| last + 1);
    let content = &before[first..];
    let (runs, listed) = recorded_runs(source, story_id, map, txn, std::slice::from_ref(change));
    let mut rebase = RunRebase {
        source,
        story_id,
        from: live.as_deref(),
        to: style,
        seeded: HashMap::new(),
    };
    restore_run_styles(
        &mut rebase,
        txn,
        story,
        content,
        (runs.as_ref(), listed),
        content.first().map_or(pilcrow, |chunk| chunk.start),
    );
    let unnumbered = present(earlier.get("numPr")).is_none();
    if unnumbered {
        for key in LIST_KEYS {
            map.remove(txn, key);
        }
    }
    let mut direct = earlier.clone();
    if let Some(run) = original.get("runProperties") {
        direct.insert("runProperties".to_owned(), run.clone());
    }
    let direct = Any::Map(Arc::new(direct));
    let styles = source.story_styles(story_id);
    let [old, new] = [&Any::Map(Arc::new(original)), &direct].map(|formatting| {
        serde_json::to_value(formatting)
            .ok()
            .and_then(|formatting| crate::seed::payload(styles.paragraph_values(formatting)).ok())
            .unwrap_or_default()
            .into_iter()
            .collect::<HashMap<_, _>>()
    });
    for key in crate::seed::style_resolved_keys() {
        let current = previous.get(key);
        if key == DEFAULT_TEXT_FORMATTING {
            let [mut current, old, new] =
                [current, old.get(key), new.get(key)].map(|value| match value {
                    Some(Any::Map(value)) => value
                        .iter()
                        .map(|(key, value)| (key.clone(), value.clone()))
                        .collect(),
                    _ => BTreeMap::new(),
                });
            current.extend(rebase_attrs(&current, &old, &new));
            current.retain(|_, value| *value != Any::Null);
            let value =
                (!current.is_empty()).then(|| Any::Map(Arc::new(current.into_iter().collect())));
            set_or_remove(txn, map, key, value);
        } else if key == TABS
            || earlier.contains_key(key)
            || current.is_none()
            || current == old.get(key)
            || (unnumbered && matches!(key, INDENT_LEFT | "indentFirstLine" | "hangingIndent"))
        {
            set_or_remove(txn, map, key, new.get(key).cloned());
        }
    }
    map.remove(txn, "styleId");
    set_or_remove(txn, map, "pStyle", style.map(Any::from));
    map.insert(txn, "_originalFormatting", direct);
}

/// Moves the later suggestion `change` onto the paragraph as it is `after` an earlier change of it
/// was rejected, so rejecting the suggestion too does not bring that change back.
pub(super) fn follow_restored_paragraph(
    change: &Any,
    before: &HashMap<String, Any>,
    after: &HashMap<String, Any>,
) -> Any {
    let Any::Map(fields) = change else {
        return change.clone();
    };
    let mut fields = fields.as_ref().clone();
    for name in ["previousFormatting", "currentFormatting"] {
        let Some(Any::Map(values)) = fields.get(name) else {
            continue;
        };
        if !values.contains_key("_originalFormatting") {
            continue;
        }
        let mut values = values.as_ref().clone();
        for key in before.keys().chain(after.keys()) {
            if before.get(key) != after.get(key) && values.get(key) == before.get(key) {
                match after.get(key) {
                    Some(value) => values.insert(key.clone(), value.clone()),
                    None => values.remove(key),
                };
            }
        }
        fields.insert(name.to_owned(), Any::Map(Arc::new(values)));
    }
    Any::Map(Arc::new(fields))
}

fn sort_tab_stops(stops: &mut [Any]) {
    stops.sort_by(|a, b| {
        existing_pos(a)
            .unwrap_or(f64::MAX)
            .total_cmp(&existing_pos(b).unwrap_or(f64::MAX))
    });
}

fn tab_stop_positions(tabs: Option<&Any>) -> Vec<f64> {
    match tabs {
        Some(Any::Array(stops)) => stops.iter().filter_map(existing_pos).collect(),
        _ => Vec::new(),
    }
}

fn existing_pos(stop: &Any) -> Option<f64> {
    let Any::Map(map) = stop else {
        return None;
    };
    match map.get("position").or_else(|| map.get("pos")) {
        Some(Any::Number(pos)) => Some(*pos),
        Some(Any::BigInt(pos)) => Some(*pos as f64),
        _ => None,
    }
}

fn number_prop<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<f64> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Number(value))) => Some(value),
        Some(Out::Any(Any::BigInt(value))) => Some(value as f64),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        EditFailureCode, EditHistory, EditOperation, EditRequest, EditSource, EditStep,
        EditTextView, FormatPolicy, OnUnsupported, ParagraphInput, ParagraphTarget, SearchScope,
        SegmentContent, TargetEdge, TextRun, TextTarget, UndoSession, seed_from_docx,
    };
    use serde_json::{Map as JsonMap, Value as JsonValue};
    use yrs::Transact;

    fn numbered_doc(body: &str) -> EditingDoc {
        let styles = concat!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="HeadingCs"><w:name w:val="Heading Cs"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="QuoteCs"><w:name w:val="Quote Cs"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:iCs/></w:rPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Small"><w:name w:val="Small"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Large"><w:name w:val="Large"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>"#,
            "</w:styles>",
        );
        let numbering = concat!(
            r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#,
            r#"<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>"#,
            "</w:numbering>",
        );
        let bytes = ooxml_opc::rezip_parts(&[
            (
                "[Content_Types].xml".to_owned(),
                concat!(
                    r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                    r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                    r#"<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>"#,
                    r#"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>"#,
                    r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>"#,
                    "</Types>",
                )
                .as_bytes()
                .to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            (
                "word/_rels/document.xml.rels".to_owned(),
                concat!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                    r#"<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
                    r#"<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>"#,
                    "</Relationships>",
                )
                .as_bytes()
                .to_vec(),
            ),
            ("word/styles.xml".to_owned(), styles.as_bytes().to_vec()),
            ("word/numbering.xml".to_owned(), numbering.as_bytes().to_vec()),
            (
                "word/document.xml".to_owned(),
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
                )
                .into_bytes(),
            ),
        ])
        .unwrap();
        let doc = EditingDoc::new(9401);
        seed_from_docx(&doc, &bytes).unwrap();
        doc
    }

    fn apply_step(
        doc: &EditingDoc,
        operation: EditOperation,
    ) -> Result<crate::EditApplication, crate::EditRefusal> {
        doc.apply_edits(
            &EditRequest {
                expect_version: doc.version(),
                source: EditSource::Agent,
                history: EditHistory::None,
                steps: vec![EditStep::new(operation)],
            },
            &UndoSession::new(),
        )
        .unwrap()
    }

    fn set_style(
        doc: &EditingDoc,
        para_id: &str,
        style_id: &str,
    ) -> Result<crate::EditApplication, crate::EditRefusal> {
        apply_step(
            doc,
            EditOperation::SetParagraphStyle {
                target: ParagraphTarget {
                    story: "body".to_owned(),
                    para_id: para_id.to_owned(),
                },
                style_id: style_id.to_owned(),
            },
        )
    }

    fn paragraph_runs(doc: &EditingDoc, para_id: &str) -> Vec<(String, BTreeMap<String, Any>)> {
        let mut current = Vec::new();
        for segment in doc.story_segments("body").unwrap() {
            match segment.content {
                SegmentContent::Text(text) => current.push((text, segment.attributes)),
                SegmentContent::Pilcrow(props) if props.para_id == para_id => return current,
                SegmentContent::Pilcrow(_) => current.clear(),
                SegmentContent::OtherEmbed { .. } => {}
            }
        }
        panic!("paragraph {para_id} not found");
    }

    fn insert_authored_numbered_quote(style: &str, with_cs: bool) -> (EditingDoc, String) {
        let doc = numbered_doc(&format!(
            r#"<w:p><w:pPr><w:pStyle w:val="{style}"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p>"#
        ));
        let seed_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        apply_step(
            &doc,
            EditOperation::InsertParagraphs {
                target: ParagraphTarget {
                    story: "body".to_owned(),
                    para_id: seed_id,
                },
                at: TargetEdge::End,
                paragraphs: vec![ParagraphInput {
                    text: String::new(),
                    runs: Some(vec![
                        TextRun {
                            text: "Keep ".to_owned(),
                            marks: Some(JsonMap::from_iter([(
                                "italic".to_owned(),
                                JsonValue::Bool(true),
                            )])),
                        },
                        TextRun {
                            text: "follow".to_owned(),
                            marks: None,
                        },
                    ]),
                    style_id: Some(style.to_owned()),
                }],
            },
        )
        .unwrap();
        let id = doc.paragraphs("body").unwrap()[1].para_id.clone();
        doc.set_paragraph_attr(
            &id,
            "numPr",
            Any::from_json(r#"{"ilvl":0,"numId":2}"#).unwrap(),
        )
        .unwrap();
        let original = serde_json::json!({
            "styleId": style,
            "numPr": { "ilvl": 0, "numId": 2 },
        })
        .to_string();
        doc.set_paragraph_attr(
            &id,
            "_originalFormatting",
            Any::from_json(&original).unwrap(),
        )
        .unwrap();
        {
            let end = doc.paragraph_mark_position(&id).unwrap().index;
            let mut txn = doc.yrs_doc().transact_mut();
            let story = story_ref(&txn, "body").unwrap();
            let attrs = Attrs::from([(Arc::from("italicCs"), Any::Bool(true))]);
            story.format(&mut txn, end - 11, 5, attrs.clone());
            if with_cs {
                story.format(&mut txn, end - 6, 6, attrs);
            }
        }
        let follow_key = if with_cs {
            r#"italic:{}|italicCs:{"value":true}"#
        } else {
            "italic:{}"
        };
        let boundaries = serde_json::json!([
            {
                "text": "Keep ",
                "formatting": { "italic": true, "italicCs": true },
                "marksKey": r#"italic:{}|italicCs:{"value":true}"#,
            },
            {
                "text": "follow",
                "formatting": {},
                "marksKey": follow_key,
            },
        ])
        .to_string();
        doc.set_paragraph_attr(
            &id,
            "_originalRunBoundaries",
            Any::from_json(&boundaries).unwrap(),
        )
        .unwrap();
        (doc, id)
    }

    fn text_runs(doc: &EditingDoc) -> Vec<(String, BTreeMap<String, Any>)> {
        doc.story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::Text(text) => Some((text, segment.attributes)),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn text_edited_seeded_numbered_paragraph_with_complex_script_bold_still_restyles() {
        let doc = numbered_doc(concat!(
            r#"<w:p><w:pPr><w:pStyle w:val="HeadingCs"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Style</w:t></w:r></w:p>"#,
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>Direct</w:t></w:r></w:p>"#,
        ));
        assert!(
            text_runs(&doc)
                .iter()
                .all(|(_, attrs)| !attrs.contains_key("boldCs"))
        );
        let paragraphs = doc.paragraphs("body").unwrap();
        for paragraph in &paragraphs {
            doc.insert_text(
                &EditCtx::local("", ""),
                doc.paragraph_mark_position(&paragraph.para_id).unwrap(),
                "!",
                FormatPolicy::Inherit,
            )
            .unwrap();
        }
        set_style(&doc, &paragraphs[0].para_id, "Normal").unwrap();
        set_style(&doc, &paragraphs[1].para_id, "Quote").unwrap();
        let runs = text_runs(&doc);
        assert_eq!(runs[0].0, "Style!");
        assert_eq!(runs[0].1.get("bold"), None);
        assert_eq!(runs[0].1.get("boldCs"), None);
        assert_eq!(runs[1].0, "Direct!");
        assert_eq!(runs[1].1.get("bold"), Some(&Any::Bool(true)));
        assert_eq!(runs[1].1.get("boldCs"), Some(&Any::Bool(true)));
        assert_eq!(runs[1].1.get("italic"), Some(&Any::Bool(true)));
    }

    #[test]
    fn restyle_refuses_live_complex_script_mutation_or_clear_on_numbered_paragraph() {
        let cases = [
            ("", "", true),
            ("", "", false),
            (r#"<w:pStyle w:val="HeadingCs"/>"#, "", false),
            ("", "<w:rPr><w:b/><w:bCs/></w:rPr>", false),
        ];
        for (p_style, r_pr, live_bold_cs) in cases {
            for mode in ["unchanged", "aligned", "edited"] {
                let doc = numbered_doc(&format!(
                    r#"<w:p><w:pPr>{p_style}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r>{r_pr}<w:t>Word</w:t></w:r></w:p>"#
                ));
                let id = doc.paragraphs("body").unwrap()[0].para_id.clone();
                match mode {
                    "unchanged" => {}
                    "aligned" => {
                        doc.replace_range(
                            &EditCtx::local("", ""),
                            StoryRange::new("body", 0, 4),
                            "Word",
                        )
                        .unwrap();
                    }
                    "edited" => {
                        doc.insert_text(
                            &EditCtx::local("", ""),
                            doc.paragraph_mark_position(&id).unwrap(),
                            "!",
                            FormatPolicy::Inherit,
                        )
                        .unwrap();
                    }
                    _ => unreachable!(),
                }
                let len = if mode == "edited" { 5 } else { 4 };
                {
                    let mut txn = doc.yrs_doc().transact_mut();
                    let story = story_ref(&txn, "body").unwrap();
                    story.format(
                        &mut txn,
                        0,
                        len,
                        Attrs::from([(Arc::from("boldCs"), Any::Bool(live_bold_cs))]),
                    );
                }
                if mode == "unchanged" {
                    set_style(&doc, &id, "Quote").unwrap();
                    let runs = text_runs(&doc);
                    let expected_bold = (!r_pr.is_empty()).then_some(Any::Bool(true));
                    assert_eq!(runs.len(), 1);
                    assert_eq!(runs[0].0, "Word");
                    assert_eq!(runs[0].1.get("boldCs"), Some(&Any::Bool(live_bold_cs)));
                    assert_eq!(runs[0].1.get("italic"), Some(&Any::Bool(true)));
                    assert_eq!(runs[0].1.get("bold"), expected_bold.as_ref());
                } else {
                    let result = set_style(&doc, &id, "Quote");
                    assert!(
                        result.is_err(),
                        "mode {mode}, pStyle {p_style:?}, rPr {r_pr:?}, boldCs {live_bold_cs}"
                    );
                    let refusal = result.unwrap_err();
                    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
                    assert_eq!(refusal.failure.message, EDITED_NUMBERED_PARAGRAPH);
                }
            }
        }
    }

    #[test]
    fn aligned_run_boundaries_preserve_explicit_override_matching_old_style_on_restyle() {
        for (style, with_cs) in [("Quote", false), ("QuoteCs", true)] {
            let (doc, id) = insert_authored_numbered_quote(style, with_cs);
            set_style(&doc, &id, "Normal").unwrap();
            let runs = paragraph_runs(&doc, &id);
            assert_eq!(runs.len(), 2, "style {style}");
            assert_eq!(runs[0].0, "Keep ");
            assert_eq!(runs[0].1.get("italic"), Some(&Any::Bool(true)));
            assert_eq!(runs[0].1.get("italicCs"), Some(&Any::Bool(true)));
            assert_eq!(runs[1].0, "follow");
            assert_eq!(runs[1].1.get("italic"), None);
            assert_eq!(runs[1].1.get("italicCs"), None);
        }
    }

    #[test]
    fn restyle_refuses_equal_text_replacement_with_ambiguous_direct_runs() {
        let seeded = numbered_doc(concat!(
            r#"<w:p><w:pPr><w:pStyle w:val="Small"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>"#,
            r#"<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r></w:p>"#,
        ));
        let seeded_id = seeded.paragraphs("body").unwrap()[0].para_id.clone();
        seeded
            .replace_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 2), "AB")
            .unwrap();
        let refusal = set_style(&seeded, &seeded_id, "Large").unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
        assert_eq!(refusal.failure.message, EDITED_NUMBERED_PARAGRAPH);

        let (authored, authored_id) = insert_authored_numbered_quote("QuoteCs", true);
        let end = authored
            .paragraph_mark_position(&authored_id)
            .unwrap()
            .index;
        authored
            .replace_range(
                &EditCtx::local("", ""),
                StoryRange::new("body", end - 11, end),
                "Keep follow",
            )
            .unwrap();
        let refusal = set_style(&authored, &authored_id, "Normal").unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
        assert_eq!(refusal.failure.message, EDITED_NUMBERED_PARAGRAPH);
    }

    #[test]
    fn restyle_refuses_cleared_complex_script_mark_on_inserted_numbered_paragraph() {
        for edited in [false, true] {
            let doc = numbered_doc(
                r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Seed</w:t></w:r></w:p>"#,
            );
            let seed_id = doc.paragraphs("body").unwrap()[0].para_id.clone();
            apply_step(
                &doc,
                EditOperation::InsertParagraphs {
                    target: ParagraphTarget {
                        story: "body".to_owned(),
                        para_id: seed_id,
                    },
                    at: TargetEdge::End,
                    paragraphs: vec![ParagraphInput {
                        text: String::new(),
                        runs: Some(vec![TextRun {
                            text: "Bold".to_owned(),
                            marks: Some(JsonMap::from_iter([(
                                "bold".to_owned(),
                                JsonValue::Bool(true),
                            )])),
                        }]),
                        style_id: Some("Normal".to_owned()),
                    }],
                },
            )
            .unwrap();
            let id = doc.paragraphs("body").unwrap()[1].para_id.clone();
            doc.set_paragraph_attr(
                &id,
                "numPr",
                Any::from_json(r#"{"ilvl":0,"numId":2}"#).unwrap(),
            )
            .unwrap();
            doc.set_paragraph_attr(
                &id,
                "_originalFormatting",
                Any::from_json(r#"{"styleId":"Normal","numPr":{"ilvl":0,"numId":2}}"#).unwrap(),
            )
            .unwrap();
            let boundaries = serde_json::json!([{
                "text": "Bold",
                "formatting": { "bold": true, "boldCs": true },
                "marksKey": r#"bold:{}|boldCs:{"value":true}"#,
            }])
            .to_string();
            doc.set_paragraph_attr(
                &id,
                "_originalRunBoundaries",
                Any::from_json(&boundaries).unwrap(),
            )
            .unwrap();
            let end = doc.paragraph_mark_position(&id).unwrap().index;
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                story.format(
                    &mut txn,
                    end - 4,
                    4,
                    Attrs::from([(Arc::from("boldCs"), Any::Bool(true))]),
                );
            }
            if edited {
                doc.insert_text(
                    &EditCtx::local("", ""),
                    doc.paragraph_mark_position(&id).unwrap(),
                    "!",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            let len = if edited { 5 } else { 4 };
            let end = doc.paragraph_mark_position(&id).unwrap().index;
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                story.format(
                    &mut txn,
                    end - len,
                    len,
                    Attrs::from([(Arc::from("boldCs"), Any::Null)]),
                );
            }
            let refusal = set_style(&doc, &id, "Quote").unwrap_err();
            assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
            assert_eq!(refusal.failure.message, EDITED_NUMBERED_PARAGRAPH);
        }
    }

    #[test]
    fn format_text_omits_cs_when_non_cs_mark_is_unchanged_so_restyle_succeeds() {
        let doc = numbered_doc(concat!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r><w:r><w:t xml:space="preserve"> plain</w:t></w:r></w:p>"#,
        ));
        let id = doc.paragraphs("body").unwrap()[0].para_id.clone();
        doc.insert_text(
            &EditCtx::local("", ""),
            doc.paragraph_mark_position(&id).unwrap(),
            "!",
            FormatPolicy::Inherit,
        )
        .unwrap();
        for (text, bold) in [("Bold", true), ("plain", false)] {
            apply_step(
                &doc,
                EditOperation::FormatText {
                    target: TextTarget::Search {
                        text: text.to_owned(),
                        within: SearchScope::Paragraph(ParagraphTarget {
                            story: "body".to_owned(),
                            para_id: id.clone(),
                        }),
                        view: EditTextView::Accepted,
                    },
                    set: Some(JsonMap::from_iter([(
                        "bold".to_owned(),
                        JsonValue::Bool(bold),
                    )])),
                    clear: None,
                    on_unsupported: OnUnsupported::Refuse,
                },
            )
            .unwrap();
        }
        assert!(
            paragraph_runs(&doc, &id)
                .iter()
                .all(|(_, attrs)| !attrs.contains_key("boldCs"))
        );
        set_style(&doc, &id, "Quote").unwrap();
        let runs = paragraph_runs(&doc, &id);
        assert_eq!(runs.len(), 2);
        assert_eq!(runs[0].0, "Bold");
        assert_eq!(runs[0].1.get("bold"), Some(&Any::Bool(true)));
        assert_eq!(runs[0].1.get("boldCs"), None);
        assert_eq!(runs[0].1.get("italic"), Some(&Any::Bool(true)));
        assert_eq!(runs[1].0, " plain!");
        assert_eq!(runs[1].1.get("bold"), None);
        assert_eq!(runs[1].1.get("boldCs"), None);
        assert_eq!(runs[1].1.get("italic"), Some(&Any::Bool(true)));
    }

    #[test]
    fn restyle_refuses_clear_of_recorded_italic_cs_when_another_run_matches() {
        for append in ["", "!"] {
            let (doc, id) = insert_authored_numbered_quote("Quote", false);
            let runs = paragraph_runs(&doc, &id);
            assert_eq!(runs[0].1.get("italicCs"), Some(&Any::Bool(true)));
            assert_eq!(runs[1].1.get("italicCs"), None);
            let end = doc.paragraph_mark_position(&id).unwrap().index;
            {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = story_ref(&txn, "body").unwrap();
                story.format(
                    &mut txn,
                    end - 11,
                    5,
                    Attrs::from([(Arc::from("italicCs"), Any::Null)]),
                );
            }
            let cleared = paragraph_runs(&doc, &id);
            assert_eq!(cleared[0].1.get("italic"), Some(&Any::Bool(true)));
            assert_eq!(cleared[0].1.get("italicCs"), None);
            if !append.is_empty() {
                doc.insert_text(
                    &EditCtx::local("", ""),
                    doc.paragraph_mark_position(&id).unwrap(),
                    append,
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            let result = set_style(&doc, &id, "Normal");
            assert!(result.is_err(), "appended {append:?}");
            let refusal = result.unwrap_err();
            assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
            assert_eq!(refusal.failure.message, EDITED_NUMBERED_PARAGRAPH);
        }
    }

    #[test]
    fn restyle_keeps_recorded_complex_script_marks_after_deleting_a_run_edge() {
        for (offset, surviving) in [(11, "eep "), (7, "Keep")] {
            let (doc, id) = insert_authored_numbered_quote("Quote", false);
            let at = doc.paragraph_mark_position(&id).unwrap().index - offset;
            doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", at, at + 1))
                .unwrap();

            let result = set_style(&doc, &id, "Normal");
            assert!(result.is_ok(), "deleted at {at}: {result:?}");
            let runs = paragraph_runs(&doc, &id);
            assert_eq!(runs.len(), 2);
            assert_eq!(runs[0].0, surviving);
            assert_eq!(runs[0].1.get("italicCs"), Some(&Any::Bool(true)));
            assert_eq!(runs[1].0, "follow");
            assert_eq!(runs[1].1.get("italicCs"), None);
        }
    }

    #[test]
    fn tab_stop_edits_keep_a_removed_stop_of_the_style_cleared_in_the_save() {
        let stop = |pos| TabStop {
            pos,
            alignment: "left".to_owned(),
            leader: None,
        };
        let bytes = crate::seed::fixture::Package::new(
            r#"<w:p><w:pPr><w:pStyle w:val="Stops"/></w:pPr><w:r><w:t>One</w:t></w:r></w:p>"#,
        )
        .styles(concat!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w:style w:type="paragraph" w:styleId="Stops"><w:name w:val="Stops"/><w:pPr><w:tabs>"#,
            r#"<w:tab w:val="left" w:pos="720"/><w:tab w:val="left" w:pos="1440"/>"#,
            "</w:tabs></w:pPr></w:style></w:styles>",
        ))
        .bytes();
        let doc = EditingDoc::new(74108);
        seed_from_docx(&doc, &bytes).unwrap();
        let paragraph = || doc.paragraphs("body").unwrap().remove(0);
        let selector = ParaSelector::One(paragraph().para_id);
        let ctx = EditCtx::local("Ann", "2026-01-01T00:00:00Z");
        let saved = || {
            let properties = paragraph().properties;
            assert!(!properties.contains_key(PPR_CHANGE), "{properties:?}");
            let Some(Any::Map(original)) = properties.get("_originalFormatting") else {
                panic!("expected the formatting of the file: {properties:?}");
            };
            let Some(Any::Array(stops)) = original.get(TABS) else {
                return Vec::new();
            };
            let entry = |stop: &Any| match stop {
                Any::Map(stop) => (
                    existing_pos(&Any::Map(stop.clone())),
                    stop.get("alignment").cloned(),
                ),
                _ => panic!("expected a tab stop: {stop:?}"),
            };
            stops.iter().map(entry).collect::<Vec<_>>()
        };
        let entry = |pos, alignment: &str| (Some(pos), Some(Any::from(alignment)));

        let unchanged = ParaAttrDelta {
            tabs: Patch::Set(vec![stop(720.0), stop(1440.0)]),
            ..Default::default()
        };
        doc.set_paragraph_attrs(&ctx.clone().suggesting(), &selector, &unchanged)
            .unwrap();
        assert_eq!(saved(), []);

        doc.remove_tab_stop(&ctx, &selector, 720.0).unwrap();
        doc.add_tab_stop(&ctx, &selector, &stop(2160.0)).unwrap();
        assert_eq!(
            saved(),
            [
                entry(720.0, "clear"),
                entry(1440.0, "left"),
                entry(2160.0, "left")
            ]
        );
    }
}
