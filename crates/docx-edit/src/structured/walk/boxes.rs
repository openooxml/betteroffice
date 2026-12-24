use super::*;

struct DrawingText {
    keep_marker: bool,
    stories: Vec<Vec<Block>>,
}

#[derive(Default)]
pub(super) struct Boxes {
    /// Field result wrappers outside the current text box.
    pub(super) outer_wrappers: usize,
    pending: HashMap<String, DrawingText>,
    pub(super) by_block: TextBoxes,
    pub(super) cost: (usize, usize),
    pub(super) unknown_symbols: HashSet<String>,
    /// Blocks of every box read so far.
    pub(super) read: usize,
}

impl Boxes {
    pub(super) fn replaces(&self, key: &str) -> bool {
        !key.is_empty() && self.pending.get(key).is_some_and(|text| !text.keep_marker)
    }

    /// Moves a drawing's stories to the numbered paragraph and reports whether to drop the drawing.
    pub(super) fn attach(&mut self, key: &str, owner: &str, revisions: &[Revision]) -> bool {
        let Some(mut text) = self.pending.remove(key) else {
            return false;
        };
        for (index, blocks) in text.stories.iter_mut().enumerate() {
            number_blocks(blocks, &format!("{key}.{index}"), self, revisions, &[]);
            self.cost.0 += count_blocks(blocks);
            self.cost.1 += json_len(blocks);
        }
        self.by_block
            .entry(owner.to_owned())
            .or_default()
            .extend(text.stories);
        !text.keep_marker
    }
}

impl Exporter<'_> {
    pub(super) fn read_shape(&mut self, json: Option<&Any>, base: &Atom) -> Option<Value> {
        let json = any_str(json)?;
        if !self.fits(json.len()) {
            if self.options.form_state && !self.hidden_atom(base) && json.contains("\"textBody\"") {
                self.oversize();
            }
            return None;
        }
        payload_json(json, self.package_depth)
    }

    pub(super) fn box_stories(
        &mut self,
        ctx: &StoryCtx,
        payload: &Payload,
        shape: &Value,
        base: &Atom,
        depth: usize,
        preview: bool,
    ) -> String {
        if !self.options.form_state || self.hidden_atom(base) {
            return String::new();
        }
        let doc_pr = any_map(payload.get("docPr"));
        let kind = doc_pr.and_then(|pr| any_str(pr.get("type")));
        if matches!(kind, Some("diagram" | "picture" | "chart"))
            || doc_pr.is_some_and(|pr| any_flag(pr.get("hidden")))
        {
            return String::new();
        }
        let mut stories = Vec::new();
        let key = self.scratch_stories;
        self.collect_boxes(ctx, shape, &base.anchor, depth, &mut stories);
        if stories.is_empty() {
            return String::new();
        }
        let key = format!("box:{key}");
        self.boxes.pending.insert(
            key.clone(),
            DrawingText {
                keep_marker: preview
                    || shape["children"].is_array()
                    || any_str(payload.get("xml")).is_some_and(|xml| xml.contains("<v:group")),
                stories,
            },
        );
        key
    }

    fn collect_boxes(
        &mut self,
        ctx: &StoryCtx,
        shape: &Value,
        owner: &Anchor,
        depth: usize,
        stories: &mut Vec<Vec<Block>>,
    ) {
        if depth >= MAX_DEPTH || self.stopped || shape["hidden"] == true {
            return;
        }
        if let Some(nodes) = shape.pointer("/textBody/content").and_then(Value::as_array)
            && !nodes.is_empty()
        {
            let story = format!("box:{}", self.scratch_stories);
            self.scratch_stories += 1;
            let before = self.building;
            let pending = std::mem::take(&mut self.pending);
            let counts = self.pending_counts.clone();
            let outer = std::mem::replace(&mut self.show_hidden, self.styles_disagree_on_hidden);
            let wrappers = std::mem::replace(&mut self.boxes.outer_wrappers, self.wrappers);
            let built = self.scratch_blocks(ctx, &story, nodes, owner, depth);
            self.boxes.outer_wrappers = wrappers;
            self.show_hidden = outer;
            let rest = std::mem::replace(&mut self.pending, pending);
            if let Ok(built) = built {
                let (blocks, notes): (Vec<_>, Vec<_>) = built
                    .into_iter()
                    .map(|built| (built.block, built.diagnostics))
                    .unzip();
                if has_text(&blocks, self.options.markdown) {
                    self.pending.extend(notes.into_iter().flatten().chain(rest));
                    self.boxes.read += count_blocks(&blocks);
                    stories.push(blocks);
                } else {
                    self.building = before;
                    self.pending_counts = counts;
                }
            }
        }
        if let Some(children) = shape["children"].as_array() {
            for child in children {
                if self.stopped {
                    break;
                }
                self.collect_boxes(ctx, child, owner, depth + 1, stories);
            }
        }
    }

    pub(super) fn scratch_blocks(
        &mut self,
        ctx: &StoryCtx,
        story: &str,
        nodes: &[Value],
        owner: &Anchor,
        depth: usize,
    ) -> Result<Vec<Built>, String> {
        let (doc, provenance) = self.seed_scratch(story, nodes)?;
        let prov = Prov::Scratch(Rc::new(ScratchProv {
            provenance,
            raw_anchors: HashMap::new(),
        }));
        self.reading += 1;
        let built = {
            let txn = doc.yrs_doc().transact();
            let mut list = effective_list_state(self.source, &txn);
            let mut views = Views::new(&doc, &txn);
            self.story_blocks(
                &mut views,
                story,
                prov,
                Some(ctx.anchor(owner.clone())),
                ctx.part.clone(),
                depth + 1,
                &mut list,
                false,
            )
        };
        self.reading -= 1;
        Ok(built)
    }
}

fn has_text(blocks: &[Block], omit_hidden: bool) -> bool {
    blocks.iter().any(|block| match &block.content {
        BlockKind::Paragraph { paragraph }
        | BlockKind::Heading { paragraph, .. }
        | BlockKind::ListItem { paragraph, .. } => has_inline_text(&paragraph.inlines, omit_hidden),
        BlockKind::Table { table } => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .any(|cell| cell.row_span > 0 && has_text(&cell.blocks, omit_hidden)),
        BlockKind::ContentControl { blocks, .. } => has_text(blocks, omit_hidden),
        _ => false,
    })
}

fn has_inline_text(inlines: &[Inline], omit_hidden: bool) -> bool {
    inlines.iter().any(|inline| match &inline.content {
        InlineKind::Field {
            cached_result: CachedResult::Inline { inlines },
            ..
        }
        | InlineKind::ContentControl { inlines, .. } => has_inline_text(inlines, omit_hidden),
        InlineKind::Field {
            cached_result: CachedResult::Blocks { blocks },
            ..
        } => has_text(blocks, omit_hidden),
        _ if omit_hidden && markdown::inline_visible(inline) == Some(false) => false,
        InlineKind::Text { text, display_text } => {
            !display_text.as_deref().unwrap_or(text).trim().is_empty()
        }
        InlineKind::NoteReference { .. } => true,
        InlineKind::Unsupported { .. } => !inline.id.is_empty() || markdown::quotable(inline),
        InlineKind::Equation { .. } => markdown::quotable(inline),
        InlineKind::Image { alt_text, .. } => !inline.id.is_empty() || alt_text.is_some(),
        _ => false,
    })
}
