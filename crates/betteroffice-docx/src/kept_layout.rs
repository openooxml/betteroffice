//! The layout of a document's page pictures, kept from the second picture on.

use std::sync::{Arc, MutexGuard, PoisonError};

use betteroffice_fonts::{FontPolicy, FontSubstitution};
use docx_edit::LaidOutPages;
use docx_layout::display_list::DisplayList;

use crate::font::BackstopFonts;
use crate::render_layout::LaidOut;
use crate::{Document, Result};

/// One laid-out document with the fonts it was laid out in.
pub(crate) struct KeptLayout<T> {
    /// The fonts to keep it for, or `None` where a later layout may find others unasked.
    fonts: Option<Fonts>,
    pub(crate) pages: T,
    pub(crate) aliases: BackstopFonts,
    pub(crate) report: Vec<FontSubstitution>,
}

/// How many fonts were registered when a layout was made, and the policy they were chosen by.
type Fonts = (usize, FontPolicy);

/// What is left of a layout after a picture: one picture alone keeps none.
#[derive(Default)]
pub(crate) enum Slot<T> {
    #[default]
    Empty,
    Once(Fonts),
    Kept(Fonts, Arc<KeptLayout<T>>),
}

#[derive(Default)]
pub(crate) struct KeptLayouts {
    model: Slot<LaidOutPages>,
    saved: Slot<DisplayList>,
}

impl KeptLayouts {
    pub(crate) fn model(&mut self) -> &mut Slot<LaidOutPages> {
        &mut self.model
    }

    pub(crate) fn saved(&mut self) -> &mut Slot<DisplayList> {
        &mut self.saved
    }
}

type SlotOf<T> = fn(&mut KeptLayouts) -> &mut Slot<T>;

impl Document {
    /// The document laid out from its model, for the pictures of its pages.
    pub(crate) fn kept_model_layout(
        &self,
        policy: FontPolicy,
    ) -> Result<Arc<KeptLayout<LaidOutPages>>> {
        self.kept_layout(KeptLayouts::model, policy, || self.lay_out_model(policy))
    }

    /// A saved copy laid out, for the pictures of a document that was changed.
    pub(crate) fn kept_saved_layout(
        &self,
        policy: FontPolicy,
    ) -> Result<Arc<KeptLayout<DisplayList>>> {
        self.kept_layout(KeptLayouts::saved, policy, || self.lay_out_saved(policy))
    }

    fn kept_layout<T>(
        &self,
        slot: SlotOf<T>,
        policy: FontPolicy,
        lay_out: impl FnOnce() -> Result<(LaidOut<T>, Option<usize>)>,
    ) -> Result<Arc<KeptLayout<T>>> {
        let fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        let now = (fonts.registrations, policy);
        drop(fonts);
        let mut layouts = self.lock_kept_layouts();
        let last = slot(&mut layouts);
        match last {
            Slot::Kept(fonts, kept) if *fonts == now => return Ok(Arc::clone(kept)),
            Slot::Kept(..) => *last = Slot::Empty,
            Slot::Once(_) | Slot::Empty => {}
        }
        drop(layouts);
        let ((pages, aliases, report), registrations) = lay_out()?;
        Ok(Arc::new(KeptLayout {
            fonts: registrations.map(|count| (count, policy)),
            pages,
            aliases,
            report,
        }))
    }

    /// After a picture painted from `layout`: keeps it where the last picture was of the same state.
    pub(crate) fn keep<T>(&self, slot: SlotOf<T>, layout: Arc<KeptLayout<T>>) {
        let mut layouts = self.lock_kept_layouts();
        let last = slot(&mut layouts);
        *last = match (layout.fonts, &last) {
            (None, _) => Slot::Empty,
            (Some(fonts), Slot::Once(before) | Slot::Kept(before, _)) if *before == fonts => {
                Slot::Kept(fonts, layout)
            }
            (Some(fonts), _) => Slot::Once(fonts),
        };
    }

    pub(crate) fn forget<T>(&self, slot: SlotOf<T>) {
        *slot(&mut self.lock_kept_layouts()) = Slot::Empty;
    }

    fn lock_kept_layouts(&self) -> MutexGuard<'_, KeptLayouts> {
        let layouts = self.kept_layouts.lock();
        layouts.unwrap_or_else(PoisonError::into_inner)
    }
}

#[cfg(all(test, feature = "fonts-latin"))]
mod tests {
    use std::path::PathBuf;

    use serde_json::json;

    use super::*;
    use crate::{EditRequest, Error, PngTarget, RenderOptions, RenderedPage};

    const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
    const LIBERATION: &[u8] =
        include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

    fn open(path: &str) -> Document {
        let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
        Document::open(&std::fs::read(root.join(path)).unwrap()).unwrap()
    }

    fn documents() -> [Document; 3] {
        [
            "tests/corpus/fixtures/wordprocessingml-comprehensive.docx",
            "tests/corpus/fixtures/betteroffice-demo.docx",
            "../docx-edit/tests/fixtures/structured-export/principal.docx",
        ]
        .map(open)
    }

    fn picture(document: &Document, page: usize) -> Option<RenderedPage> {
        match document.render_png(PngTarget { page }, &RenderOptions::default()) {
            Ok(picture) => Some(picture),
            Err(Error::Render(error)) if error.ends_with("is out of range") => None,
            Err(error) => panic!("page {page}: {error}"),
        }
    }

    /// Every page, forwards, backwards and twice, is the picture a copy without a kept layout
    /// paints.
    fn assert_painted_as_anew(document: &Document, case: &str) -> usize {
        let anew: Vec<_> = (0..40)
            .map_while(|page| picture(&document.fork(), page))
            .collect();
        let forwards = 0..anew.len();
        for page in forwards.clone().chain(forwards.rev()).chain([0, 0]) {
            let painted = picture(document, page).unwrap();
            assert!(painted.bytes == anew[page].bytes, "{case} page {page}");
            assert_eq!(painted.substitutions, anew[page].substitutions, "{case}");
        }
        assert!(picture(document, anew.len()).is_none(), "{case}");
        anew.len()
    }

    #[test]
    fn pages_in_any_order_are_painted_as_anew() {
        let pages = documents().map(|document| assert_painted_as_anew(&document, "opened"));
        assert!(pages.iter().any(|pages| *pages > 2), "{pages:?}");
    }

    fn held<T>(document: &Document, slot: SlotOf<T>) -> Option<Arc<KeptLayout<T>>> {
        match slot(&mut document.lock_kept_layouts()) {
            Slot::Kept(_, kept) => Some(Arc::clone(kept)),
            Slot::Empty | Slot::Once(_) => None,
        }
    }

    fn assert_kept_from_the_second_picture_on<T>(document: &Document, slot: SlotOf<T>) {
        let no_page = || assert!(picture(document, 1_000).is_none());
        no_page();
        no_page();
        picture(document, 0).unwrap();
        no_page();
        assert!(held(document, slot).is_none());
        picture(document, 0).unwrap();
        let second = held(document, slot).unwrap();
        no_page();
        picture(document, 0).unwrap();
        assert!(Arc::ptr_eq(&second, &held(document, slot).unwrap()));
    }

    #[test]
    fn a_layout_is_kept_from_the_second_picture_on() {
        for mut document in documents() {
            assert_kept_from_the_second_picture_on(&document, KeptLayouts::model);
            for _ in 0..2 {
                document.model_mut();
                assert!(held(&document, KeptLayouts::model).is_none());
                assert_kept_from_the_second_picture_on(&document, KeptLayouts::saved);
            }
        }
    }

    #[test]
    fn two_pictures_begun_together_count_as_two() {
        let document = open("../docx-edit/tests/fixtures/page-fragments/pages.docx");
        let policy = FontPolicy::default();
        let layouts = [(); 2].map(|()| document.kept_model_layout(policy).unwrap());
        for layout in layouts {
            document.keep(KeptLayouts::model, layout);
        }
        assert!(held(&document, KeptLayouts::model).is_some());
    }

    #[test]
    fn a_layout_in_other_fonts_is_not_taken() {
        let twice = |document: &Document| {
            assert_eq!(
                picture(document, 0).unwrap().bytes,
                picture(document, 0).unwrap().bytes
            );
            held(document, KeptLayouts::model).unwrap()
        };
        for mut document in documents() {
            picture(&document, 0).unwrap();
            document
                .register_font("Garden", false, false, LIBERATION)
                .unwrap();
            picture(&document, 0).unwrap();
            assert!(held(&document, KeptLayouts::model).is_none());

            let kept = twice(&document);
            let strict = document.kept_model_layout(FontPolicy::Strict);
            assert!(strict.is_err() || !Arc::ptr_eq(&kept, &strict.unwrap()));

            let kept = twice(&document);
            document
                .register_font("Calibri", false, false, CARLITO)
                .unwrap();
            picture(&document, 0).unwrap();
            assert!(held(&document, KeptLayouts::model).is_none());
            assert!(!Arc::ptr_eq(&kept, &twice(&document)));
        }
    }

    #[test]
    fn a_change_between_two_pictures_is_in_the_second() {
        let mut document = open("../docx-edit/tests/fixtures/page-fragments/pages.docx");
        let opened = document.fork();
        let first = picture(&document, 0).unwrap().bytes;
        let plain = document.paragraphs().into_iter().find(|paragraph| {
            paragraph.para_id.is_some() && crate::get_paragraph_text(paragraph).len() > 20
        });
        let id = plain.unwrap().para_id.clone().unwrap();

        for text in ["A changed line", "And changed again"] {
            let before = picture(&document, 0).unwrap().bytes;
            document.replace_paragraph_text(&id, text).unwrap();
            assert!(picture(&document, 0).unwrap().bytes != before, "{text}");
            assert_painted_as_anew(&document, text);
        }

        let step = json!({
            "expectVersion": document.version().as_str(),
            "steps": [{
                "op": "insertText",
                "target": { "kind": "paragraph", "story": "body", "paraId": id },
                "at": "end",
                "text": " and more",
            }],
        });
        let before = picture(&document, 0).unwrap().bytes;
        let request = EditRequest::from_json(&step.to_string()).unwrap().unwrap();
        document.apply_edits(&request).unwrap().unwrap();
        assert!(picture(&document, 0).unwrap().bytes != before);
        assert_painted_as_anew(&document, "session edit");

        document.replace_state(&opened);
        for _ in 0..2 {
            assert!(picture(&document, 0).unwrap().bytes == first);
        }

        document.model_mut().body.content.truncate(1);
        assert_painted_as_anew(&document, "model");
    }

    #[test]
    fn a_font_between_two_pictures_is_in_the_second() {
        let document = open("tests/corpus/fixtures/wordprocessingml-comprehensive.docx");
        let [_, before] = [(); 2].map(|()| picture(&document, 0).unwrap().bytes);
        // A fork registers for every document it shares the fonts with.
        let mut fork = document.fork();
        fork.register_font("Calibri", false, false, LIBERATION)
            .unwrap();
        assert!(picture(&document, 0).unwrap().bytes != before);
        assert_painted_as_anew(&document, "font");
    }

    #[test]
    fn a_font_that_comes_while_a_layout_is_made_is_in_the_next() {
        let document = open("tests/corpus/fixtures/wordprocessingml-comprehensive.docx");
        let policy = FontPolicy::default();
        let lay_out = || {
            let laid_out = document.lay_out_model(policy);
            let mut fork = document.fork();
            fork.register_font("Calibri", false, false, CARLITO)
                .unwrap();
            laid_out
        };
        picture(&document, 0).unwrap();
        let layout = document.kept_layout(KeptLayouts::model, policy, lay_out);
        document.keep(KeptLayouts::model, layout.unwrap());
        let before = held(&document, KeptLayouts::model).unwrap();
        picture(&document, 0).unwrap();
        assert!(held(&document, KeptLayouts::model).is_none());
        picture(&document, 0).unwrap();
        let after = held(&document, KeptLayouts::model).unwrap();
        assert!(!Arc::ptr_eq(&before, &after));
        assert_painted_as_anew(&document, "font");
    }
}
