use std::sync::{Mutex, PoisonError};

use betteroffice_pptx::Presentation;

use crate::Result;
use crate::checkpoint::Checkpoints;
use crate::handles::Handles;

mod anchor;
mod attribution;
mod changes;
#[cfg(feature = "raster")]
mod check;
mod checkpoint;
mod comments;
mod compare;
mod dry_run;
#[cfg(feature = "raster")]
mod labels;
mod list;
mod proposals;
mod reading;
#[cfg(feature = "raster")]
mod render_around;
#[cfg(feature = "raster")]
mod render_change;

pub use anchor::Anchor;
pub use comments::{CommentPlace, NewComment};
pub use compare::Comparison;
pub use dry_run::DryRun;
#[cfg(feature = "raster")]
pub use labels::*;
pub use list::*;
pub use proposals::*;
pub use reading::*;

pub struct PptxAgentPresentation {
    checkpoints: Checkpoints<checkpoint::State>,
    marks: Mutex<comments::Marks>,
    matches: Handles<proposals::Found>,
    presentation: Presentation,
    proposals: crate::proposals::Store<ProposalChange>,
    reading: Mutex<reading::Cache>,
}

pub fn open_pptx(bytes: &[u8]) -> Result<PptxAgentPresentation> {
    let opened = attach_pptx(Presentation::open(bytes)?);
    let marks = comments::Marks::read(opened.presentation.package(), bytes);
    Ok(PptxAgentPresentation {
        marks: Mutex::new(marks),
        ..opened
    })
}

pub fn attach_pptx(presentation: Presentation) -> PptxAgentPresentation {
    PptxAgentPresentation {
        checkpoints: Default::default(),
        marks: Default::default(),
        matches: Handles::of_one_document("match"),
        presentation,
        proposals: Default::default(),
        reading: Default::default(),
    }
}

impl PptxAgentPresentation {
    pub fn presentation(&self) -> &Presentation {
        &self.presentation
    }

    pub fn presentation_mut(&mut self) -> &mut Presentation {
        let reading = self
            .reading
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner);
        reading.index = None;
        &mut self.presentation
    }

    pub fn into_presentation(self) -> Presentation {
        self.presentation
    }
}
