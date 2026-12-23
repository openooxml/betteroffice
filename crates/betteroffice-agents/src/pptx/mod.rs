use std::sync::{Mutex, PoisonError};

use betteroffice_pptx::Presentation;

use crate::Result;

mod anchor;
#[cfg(feature = "raster")]
mod check;
#[cfg(feature = "raster")]
mod labels;
mod proposals;
mod reading;
#[cfg(feature = "raster")]
mod render_around;
#[cfg(feature = "raster")]
mod render_change;

pub use anchor::Anchor;
#[cfg(feature = "raster")]
pub use labels::*;
pub use proposals::*;
pub use reading::*;

pub struct PptxAgentPresentation {
    presentation: Presentation,
    proposals: crate::proposals::Store<ProposalChange>,
    reading: Mutex<reading::Cache>,
}

pub fn open_pptx(bytes: &[u8]) -> Result<PptxAgentPresentation> {
    Ok(attach_pptx(Presentation::open(bytes)?))
}

pub fn attach_pptx(presentation: Presentation) -> PptxAgentPresentation {
    PptxAgentPresentation {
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
