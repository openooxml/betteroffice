use betteroffice_pptx::Presentation;

use crate::Result;

#[cfg(feature = "raster")]
mod render_around;

#[cfg(feature = "raster")]
pub use render_around::Anchor;

pub struct PptxAgentPresentation {
    presentation: Presentation,
}

pub fn open_pptx(bytes: &[u8]) -> Result<PptxAgentPresentation> {
    Ok(attach_pptx(Presentation::open(bytes)?))
}

pub fn attach_pptx(presentation: Presentation) -> PptxAgentPresentation {
    PptxAgentPresentation { presentation }
}

impl PptxAgentPresentation {
    pub fn presentation(&self) -> &Presentation {
        &self.presentation
    }

    pub fn presentation_mut(&mut self) -> &mut Presentation {
        &mut self.presentation
    }

    pub fn into_presentation(self) -> Presentation {
        self.presentation
    }
}
