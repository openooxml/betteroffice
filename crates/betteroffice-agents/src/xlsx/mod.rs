#[cfg(feature = "raster")]
use std::sync::Mutex;

use betteroffice_xlsx::Workbook;

use crate::Result;

#[cfg(feature = "raster")]
mod render_around;

#[cfg(feature = "raster")]
pub use render_around::{Anchor, Margin, RenderAround, RenderedArea};

pub struct XlsxAgentWorkbook {
    #[cfg(feature = "raster")]
    catalog: Mutex<render_around::SheetCatalog>,
    workbook: Workbook,
}

pub fn open_xlsx(bytes: &[u8]) -> Result<XlsxAgentWorkbook> {
    Ok(attach_xlsx(Workbook::open(bytes)?))
}

pub fn attach_xlsx(workbook: Workbook) -> XlsxAgentWorkbook {
    XlsxAgentWorkbook {
        #[cfg(feature = "raster")]
        catalog: Mutex::new(render_around::SheetCatalog::new(&workbook)),
        workbook,
    }
}

impl XlsxAgentWorkbook {
    pub fn workbook(&self) -> &Workbook {
        &self.workbook
    }

    pub fn workbook_mut(&mut self) -> &mut Workbook {
        &mut self.workbook
    }

    pub fn into_workbook(self) -> Workbook {
        self.workbook
    }
}
