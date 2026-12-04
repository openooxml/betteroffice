use std::fmt;

use crate::{CellAddress, CellRef, SheetId};

#[derive(Debug)]
#[non_exhaustive]
pub enum Error {
    #[cfg(feature = "fonts")]
    FontSource(betteroffice_fonts::FontError),
    Package(String),
    CollaborativeState(String),
    InvalidClientId {
        client_id: u64,
        max: u64,
    },
    ClientIdConflict(u64),
    InvalidStateVector(String),
    InvalidUpdate(String),
    CollaborationDataTooLarge {
        bytes: usize,
        max: usize,
    },
    CollaborationPendingUpdatesTooMany {
        updates: usize,
        max: usize,
    },
    NotCollaborative,
    CollaborativeStructureOperation,
    /// A collaborative `AddSheet` anywhere but the end of the workbook.
    CollaborativeSheetPosition,
    /// An undo that would remove an added sheet still holding anything the add
    /// did not write, such as another collaborator's edit. The workbook is
    /// unchanged and the next undo reaches the step before it.
    CollaborativeUndoRefused,
    CollaborativeStructureChanged,
    Spreadsheet(xlsx_parse::ParseError),
    Operation(xlsx_ops::OpError),
    NoSheets,
    DuplicatePart(String),
    SheetOutOfRange(SheetId),
    CellOutOfRange(CellRef),
    InvalidOperation(String),
    /// A user edit sheet protection refuses: input into a locked cell, or formatting or
    /// moving objects on a protected sheet that does not allow it. The workbook is unchanged.
    LockedTarget(String),
    /// A JSON request that does not decode to the request type.
    InvalidRequest(String),
    /// A stored `SetChartAnchor` named a frame that no longer holds the chart
    /// part and anchor it was recorded against, so its drawing changed under
    /// it. Distinct from a malformed op: the replay should be dropped, not the
    /// batch abandoned.
    ChartFrameShifted {
        frame: String,
    },
    ProposalNotFound(String),
    StaleProposal(Vec<CellAddress>),
    RangeTooLarge {
        rows: u64,
        cols: u64,
        max: u64,
    },
    InvalidViewport,
    /// A face supplied for one export that cannot paint.
    FontUnavailable {
        family: String,
    },
    DisplayTooLarge {
        cells: u64,
        max: u64,
    },
    DisplayList(xlsx_render::RenderError),
    /// A recovery checkpoint that would encode more than the capture budget;
    /// the workbook is unchanged and a later, smaller capture can succeed.
    RecoveryCheckpointTooLarge {
        bytes: usize,
        max: usize,
    },
    InvalidScale(f32),
    RenderTooLarge {
        width: u32,
        height: u32,
        max: u32,
    },
    RenderAreaTooLarge {
        width: u32,
        height: u32,
        max_pixels: u64,
    },
    Raster(String),
    /// A change reference this format cannot resolve to a before and after state.
    UnsupportedChange(String),
    /// A batch the workbook refuses, so it has no after state to render.
    ChangeRefused(Box<crate::EditRefusal>),
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            #[cfg(feature = "fonts")]
            Self::FontSource(error) => error.fmt(f),
            Self::Package(error) => f.write_str(error),
            Self::CollaborativeState(error) => {
                write!(f, "invalid collaborative workbook state: {error}")
            }
            Self::InvalidClientId { client_id, max } => {
                write!(f, "collaboration client ID {client_id} exceeds {max}")
            }
            Self::ClientIdConflict(client_id) => write!(
                f,
                "collaboration client ID {client_id} conflicts with the workbook bootstrap ID"
            ),
            Self::InvalidStateVector(error) => write!(f, "invalid Yrs v1 state vector: {error}"),
            Self::InvalidUpdate(error) => write!(f, "invalid Yrs v1 update: {error}"),
            Self::CollaborationDataTooLarge { bytes, max } => write!(
                f,
                "collaboration payload is {bytes} bytes, exceeds the {max}-byte limit"
            ),
            Self::CollaborationPendingUpdatesTooMany { updates, max } => write!(
                f,
                "collaboration has {updates} unresolved updates, exceeds the {max}-update limit"
            ),
            Self::NotCollaborative => {
                f.write_str("remote updates require a collaborative workbook")
            }
            Self::CollaborativeStructureOperation => {
                f.write_str("structural operations are unavailable in collaborative mode")
            }
            Self::CollaborativeSheetPosition => {
                f.write_str("collaborative sheets can only be added at the end of the workbook")
            }
            Self::CollaborativeUndoRefused => {
                f.write_str("undo would remove a sheet that holds collaborators' edits")
            }
            Self::CollaborativeStructureChanged => {
                f.write_str("remote update changes the frozen workbook structure")
            }
            Self::Spreadsheet(error) => error.fmt(f),
            Self::Operation(error) => error.fmt(f),
            Self::NoSheets => f.write_str("workbook has no sheets"),
            Self::DuplicatePart(name) => write!(f, "duplicate package part: {name}"),
            Self::SheetOutOfRange(sheet) => write!(f, "sheet {} out of range", sheet.0),
            Self::CellOutOfRange(cell) => write!(
                f,
                "cell row {}, column {} is out of range",
                u64::from(cell.row) + 1,
                u64::from(cell.col) + 1
            ),
            Self::InvalidOperation(message) => f.write_str(message),
            Self::LockedTarget(message) => f.write_str(message),
            Self::InvalidRequest(message) => write!(f, "malformed request: {message}"),
            Self::ChartFrameShifted { frame } => write!(
                f,
                "chart frame {frame} does not hold the chart part and anchor this op was recorded against; its drawing has changed"
            ),
            Self::ProposalNotFound(id) => write!(f, "no proposal {id}"),
            Self::StaleProposal(cells) => {
                let cells = cells
                    .iter()
                    .map(|address| address.cell.to_a1())
                    .collect::<Vec<_>>()
                    .join(", ");
                write!(f, "stale: {cells}")
            }
            Self::RangeTooLarge { rows, cols, max } => {
                write!(f, "range {rows}x{cols} exceeds the {max}-cell copy cap")
            }
            Self::InvalidViewport => f.write_str("viewport must have finite positive dimensions"),
            Self::FontUnavailable { family } => write!(f, "png-font-unavailable: {family}"),
            Self::DisplayTooLarge { cells, max } => write!(
                f,
                "requested viewport spans {cells} cells, exceeds the {max}-cell display-list cap"
            ),
            Self::DisplayList(error) => error.fmt(f),
            Self::RecoveryCheckpointTooLarge { bytes, max } => write!(
                f,
                "recovery checkpoint needs at least {bytes} bytes, exceeds the {max}-byte capture budget"
            ),
            Self::InvalidScale(scale) => {
                write!(f, "scale must be a positive number, got {scale}")
            }
            Self::RenderTooLarge { width, height, max } => write!(
                f,
                "requested render is {width}x{height}px, exceeds the {max}px per-side cap; narrow the range or lower scale"
            ),
            Self::RenderAreaTooLarge {
                width,
                height,
                max_pixels,
            } => write!(
                f,
                "requested render is {width}x{height}px, exceeds the {max_pixels}-pixel allocation cap; narrow the range or lower scale"
            ),
            Self::Raster(error) | Self::UnsupportedChange(error) => f.write_str(error),
            Self::ChangeRefused(refusal) => f.write_str(&refusal.failure.message),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            #[cfg(feature = "fonts")]
            Self::FontSource(error) => Some(error),
            Self::Spreadsheet(error) => Some(error),
            Self::Operation(error) => Some(error),
            Self::DisplayList(error) => Some(error),
            _ => None,
        }
    }
}

impl From<xlsx_parse::ParseError> for Error {
    fn from(error: xlsx_parse::ParseError) -> Self {
        Self::Spreadsheet(error)
    }
}

impl From<xlsx_ops::OpError> for Error {
    fn from(error: xlsx_ops::OpError) -> Self {
        Self::Operation(error)
    }
}

impl From<xlsx_render::RenderError> for Error {
    fn from(error: xlsx_render::RenderError) -> Self {
        Self::DisplayList(error)
    }
}

#[cfg(feature = "fonts")]
impl From<betteroffice_fonts::FontError> for Error {
    fn from(error: betteroffice_fonts::FontError) -> Self {
        Self::FontSource(error)
    }
}
