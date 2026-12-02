use serde::Serialize;

/// The error code of an acceptance refused because the proposal's targets changed.
pub const STALE_PROPOSAL_CODE: &str = "staleProposal";

/// Allocates proposal ids `p1`, `p2`, ... for one store; ids are never reused.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct ProposalIds {
    last: u64,
}

impl ProposalIds {
    /// Continues after the `last` id a store already allocated.
    pub fn after(last: u64) -> Self {
        Self { last }
    }

    /// The number of the last id allocated, 0 before any.
    pub fn last(&self) -> u64 {
        self.last
    }

    pub fn allocate(&mut self) -> String {
        self.last += 1;
        format!("p{}", self.last)
    }
}

/// No fields beside the code and targets of a [`StaleProposal`].
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Serialize)]
pub struct NoDetail {}

/// The `staleProposal` error body: the code, a format's `detail` fields, then the stale targets.
#[derive(Clone, Debug, PartialEq, Serialize)]
pub struct StaleProposal<Target, Detail = NoDetail> {
    code: &'static str,
    #[serde(flatten)]
    pub detail: Detail,
    pub targets: Vec<Target>,
}

impl<Target, Detail> StaleProposal<Target, Detail> {
    pub fn new(detail: Detail, targets: Vec<Target>) -> Self {
        Self {
            code: STALE_PROPOSAL_CODE,
            detail,
            targets,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ids_continue_after_the_last() {
        let mut ids = ProposalIds::default();
        assert_eq!(ids.allocate(), "p1");
        assert_eq!(ids.allocate(), "p2");
        let mut resumed = ProposalIds::after(ids.last());
        assert_eq!(resumed.allocate(), "p3");
    }

    #[test]
    fn stale_bodies_put_detail_between_code_and_targets() {
        #[derive(Serialize)]
        struct Detail {
            message: &'static str,
        }
        assert_eq!(
            serde_json::to_string(&StaleProposal::new(NoDetail::default(), vec!["s1"])).unwrap(),
            r#"{"code":"staleProposal","targets":["s1"]}"#
        );
        assert_eq!(
            serde_json::to_string(&StaleProposal::new(Detail { message: "m" }, vec![1])).unwrap(),
            r#"{"code":"staleProposal","message":"m","targets":[1]}"#
        );
    }
}
