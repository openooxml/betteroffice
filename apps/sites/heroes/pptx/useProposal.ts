import { useCallback, useEffect, useRef, useState } from "react";
import type { PptxAsyncEditorApi, PptxCommandStore } from "@betteroffice/pptx-react";
import type { Proposal, ProposalEdit, SlideDisplayList } from "@betteroffice/pptx";
import { publishEditor } from "@/components/live/editors";
import { agent, note, posterEdits, type posterSelection } from "./proposal";

type Select = ReturnType<typeof posterSelection>["select"];

type Review = {
  proposal: Proposal;
  frame?: SlideDisplayList;
  original: string;
  ms: number;
  select: Select;
};

export function useProposal() {
  const live = useRef<PptxAsyncEditorApi | null>(null);
  const interrupted = useRef(false);
  const [commands, setCommands] = useState<PptxCommandStore | null>(null);
  const [failed, setFailed] = useState(false);
  const ready = !!commands || failed;
  const [preparing, setPreparing] = useState(true);
  const [edits, setEdits] = useState<ProposalEdit[]>();
  const [review, setReview] = useState<Review>();
  const [view, setView] = useState<"waiting" | "before" | "building" | "after" | "deck">("waiting");
  const [decision, setDecision] = useState<"Accepted" | "Rejected">();
  const [busy, setBusy] = useState(false);
  const [updates, setUpdates] = useState(0);
  const [error, setError] = useState("");

  useEffect(() => {
    if (decision && !live.current?.failure) live.current?.focus();
  }, [decision]);

  useEffect(() => {
    if (!ready || view !== "waiting") return;
    const timer = window.setTimeout(() => {
      setView((current) => current === "waiting" ? "building" : current);
    }, 1000);
    return () => window.clearTimeout(timer);
  }, [ready, view]);

  const skip = useCallback(() => {
    setView((current) => current === "waiting" || current === "building" ? "after" : current);
  }, []);

  const interrupt = useCallback(() => {
    interrupted.current = true;
    setView("deck");
  }, []);

  const onError = useCallback(() => {
    interrupt();
    if (live.current?.failure) {
      publishEditor("pptx", null);
      setCommands(null);
      setFailed(true);
      setPreparing(false);
      setReview(undefined);
      setError("The editor stopped. Save a recovery copy before starting again.");
    } else {
      setError("The editor could not complete that action.");
    }
  }, [interrupt]);

  const onReady = useCallback((api: PptxAsyncEditorApi, select: Select) => {
    live.current = api;
    publishEditor("pptx", api);
    setPreparing(true);
    setError("");
    setCommands(api.commands);
    const current = () => live.current === api && !api.failure;
    const propose = async () => {
      const deck = await api.handleAsync();
      if (!current() || interrupted.current) return;
      if (!(await deck.isProposalsAvailable())) throw new Error("Proposals are unavailable.");
      const snapshot = await deck.snapshot();
      const edits = posterEdits(snapshot);
      const version = await api.version();
      if (!current() || interrupted.current) return;
      await select(snapshot, "Arrow", version);
      if (!current() || interrupted.current) return;
      setEdits(edits);
      const start = performance.now();
      const proposal = await deck.propose(agent, note, edits);
      const pending = { proposal, ms: performance.now() - start, select, original: JSON.stringify(snapshot.slides[0]) };
      if (!current()) return;
      let frame: SlideDisplayList;
      try {
        frame = await deck.layoutProposalSlide(proposal.id, 0);
      } catch {
        if (current()) {
          setReview(pending);
          setError("Could not load the preview. Reject it to edit the slide.");
        }
        return;
      }
      if (!current()) return;
      setReview({ ...pending, frame });
    };
    void propose()
      .catch(() => {
        if (current() && !interrupted.current) setError("Could not propose changes. You can edit the original.");
      })
      .finally(() => {
        if (current()) setPreparing(false);
      });
    return () => {
      if (live.current !== api) return;
      live.current = null;
      publishEditor("pptx", null);
      setCommands(null);
      setFailed(false);
      setReview(undefined);
      setView("before");
      setError("The slide closed.");
    };
  }, []);

  const checkSlide = async (api: PptxAsyncEditorApi, pending: Review) => {
    const deck = await api.handleAsync();
    const version = await api.version();
    const snapshot = await deck.snapshot();
    if (live.current !== api || api.failure) return;
    if (JSON.stringify(snapshot.slides[0]) !== pending.original) {
      interrupt();
      setReview({ ...pending, frame: undefined });
      setError("Slide 1 changed. Reject the proposal to keep your edits.");
      return;
    }
    return { deck, version, snapshot };
  };

  const compare = async (next: "before" | "after") => {
    if (!review) return skip();
    const api = live.current;
    if (!api || busy) return;
    setBusy(true);
    setError("");
    try {
      const checked = await checkSlide(api, review);
      if (!checked) return;
      if (!(await review.select(checked.snapshot, "Arrow", checked.version))) {
        throw new Error("Selection refused");
      }
      if (live.current === api && !api.failure) setView(next);
    } catch {
      if (live.current === api && !api.failure) setError("Could not return to the arrow. Try again.");
    } finally {
      if (live.current === api) setBusy(false);
    }
  };

  const decide = async (accept: boolean) => {
    const api = live.current;
    if (!api || !review || busy || (accept && !review.frame)) return;
    setView((current) => current === "waiting" ? "before" : current === "building" ? "after" : current);
    setBusy(true);
    setError("");
    try {
      const { id } = review.proposal;
      if (accept) {
        const checked = await checkSlide(api, review);
        if (!checked) return;
        const { deck } = checked;
        const latest = await deck.previewProposal(id);
        const version = await api.version();
        if (live.current !== api || api.failure) return;
        if (latest.proposal.staleTargets.length || version !== checked.version) {
          interrupt();
          setReview({ ...review, frame: undefined });
          setError("The slide changed. Reject this proposal to keep your edits.");
          return;
        }
        const result = await deck.acceptProposal(id);
        if (!result.applied || result.proposalId !== id) throw new Error("Not applied");
        if (live.current !== api || api.failure) return;
        const selected = await api.version()
          .then((version) => review.select(result.snapshot, "Arrow", version))
          .catch(() => false);
        if (live.current === api && !api.failure && !selected) setError("Select the arrow on slide 1 to drag it.");
      } else {
        const deck = await api.handleAsync();
        if (live.current !== api) return;
        if (!(await deck.rejectProposal(id))) throw new Error("Not rejected");
      }
      if (live.current !== api || api.failure) return;
      setDecision(accept ? "Accepted" : "Rejected");
      setReview(undefined);
      setView("before");
    } catch {
      if (live.current === api && !api.failure) setError("Could not finish the review. Check the slide and try again.");
    } finally {
      if (live.current === api) setBusy(false);
    }
  };

  const download = async () => {
    const api = live.current;
    if (!api || busy) return;
    setBusy(true);
    setError("");
    try {
      const bytes = api.failure ? (await api.recoverySave()).bytes : await api.save();
      if (live.current !== api) return;
      const link = document.createElement("a");
      link.href = URL.createObjectURL(new Blob([bytes.slice()], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      }));
      link.download = api.failure ? "slide-me-recovered.pptx" : "slide-me.pptx";
      try {
        link.click();
        if (api.failure) setError("Recovery copy downloaded. It may be missing recent edits.");
      } finally {
        URL.revokeObjectURL(link.href);
      }
    } catch {
      if (live.current === api) {
        setError(api.failure ? "Could not recover the slide." : "Could not save the slide. Finish your edit and try again.");
      }
    } finally {
      if (live.current === api) setBusy(false);
    }
  };

  const onDocumentChange = useCallback(() => {
    interrupt();
    setUpdates((count) => count + 1);
  }, [interrupt]);
  const onPaint = useCallback(() => {
    setView((view) => view === "building" ? "after" : view);
  }, []);
  const onPaintError = useCallback(() => {
    interrupt();
    setReview((review) => review && { ...review, frame: undefined });
    setError("Could not draw the preview. Reject it to edit the original.");
  }, [interrupt]);

  return {
    ready, commands, failed, preparing, review, edits, view, compare, skip, updates, decision, busy, error, setError,
    interrupt, onReady, decide, download, onError, onDocumentChange, onPaint, onPaintError,
  };
}
