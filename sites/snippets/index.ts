export const SNIPPETS = {
  "docx/suggest-change": () => import("./docx/suggest-change"),
  "docx/add-comment": () => import("./docx/add-comment"),
  "docx/agent-proposal": () => import("./docx/agent-proposal"),
  "xlsx/agent-proposal": () => import("./xlsx/agent-proposal"),
  "xlsx/edit-receipt": () => import("./xlsx/edit-receipt"),
  "xlsx/monthly-profit": () => import("./xlsx/monthly-profit"),
  "pptx/agent-proposal": () => import("./pptx/agent-proposal"),
  "pptx/comment-thread": () => import("./pptx/comment-thread"),
  "pptx/plot-data": () => import("./pptx/plot-data"),
};

export type SnippetId = keyof typeof SNIPPETS;
