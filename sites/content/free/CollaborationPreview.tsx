import type { ReactNode } from "react";

export function CollaborationPreview({ children, action, hint }: {
  children: ReactNode;
  action?: ReactNode;
  hint?: string;
}) {
  return (
    <div className="min-w-0 border border-line bg-surface">
      <div aria-hidden="true" className="grid grid-cols-1 gap-px bg-line md:grid-cols-2">
        {children}
      </div>
      {action && (
        <div className="flex flex-wrap items-center gap-x-5 gap-y-2 border-t border-line p-3 sm:px-5">
          {action}
          <span className="text-sm text-ink">{hint}</span>
        </div>
      )}
    </div>
  );
}

export const startStyle = "inline-flex min-h-11 cursor-pointer items-center justify-center bg-fg px-4 py-2 text-sm font-[560] text-bg disabled:cursor-progress";
