import { useCallback, useEffect, useRef } from 'react';
import { toast } from 'sonner';

/** The notice after a failed save; {@link clear} takes it away once it no longer holds. */
export function useFailedSaveNotice() {
  const shown = useRef<string | number | null>(null);
  const clear = useCallback(() => {
    if (shown.current !== null) toast.dismiss(shown.current);
    shown.current = null;
  }, []);
  const show = useCallback((text: string) => {
    clear();
    shown.current = toast(text, { duration: 10_000 });
  }, [clear]);
  useEffect(() => clear, [clear]);
  return { show, clear };
}
