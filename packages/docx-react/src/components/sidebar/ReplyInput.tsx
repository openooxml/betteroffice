import { useState } from 'react';
import { useTranslation } from '../../i18n';

export interface ReplyInputProps {
  /** `false` when the reply was not added; its text then stays. */
  onSubmit: (text: string) => void | Promise<boolean>;
}

export function ReplyInput({ onSubmit }: ReplyInputProps) {
  const [active, setActive] = useState(false);
  const [text, setText] = useState('');
  const [pending, setPending] = useState(false);
  const { t } = useTranslation();

  if (!active) {
    return (
      <div className="docx-review-composer" onClick={(e) => e.stopPropagation()}>
        <input
          key="idle"
          readOnly
          className="docx-review-input"
          onMouseDown={(e) => e.stopPropagation()}
          onClick={(e) => {
            e.stopPropagation();
            setActive(true);
          }}
          placeholder={t('comments.replyPlaceholder')}
        />
      </div>
    );
  }

  const trimmed = text.trim();
  const submit = async () => {
    if (pending) return;
    setPending(true);
    try {
      if (trimmed && (await onSubmit(trimmed)) === false) return;
      setText('');
      setActive(false);
    } catch (error) {
      console.error('[DocxEditor] reply failed', error);
    } finally {
      setPending(false);
    }
  };
  /** Closes the box; a reply on its way keeps its text in case it is refused. */
  const close = () => {
    setActive(false);
    if (!pending) setText('');
  };

  return (
    <div className="docx-review-composer" data-active="true" onClick={(e) => e.stopPropagation()}>
      <input
        key="edit"
        ref={(el) => el?.focus({ preventScroll: true })}
        type="text"
        className="docx-review-input"
        value={text}
        readOnly={pending}
        onChange={(e) => setText(e.target.value)}
        onMouseDown={(e) => e.stopPropagation()}
        onKeyDown={(e) => {
          e.stopPropagation();
          if (e.key === 'Enter') {
            e.preventDefault();
            void submit();
          }
          if (e.key === 'Escape') {
            close();
          }
        }}
        placeholder={t('comments.replyPlaceholder')}
      />
      <div className="docx-review-composer__actions">
        <button
          type="button"
          className="docx-review-button"
          onClick={(e) => {
            e.stopPropagation();
            close();
          }}
        >
          {t('common.cancel')}
        </button>
        <button
          type="button"
          className="docx-review-button docx-review-button--primary"
          onClick={(e) => {
            e.stopPropagation();
            void submit();
          }}
          disabled={!trimmed || pending}
        >
          {t('common.reply')}
        </button>
      </div>
    </div>
  );
}
