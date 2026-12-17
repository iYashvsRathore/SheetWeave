import { useEffect, useId, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';

export interface MenuItem {
  readonly label: string;
  readonly onSelect: () => void;
  readonly disabled?: boolean;
  /** Radio items show a check and use `menuitemradio`. */
  readonly checked?: boolean;
  /** Draws a divider above the item. */
  readonly separator?: boolean;
  /** A small heading above the item, for the Theme group. */
  readonly heading?: string;
}

export interface MenuProps {
  readonly label: ReactNode;
  readonly ariaLabel?: string;
  readonly title?: string;
  readonly className?: string;
  readonly items: readonly MenuItem[];
}

/** A button that opens a keyboard-operable menu (Arrow keys, Enter, Escape). */
export function Menu(props: MenuProps): ReactNode {
  const { label, ariaLabel, title, className, items } = props;
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLSpanElement>(null);
  const button = useRef<HTMLButtonElement>(null);
  const id = useId();

  useEffect(() => {
    if (!open) {
      return undefined;
    }
    const close = (event: MouseEvent): void => {
      if (root.current !== null && !root.current.contains(event.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', close);
    return () => {
      document.removeEventListener('mousedown', close);
    };
  }, [open]);

  useEffect(() => {
    if (open) {
      root.current?.querySelector<HTMLButtonElement>('[role^="menuitem"]:not([disabled])')?.focus();
    }
  }, [open]);

  const move = (event: KeyboardEvent, delta: number): void => {
    const entries = [...(root.current?.querySelectorAll<HTMLButtonElement>('[role^="menuitem"]:not([disabled])') ?? [])];
    const at = entries.indexOf(document.activeElement as HTMLButtonElement);
    entries[(at + delta + entries.length) % entries.length]?.focus();
    event.preventDefault();
  };

  const onKeyDown = (event: KeyboardEvent): void => {
    if (event.key === 'Escape' && open) {
      setOpen(false);
      button.current?.focus();
      event.stopPropagation();
    } else if (event.key === 'ArrowDown') {
      if (open) {
        move(event, 1);
      } else {
        setOpen(true);
        event.preventDefault();
      }
    } else if (event.key === 'ArrowUp' && open) {
      move(event, -1);
    }
  };

  return (
    <span className="menu-root" ref={root} onKeyDown={onKeyDown}>
      <button
        ref={button}
        type="button"
        className={className}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        aria-label={ariaLabel}
        title={title}
        onClick={() => {
          setOpen(!open);
        }}
      >
        {label}
      </button>
      {open ? (
        <div className="popup" role="menu" id={id}>
          {items.map((item) => (
            <div key={item.label} role="none">
              {item.heading === undefined ? null : <div className="popup-heading">{item.heading}</div>}
              {item.separator === true ? <hr /> : null}
              <button
                type="button"
                role={item.checked === undefined ? 'menuitem' : 'menuitemradio'}
                aria-checked={item.checked}
                disabled={item.disabled}
                className="popup-item"
                onClick={() => {
                  setOpen(false);
                  button.current?.focus();
                  item.onSelect();
                }}
              >
                <span className="check" aria-hidden="true">
                  {item.checked === true ? '✓' : ''}
                </span>
                {item.label}
              </button>
            </div>
          ))}
        </div>
      ) : null}
    </span>
  );
}
