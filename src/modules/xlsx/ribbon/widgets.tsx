import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type CSSProperties,
  type ReactNode,
} from "react";
import { createPortal } from "react-dom";
import { ChevronDown } from "lucide-react";
import { COLOR_PALETTE, normalizeHex } from "@/modules/xlsx/ribbon/ribbonUtils";

/** Keeps focus on the Univer canvas / cell editor when a ribbon control is pressed. */
const keepFocus = (e: { preventDefault(): void }) => e.preventDefault();

/* --------------------------------- layout --------------------------------- */

export function RibbonGroup({
  label,
  children,
}: {
  label: string;
  children: ReactNode;
}) {
  return (
    <div className="vn-xr-group" role="group" aria-label={label}>
      <div className="vn-xr-group-body">{children}</div>
      <div className="vn-xr-group-label">{label}</div>
    </div>
  );
}

export function Row({ children }: { children: ReactNode }) {
  return <div className="vn-xr-row">{children}</div>;
}

export function Rows({ children }: { children: ReactNode }) {
  return <div className="vn-xr-rows">{children}</div>;
}

export function Sep() {
  return <span className="vn-xr-sep" aria-hidden="true" />;
}

/* --------------------------------- buttons -------------------------------- */

interface ButtonProps {
  icon: ReactNode;
  label?: string;
  title: string;
  onClick?: () => void;
  active?: boolean;
  disabled?: boolean;
  large?: boolean;
}

export function ToolButton({ icon, label, title, onClick, active, disabled, large }: ButtonProps) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      aria-pressed={active === undefined ? undefined : active}
      disabled={disabled}
      onMouseDown={keepFocus}
      onClick={onClick}
      className={`vn-xr-btn${large ? " large" : ""}${active ? " is-active" : ""}`}
    >
      <span className="vn-xr-btn-icon">{icon}</span>
      {label && <span className="vn-xr-btn-label">{label}</span>}
    </button>
  );
}

/* ---------------------------- floating menu base --------------------------- */

interface FloatingProps {
  anchor: HTMLElement | null;
  onClose: () => void;
  children: ReactNode;
  className?: string;
}

function Floating({ anchor, onClose, children, className }: FloatingProps) {
  const ref = useRef<HTMLDivElement | null>(null);
  const [style, setStyle] = useState<CSSProperties>({ visibility: "hidden" });

  useLayoutEffect(() => {
    if (!anchor || !ref.current) return;
    const a = anchor.getBoundingClientRect();
    const m = ref.current.getBoundingClientRect();
    let left = a.left;
    let top = a.bottom + 2;
    if (left + m.width > window.innerWidth - 8) left = Math.max(8, window.innerWidth - m.width - 8);
    if (top + m.height > window.innerHeight - 8) {
      top = Math.max(8, a.top - m.height - 2);
    }
    setStyle({ left, top, visibility: "visible" });
  }, [anchor]);

  useEffect(() => {
    const onPointer = (e: PointerEvent) => {
      const target = e.target as Node;
      if (ref.current?.contains(target)) return;
      if (anchor?.contains(target)) return;
      onClose();
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("pointerdown", onPointer, true);
    window.addEventListener("keydown", onKey, true);
    window.addEventListener("resize", onClose);
    window.addEventListener("blur", onClose);
    return () => {
      window.removeEventListener("pointerdown", onPointer, true);
      window.removeEventListener("keydown", onKey, true);
      window.removeEventListener("resize", onClose);
      window.removeEventListener("blur", onClose);
    };
  }, [anchor, onClose]);

  return createPortal(
    <div
      ref={ref}
      style={{ position: "fixed", ...style }}
      className={`vn-xr-floating ${className ?? ""}`}
      onMouseDown={keepFocus}
    >
      {children}
    </div>,
    document.body
  );
}

/* ----------------------------------- menu --------------------------------- */

export interface MenuItem {
  id: string;
  label?: string;
  onSelect?: () => void;
  disabled?: boolean;
  checked?: boolean;
  icon?: ReactNode;
  hint?: string;
  separator?: boolean;
}

function MenuList({ items, close }: { items: MenuItem[]; close: () => void }) {
  return (
    <ul className="vn-xr-menu" role="menu">
      {items.map((item) =>
        item.separator ? (
          <li key={item.id} className="vn-xr-menu-sep" role="separator" />
        ) : (
          <li key={item.id} role="none">
            <button
              type="button"
              role="menuitem"
              disabled={item.disabled}
              className={`vn-xr-menu-item${item.checked ? " is-checked" : ""}`}
              onMouseDown={keepFocus}
              onClick={() => {
                close();
                item.onSelect?.();
              }}
            >
              <span className="vn-xr-menu-icon">{item.icon}</span>
              <span className="vn-xr-menu-text">{item.label}</span>
              {item.hint && <span className="vn-xr-menu-hint">{item.hint}</span>}
              {item.checked && <span className="vn-xr-menu-check">✓</span>}
            </button>
          </li>
        )
      )}
    </ul>
  );
}

interface MenuButtonProps {
  icon: ReactNode;
  label?: string;
  title: string;
  items: MenuItem[];
  large?: boolean;
  /** Split button: the main part runs this, the caret opens the menu. */
  onMain?: () => void;
  active?: boolean;
  disabled?: boolean;
}

export function MenuButton({
  icon,
  label,
  title,
  items,
  large,
  onMain,
  active,
  disabled,
}: MenuButtonProps) {
  const [open, setOpen] = useState(false);
  const caretRef = useRef<HTMLButtonElement | null>(null);
  const wrapRef = useRef<HTMLDivElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  const anchor = onMain ? wrapRef.current : caretRef.current;

  if (!onMain) {
    return (
      <>
        <button
          ref={caretRef}
          type="button"
          title={title}
          aria-label={title}
          aria-haspopup="menu"
          aria-expanded={open}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => setOpen((v) => !v)}
          className={`vn-xr-btn has-caret${large ? " large" : ""}${active ? " is-active" : ""}`}
        >
          <span className="vn-xr-btn-icon">{icon}</span>
          {label && <span className="vn-xr-btn-label">{label}</span>}
          <ChevronDown className="vn-xr-caret" />
        </button>
        {open && (
          <Floating anchor={anchor} onClose={close}>
            <MenuList items={items} close={close} />
          </Floating>
        )}
      </>
    );
  }

  return (
    <>
      <div ref={wrapRef} className={`vn-xr-split${large ? " large" : ""}`}>
        <button
          type="button"
          title={title}
          aria-label={title}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={onMain}
          className={`vn-xr-btn split-main${large ? " large" : ""}${active ? " is-active" : ""}`}
        >
          <span className="vn-xr-btn-icon">{icon}</span>
          {label && <span className="vn-xr-btn-label">{label}</span>}
        </button>
        <button
          ref={caretRef}
          type="button"
          title={title}
          aria-label={title}
          aria-haspopup="menu"
          aria-expanded={open}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => setOpen((v) => !v)}
          className="vn-xr-btn split-caret"
        >
          <ChevronDown className="vn-xr-caret" />
        </button>
      </div>
      {open && (
        <Floating anchor={anchor} onClose={close}>
          <MenuList items={items} close={close} />
        </Floating>
      )}
    </>
  );
}

/* ---------------------------------- colours -------------------------------- */

interface ColorButtonProps {
  icon: ReactNode;
  title: string;
  color: string | null;
  /** label of the "no colour" entry */
  noneLabel: string;
  onPick: (hex: string | null) => void;
  customLabel: string;
}

export function ColorButton({
  icon,
  title,
  color,
  noneLabel,
  onPick,
  customLabel,
}: ColorButtonProps) {
  const [open, setOpen] = useState(false);
  const [last, setLast] = useState<string | null>(normalizeHex(color));
  const wrapRef = useRef<HTMLDivElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  const swatch = last ?? "#FFFFFF";

  const pick = (hex: string | null) => {
    setLast(hex);
    onPick(hex);
    close();
  };

  return (
    <>
      <div ref={wrapRef} className="vn-xr-split">
        <button
          type="button"
          title={title}
          aria-label={title}
          onMouseDown={keepFocus}
          onClick={() => onPick(last)}
          className="vn-xr-btn split-main"
        >
          <span className="vn-xr-btn-icon vn-xr-colored">
            {icon}
            <i style={{ background: swatch }} />
          </span>
        </button>
        <button
          type="button"
          title={title}
          aria-label={title}
          aria-haspopup="dialog"
          aria-expanded={open}
          onMouseDown={keepFocus}
          onClick={() => setOpen((v) => !v)}
          className="vn-xr-btn split-caret"
        >
          <ChevronDown className="vn-xr-caret" />
        </button>
      </div>
      {open && (
        <Floating anchor={wrapRef.current} onClose={close}>
          <div className="vn-xr-palette">
            <button type="button" className="vn-xr-palette-none" onClick={() => pick(null)}>
              <span className="vn-xr-palette-none-box" />
              {noneLabel}
            </button>
            {COLOR_PALETTE.map((row, r) => (
              <div key={r} className="vn-xr-palette-row">
                {row.map((hex) => (
                  <button
                    key={hex}
                    type="button"
                    title={hex}
                    aria-label={hex}
                    className={`vn-xr-swatch${last === hex ? " is-active" : ""}`}
                    style={{ background: hex }}
                    onClick={() => pick(hex)}
                  />
                ))}
              </div>
            ))}
            <label className="vn-xr-palette-custom">
              <span>{customLabel}</span>
              <input
                type="color"
                value={swatch}
                onChange={(e) => {
                  setLast(e.target.value.toUpperCase());
                }}
                onBlur={(e) => pick(e.target.value.toUpperCase())}
              />
            </label>
          </div>
        </Floating>
      )}
    </>
  );
}

/* --------------------------------- combo box ------------------------------- */

interface ComboProps {
  value: string;
  options: readonly string[];
  title: string;
  width: number;
  onCommit: (value: string) => void;
}

/** Editable input + native datalist: commits on Enter, blur-after-edit or list pick. */
export function Combo({ value, options, title, width, onCommit }: ComboProps) {
  const [draft, setDraft] = useState(value);
  const [dirty, setDirty] = useState(false);
  const listId = useRef(`vn-xr-list-${Math.random().toString(36).slice(2, 8)}`).current;

  useEffect(() => {
    if (!dirty) setDraft(value);
  }, [value, dirty]);

  const commit = (text: string) => {
    setDirty(false);
    if (text.trim() && text !== value) onCommit(text.trim());
    else setDraft(value);
  };

  return (
    <>
      <input
        className="vn-xr-combo"
        style={{ width }}
        title={title}
        aria-label={title}
        list={listId}
        value={draft}
        onChange={(e) => {
          setDraft(e.target.value);
          setDirty(true);
          // picking from the datalist fires onChange with an exact option
          if (options.includes(e.target.value)) commit(e.target.value);
        }}
        onKeyDown={(e) => {
          if (e.key === "Enter") {
            e.preventDefault();
            commit(draft);
          } else if (e.key === "Escape") {
            setDirty(false);
            setDraft(value);
          }
        }}
        onBlur={() => dirty && commit(draft)}
        onFocus={(e) => e.currentTarget.select()}
      />
      <datalist id={listId}>
        {options.map((o) => (
          <option key={o} value={o} />
        ))}
      </datalist>
    </>
  );
}
