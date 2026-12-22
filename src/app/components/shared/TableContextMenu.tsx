import React, { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { LucideIcon } from "lucide-react";

export interface TableMenuItem {
  label: string;
  icon: LucideIcon;
  onSelect: () => void;
  tone?: "danger" | "accent";
}

interface TableContextMenuProps {
  x: number;
  y: number;
  /** Items a table cannot run are left out; an empty group is not drawn. */
  groups: (TableMenuItem | false | null | undefined)[][];
  /** Why rows cannot be edited right now, such as a locked month. */
  note?: string;
  onClose: () => void;
}

const EDGE = 8;
const TONES = {
  default: "text-foreground hover:bg-primary/5 focus-visible:bg-primary/10",
  danger: "text-destructive hover:bg-destructive/5 focus-visible:bg-destructive/10",
  accent: "text-accent hover:bg-accent/10 focus-visible:bg-accent/15",
};

/** Right-click menu of a data table. It always stays inside the window, also next to the last rows. */
export function TableContextMenu({ x, y, groups, note, onClose }: TableContextMenuProps) {
  const menuRef = useRef<HTMLDivElement>(null);
  const onCloseRef = useRef(onClose);
  const [position, setPosition] = useState({ left: x, top: y });

  useEffect(() => {
    onCloseRef.current = onClose;
  }, [onClose]);

  useLayoutEffect(() => {
    const menu = menuRef.current;
    if (!menu) return;
    setPosition({
      left: Math.max(EDGE, Math.min(x, window.innerWidth - menu.offsetWidth - EDGE)),
      top: Math.max(EDGE, Math.min(y, window.innerHeight - menu.offsetHeight - EDGE)),
    });
  }, [x, y]);

  useEffect(() => {
    const previous = document.activeElement as HTMLElement | null;
    menuRef.current?.focus({ preventScroll: true });
    const close = () => onCloseRef.current();
    const closeOutside = (event: Event) => {
      if (!menuRef.current?.contains(event.target as Node)) close();
    };
    window.addEventListener("pointerdown", closeOutside, true);
    window.addEventListener("wheel", closeOutside, { capture: true, passive: true });
    window.addEventListener("resize", close);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", closeOutside, true);
      window.removeEventListener("wheel", closeOutside, true);
      window.removeEventListener("resize", close);
      window.removeEventListener("blur", close);
      // Shortcuts such as Ctrl+C and Delete work in the table again after the menu.
      previous?.focus?.({ preventScroll: true });
    };
  }, []);

  const handleKeyDown = (event: React.KeyboardEvent) => {
    event.stopPropagation();
    if (event.key === "Escape" || event.key === "Tab") {
      event.preventDefault();
      onClose();
      return;
    }
    if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
    event.preventDefault();
    const items = [...(menuRef.current?.querySelectorAll<HTMLButtonElement>("button") ?? [])];
    if (!items.length) return;
    const step = event.key === "ArrowDown" ? 1 : -1;
    const current = items.indexOf(document.activeElement as HTMLButtonElement);
    const next = current < 0 ? (step > 0 ? 0 : items.length - 1) : (current + step + items.length) % items.length;
    items[next].focus();
  };

  const visibleGroups = groups
    .map((group) => group.filter((item): item is TableMenuItem => Boolean(item)))
    .filter((group) => group.length > 0);

  return createPortal(
    <div
      ref={menuRef}
      role="menu"
      aria-label="Thao tác nhanh"
      tabIndex={-1}
      className="fixed z-[100000] max-h-[calc(100dvh-16px)] w-60 overflow-y-auto rounded-xl border border-border bg-popover py-1 text-popover-foreground shadow-xl outline-none"
      style={position}
      onClick={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      onContextMenu={(event) => event.preventDefault()}
      onKeyDown={handleKeyDown}
    >
      {note && (
        <p className="mb-1 border-b border-border px-3 pb-2 pt-1 text-[11px] leading-4 text-muted-foreground">{note}</p>
      )}
      {visibleGroups.map((group, index) => (
        <div key={index} role="group" className={index > 0 ? "mt-1 border-t border-border pt-1" : undefined}>
          {group.map(({ label, icon: Icon, onSelect, tone }) => (
            <button
              key={label}
              type="button"
              role="menuitem"
              onClick={() => {
                onClose();
                onSelect();
              }}
              className={`flex w-full items-center gap-2.5 whitespace-nowrap px-3 py-1.5 text-left text-xs font-semibold outline-none transition-colors ${TONES[tone ?? "default"]}`}
            >
              <Icon className="h-3.5 w-3.5 shrink-0 opacity-60" aria-hidden="true" />
              <span>{label}</span>
            </button>
          ))}
        </div>
      ))}
    </div>,
    document.body,
  );
}
