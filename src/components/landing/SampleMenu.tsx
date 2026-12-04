"use client";

import { ChevronDown, FileSpreadsheet } from "lucide-react";
import { useEffect, useId, useRef, useState } from "react";

interface Props {
  readonly fixtures: readonly string[];
  readonly disabled: boolean;
  readonly onPick: (name: string) => void;
}

/** "Load sample .xlsx" dropdown over the bundled fixtures. */
export default function SampleMenu({ fixtures, disabled, onPick }: Props) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) return;
    const onPointer = (event: PointerEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };
    document.addEventListener("pointerdown", onPointer);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("pointerdown", onPointer);
      document.removeEventListener("keydown", onKey);
    };
  }, [open]);

  if (fixtures.length === 0) return null;
  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        onClick={() => setOpen((prev) => !prev)}
        className={`nb-btn inline-flex h-12 items-center gap-2 px-5 text-sm hover:bg-lime ${open ? "bg-lime" : "bg-paper"}`}
      >
        Load sample .xlsx
        <ChevronDown size={16} aria-hidden />
      </button>
      {open ? (
        <ul id={menuId} role="menu" className="nb ds-tip absolute top-full left-0 z-30 mt-3 w-72 bg-paper py-1">
          {fixtures.map((name) => (
            <li key={name} role="none">
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setOpen(false);
                  onPick(name);
                }}
                className="flex w-full items-center gap-2 px-3 py-2 text-left text-sm font-semibold hover:bg-lime focus-visible:bg-lime focus-visible:outline-none"
              >
                <FileSpreadsheet size={16} aria-hidden />
                {name}
              </button>
            </li>
          ))}
        </ul>
      ) : null}
    </div>
  );
}
