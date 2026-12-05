"use client";

/**
 * A searchable cell picker (combobox): type part of an address, a label, or
 * a formula, and pick from the matches. Searches every candidate cell, not a
 * truncated list, so a 300,000-formula workbook is as easy to search as a
 * small one; only the matches shown are labelled.
 */
import { ChevronDown } from "lucide-react";
import { useEffect, useId, useMemo, useRef, useState } from "react";
import type { CellKey } from "@/core/contracts";
import { cellTitle } from "../labels";
import type { WorkbookView } from "../workbook-view";
import { FIELD } from "./ui";

/** Matches listed at once. */
const MAX_SHOWN = 50;

interface Props {
  readonly view: WorkbookView;
  readonly label: string;
  /** Every cell that may be picked, in workbook order. */
  readonly candidates: readonly CellKey[];
  readonly value: CellKey | "";
  readonly onChange: (key: CellKey) => void;
  readonly placeholder?: string;
  readonly disabled?: boolean;
  readonly title?: string;
  readonly className?: string;
}

export function searchCells(view: WorkbookView, candidates: readonly CellKey[], query: string, limit = MAX_SHOWN): CellKey[] {
  const needle = query.trim().toLowerCase();
  if (needle === "") return candidates.slice(0, limit);
  const found: CellKey[] = [];
  const seen = new Set<CellKey>();
  const add = (key: CellKey) => {
    if (seen.has(key)) return;
    seen.add(key);
    found.push(key);
  };
  // Address and formula first (cheap), then labels.
  for (const key of candidates) {
    if (found.length >= limit) return found;
    if (key.toLowerCase().includes(needle)) add(key);
  }
  for (const key of candidates) {
    if (found.length >= limit) return found;
    const formula = view.cell(key)?.formula;
    if (formula !== undefined && formula.toLowerCase().includes(needle)) add(key);
  }
  for (const key of candidates) {
    if (found.length >= limit) return found;
    if (view.labelOf(key).toLowerCase().includes(needle)) add(key);
  }
  return found;
}

export default function CellPicker({ view, label, candidates, value, onChange, placeholder, disabled, title, className }: Props) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [debounced, setDebounced] = useState("");
  const [active, setActive] = useState(0);
  const listRef = useRef<HTMLUListElement>(null);
  useEffect(() => {
    const timer = window.setTimeout(() => setDebounced(query), candidates.length > 20_000 ? 150 : 0);
    return () => window.clearTimeout(timer);
  }, [query, candidates.length]);
  const matches = useMemo(() => (open ? searchCells(view, candidates, debounced) : []), [open, view, candidates, debounced]);
  // The highlighted match resets when the query changes (kept with the query it belongs to).
  const [activeFor, setActiveFor] = useState(debounced);
  if (activeFor !== debounced) {
    setActiveFor(debounced);
    setActive(0);
  }
  const shown = value === "" ? "" : cellTitle(view, value);

  const pick = (key: CellKey) => {
    onChange(key);
    setOpen(false);
    setQuery("");
  };

  return (
    <div className={`relative ${className ?? ""}`}>
      <div className="flex">
        <input
          role="combobox"
          aria-label={label}
          aria-expanded={open}
          aria-controls={`${id}-list`}
          aria-autocomplete="list"
          disabled={disabled}
          title={title ?? (value === "" ? undefined : value)}
          value={open ? query : shown}
          placeholder={placeholder ?? "Type an address, label, or formula"}
          onFocus={() => {
            setOpen(true);
            setQuery("");
          }}
          onBlur={() => window.setTimeout(() => setOpen(false), 120)}
          onChange={(event) => {
            setQuery(event.target.value);
            setOpen(true);
          }}
          onKeyDown={(event) => {
            if (!open) return;
            if (event.key === "ArrowDown") {
              event.preventDefault();
              setActive((prev) => Math.min(matches.length - 1, prev + 1));
            } else if (event.key === "ArrowUp") {
              event.preventDefault();
              setActive((prev) => Math.max(0, prev - 1));
            } else if (event.key === "Enter") {
              event.preventDefault();
              const key = matches[active];
              if (key !== undefined) pick(key);
            } else if (event.key === "Escape") {
              setOpen(false);
            }
          }}
          className={`${FIELD} w-full pr-6`}
        />
        <ChevronDown size={14} className="pointer-events-none absolute top-2 right-1.5 text-pencil" aria-hidden />
      </div>
      {open && !disabled ? (
        <ul
          ref={listRef}
          id={`${id}-list`}
          role="listbox"
          aria-label={`${label} matches`}
          className="nb absolute z-40 mt-1 max-h-64 w-[min(22rem,80vw)] overflow-y-auto bg-paper py-1 text-xs"
        >
          {matches.length === 0 ? (
            <li className="px-2 py-1 text-pencil">No cell matches “{debounced}”.</li>
          ) : (
            matches.map((key, i) => (
              <li
                key={key}
                role="option"
                aria-selected={i === active}
                onMouseDown={(event) => {
                  event.preventDefault();
                  pick(key);
                }}
                onMouseEnter={() => setActive(i)}
                className={`cursor-pointer px-2 py-1 ${i === active ? "bg-lime" : ""} ${key === value ? "font-bold" : ""}`}
              >
                <span className="font-semibold">{cellTitle(view, key)}</span>
                <span className="text-pencil tabular-nums"> · {key}</span>
              </li>
            ))
          )}
          {matches.length >= MAX_SHOWN ? <li className="px-2 py-1 text-pencil">Showing the first {MAX_SHOWN}. Type more to narrow.</li> : null}
        </ul>
      ) : null}
    </div>
  );
}
