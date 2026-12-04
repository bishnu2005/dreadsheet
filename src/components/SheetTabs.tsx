"use client";

interface Props {
  readonly sheets: readonly string[];
  readonly active: string;
  /** Sheets holding a highlighted (red) cell. */
  readonly marked: ReadonlySet<string>;
  readonly onSelect: (sheet: string) => void;
}

export default function SheetTabs({ sheets, active, marked, onSelect }: Props) {
  return (
    <nav aria-label="Sheets" className="flex h-9 shrink-0 items-stretch overflow-x-auto border-t-2 border-ink text-sm">
      {sheets.map((sheet) => {
        const isActive = sheet === active;
        return (
          <button
            key={sheet}
            type="button"
            aria-current={isActive ? "page" : undefined}
            onClick={() => onSelect(sheet)}
            className={`nb-focus flex shrink-0 items-center gap-1.5 border-r-2 border-ink px-4 font-semibold ${
              isActive ? "bg-lime" : "text-pencil hover:bg-lime/40 hover:text-ink"
            }`}
          >
            {marked.has(sheet) ? <span aria-label="has failing cells" className="inline-block size-2 border border-ink bg-red-ink" /> : null}
            {sheet}
          </button>
        );
      })}
    </nav>
  );
}
