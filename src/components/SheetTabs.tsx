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
    <nav aria-label="Sheets" className="flex h-8 shrink-0 items-stretch overflow-x-auto border-t border-rule text-sm">
      {sheets.map((sheet) => {
        const isActive = sheet === active;
        return (
          <button
            key={sheet}
            type="button"
            aria-current={isActive ? "page" : undefined}
            onClick={() => onSelect(sheet)}
            className={`flex shrink-0 items-center gap-1.5 border-r border-rule px-3 focus-visible:outline-2 focus-visible:-outline-offset-2 focus-visible:outline-ink ${
              isActive ? "-mt-px border-t-2 border-t-ink bg-paper font-semibold" : "text-pencil hover:text-ink"
            }`}
          >
            {marked.has(sheet) ? <span aria-label="has failing cells" className="inline-block size-1.5 bg-red-ink" /> : null}
            {sheet}
          </button>
        );
      })}
    </nav>
  );
}
