"use client";

import { useState } from "react";
import type { CellKey } from "@/core/contracts";
import type { LinkedFile, LinkPlaceKind, LinkReport } from "@/core/link-finder";
import { formatCount } from "../format";
import { BUTTON_SMALL, HEADING } from "./ui";

interface Props {
  /** `undefined` when the links could not be read. */
  readonly links: LinkReport | undefined;
  readonly onSelectCell: (key: CellKey) => void;
}

const KIND_LABEL: Readonly<Record<LinkPlaceKind, string>> = {
  formula: "Formula",
  definedName: "Defined name",
  chart: "Chart",
  dataValidation: "Data validation",
  conditionalFormat: "Conditional format",
  other: "Other",
};

/** Places listed before "Show all". */
const FIRST_PLACES = 20;

function placesText(link: LinkedFile): string {
  const count = link.places.length;
  if (count === 0) return link.listed ? "Nothing in this workbook uses it, but Excel still asks to update it." : "Nothing in this workbook uses it.";
  const hidden = link.places.filter((place) => place.hidden === true).length;
  return `Used in ${formatCount(count)} ${count === 1 ? "place" : "places"}${hidden === 0 ? "" : `, ${formatCount(hidden)} hidden`}.`;
}

function LinkCard({ link, onSelectCell }: { readonly link: LinkedFile; readonly onSelectCell: (key: CellKey) => void }) {
  const [all, setAll] = useState(false);
  const shown = all ? link.places : link.places.slice(0, FIRST_PLACES);
  return (
    <li className="border-2 border-ink bg-paper text-sm" data-testid="external-link">
      <div className="px-3 py-2">
        <p className="font-semibold break-words">{link.fileName}</p>
        {link.target !== link.fileName ? <p className="text-xs break-all text-pencil">{link.target}</p> : null}
        <p className="mt-0.5 text-xs">{placesText(link)}</p>
        {!link.listed ? <p className="mt-0.5 text-xs text-pencil">Excel does not list it under Edit Links.</p> : null}
      </div>
      {shown.length > 0 ? (
        <ul className="divide-y divide-grid border-t-2 border-ink">
          {shown.map((place, i) => {
            const detail = (
              <>
                <span className="flex flex-wrap items-baseline gap-x-2">
                  <span className="text-[11px] font-bold uppercase">{KIND_LABEL[place.kind]}</span>
                  <span className="min-w-0 font-semibold break-words">{place.where}</span>
                  {place.cells > 1 ? <span className="text-pencil tabular-nums">{formatCount(place.cells)} cells</span> : null}
                  {place.hidden === true ? <span className="border-2 border-dashed border-ink px-1 text-[10px] font-bold uppercase">Hidden</span> : null}
                </span>
                <span className="mt-0.5 block text-pencil [overflow-wrap:anywhere]">{place.text}</span>
              </>
            );
            const { cell } = place;
            return (
              <li key={`${place.kind}-${place.where}-${i}`} className="text-xs">
                {cell === undefined ? (
                  <div className="px-3 py-1.5">{detail}</div>
                ) : (
                  <button type="button" onClick={() => onSelectCell(cell)} title="Show this cell in the grid" className="nb-focus w-full px-3 py-1.5 text-left hover:bg-lime/30">
                    {detail}
                  </button>
                )}
              </li>
            );
          })}
        </ul>
      ) : null}
      {link.places.length > shown.length ? (
        <div className="border-t-2 border-ink px-3 py-2">
          <button type="button" onClick={() => setAll(true)} className={BUTTON_SMALL}>
            Show all {formatCount(link.places.length)} places
          </button>
        </div>
      ) : null}
    </li>
  );
}

/** Phantom links: every other file this workbook points at, and every place that does. Reads only; DreadSheet never opens the other file. */
export default function LinksSection({ links, onSelectCell }: Props) {
  if (links === undefined) return <p className="text-sm">DreadSheet could not check this file for links to other workbooks.</p>;
  if (links.links.length === 0) return <p className="text-sm font-semibold">No links to other workbooks.</p>;
  return (
    <section data-testid="external-links">
      <h3 className={`${HEADING} mb-1.5`}>Links to other workbooks · {links.links.length}</h3>
      <p className="mb-1.5 text-xs text-pencil">Read from the file as you opened it. DreadSheet never opens the other workbook.</p>
      <ul className="space-y-2">
        {links.links.map((link, i) => (
          <LinkCard key={`${link.fileName}-${i}`} link={link} onSelectCell={onSelectCell} />
        ))}
      </ul>
    </section>
  );
}
