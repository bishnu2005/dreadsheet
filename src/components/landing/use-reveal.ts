import { type RefObject, useEffect } from "react";

/**
 * P2-6 motion, IntersectionObserver and CSS only (globals.css):
 * - a `[data-reveal]` section below the fold fades up once as it scrolls into
 *   view;
 * - the looping illustrations inside a `[data-loops]` element run only while
 *   it is on screen (`data-inview="true"`).
 *
 * The server HTML shows every section (`data-reveal="shown"`). Only this hook,
 * after hydration, hides a section, and only one that starts below the
 * viewport, so nothing on screen moves or flashes and every word can be read
 * without script. Under `prefers-reduced-motion` nothing is hidden or moved.
 */
export function useReveal(root: RefObject<HTMLElement | null>): void {
  useEffect(() => {
    const host = root.current;
    if (host === null) return;
    const watched = host.querySelectorAll<HTMLElement>("[data-reveal], [data-loops]");
    if (typeof IntersectionObserver === "undefined") {
      for (const element of watched) element.dataset.inview = "true";
      return;
    }
    const reduce = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
    const reported = new WeakSet<Element>();
    const observer = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          if (!(entry.target instanceof HTMLElement)) continue;
          const element = entry.target;
          element.dataset.inview = entry.isIntersecting ? "true" : "false";
          if (element.dataset.reveal === undefined) continue;
          if (!reported.has(element)) {
            reported.add(element);
            const below = !entry.isIntersecting && entry.boundingClientRect.top > 0;
            element.dataset.reveal = below && !reduce ? "waiting" : "shown";
          } else if (entry.isIntersecting) {
            element.dataset.reveal = "shown";
          }
        }
      },
      { rootMargin: "0px 0px -8% 0px" },
    );
    for (const element of watched) observer.observe(element);
    return () => observer.disconnect();
  }, [root]);
}
