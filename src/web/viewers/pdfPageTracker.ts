export interface PdfPageMetric {
  page: number;
  top: number;
  bottom: number;
}

/**
 * Determine the currently viewed 1-based PDF page from container-relative coordinates.
 */
export function pickCurrentPdfPage(
  pages: PdfPageMetric[],
  viewportTop: number,
  viewportBottom: number,
  scrollTop: number,
): number {
  if (!pages.length) return 1;
  if (scrollTop <= 2) return pages[0].page;

  let bestPage = pages[0].page;
  let bestOverlap = 0;
  let bestDist = Infinity;

  for (const p of pages) {
    const overlap = Math.max(0, Math.min(p.bottom, viewportBottom) - Math.max(p.top, viewportTop));
    const dist = Math.abs(p.top - viewportTop);
    if (overlap > bestOverlap + 1) {
      bestOverlap = overlap;
      bestPage = p.page;
      bestDist = dist;
    } else if (overlap > 0 && Math.abs(overlap - bestOverlap) <= 1 && dist < bestDist) {
      bestOverlap = Math.max(bestOverlap, overlap);
      bestPage = p.page;
      bestDist = dist;
    }
  }

  if (bestOverlap > 0) {
    return bestPage;
  }

  let closestPage = pages[0].page;
  let closestDist = Infinity;
  for (const p of pages) {
    const dist = Math.abs(p.top - viewportTop);
    if (dist < closestDist) {
      closestDist = dist;
      closestPage = p.page;
    }
  }
  return closestPage;
}
