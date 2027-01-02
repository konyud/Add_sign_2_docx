function positiveNumber(value) {
  const number = Number(value);
  return Number.isFinite(number) && number > 0 ? number : 0;
}

export function pageCountForStructuralSection(size = {}) {
  const pageHeight = positiveNumber(size.height);
  if (!pageHeight) return 1;
  const contentHeight = Math.max(pageHeight, positiveNumber(size.contentHeight));
  const epsilon = Math.max(4, pageHeight * 0.005);
  return Math.max(1, Math.ceil((contentHeight - epsilon) / pageHeight));
}

export function resolveStructuralPageForPageIndex(pageIndex, pageSizes = []) {
  if (!Array.isArray(pageSizes) || pageSizes.length === 0) return null;
  const targetIndex = Math.max(0, Math.floor(Number(pageIndex) || 0));
  let remaining = targetIndex;

  for (let sourcePageIndex = 0; sourcePageIndex < pageSizes.length; sourcePageIndex += 1) {
    const sectionPageCount = pageCountForStructuralSection(pageSizes[sourcePageIndex]);
    if (remaining < sectionPageCount) {
      return { sourcePageIndex, overflowPageOffset: remaining };
    }
    remaining -= sectionPageCount;
  }

  const sourcePageIndex = pageSizes.length - 1;
  return {
    sourcePageIndex,
    overflowPageOffset: pageCountForStructuralSection(pageSizes[sourcePageIndex]) + remaining,
  };
}

/**
 * Return the primary structural page match, followed by earlier sections whose
 * content may actually overflow onto this PDF page when structural pagination
 * underestimates Word's layout. The renderer can discard candidates with no
 * visible cell targets after it applies the page crop.
 */
export function resolveStructuralPageCandidatesForPageIndex(pageIndex, pageSizes = []) {
  const primary = resolveStructuralPageForPageIndex(pageIndex, pageSizes);
  if (!primary) return [];

  const targetIndex = Math.max(0, Math.floor(Number(pageIndex) || 0));
  const alternatives = [];
  let sectionStartPageIndex = 0;

  for (let sourcePageIndex = 0; sourcePageIndex < pageSizes.length; sourcePageIndex += 1) {
    if (sourcePageIndex < primary.sourcePageIndex) {
      const overflowPageOffset = targetIndex - sectionStartPageIndex;
      if (overflowPageOffset >= 0) {
        alternatives.push({ sourcePageIndex, overflowPageOffset });
      }
    }
    sectionStartPageIndex += pageCountForStructuralSection(pageSizes[sourcePageIndex]);
  }

  return [primary, ...alternatives.reverse()];
}
