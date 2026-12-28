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
