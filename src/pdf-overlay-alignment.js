export function normalizeOverlayAnchorText(value) {
  return String(value || '')
    .normalize('NFKC')
    .toLocaleLowerCase('ru-RU')
    .replace(/[^\p{L}\p{N}]/gu, '');
}

function multiplyTransforms(left, right) {
  return [
    left[0] * right[0] + left[2] * right[1],
    left[1] * right[0] + left[3] * right[1],
    left[0] * right[2] + left[2] * right[3],
    left[1] * right[2] + left[3] * right[3],
    left[0] * right[4] + left[2] * right[5] + left[4],
    left[1] * right[4] + left[3] * right[5] + left[5],
  ];
}

export function buildPdfTextAnchorIndex(items, viewport) {
  const normalizedItems = [];
  const characterBounds = [];
  const scale = Number(viewport?.scale) || 1;
  if (!Array.isArray(viewport?.transform) || viewport.transform.length < 6) return { text: '', characterBounds };
  for (const item of items || []) {
    const normalized = normalizeOverlayAnchorText(item?.str);
    if (!normalized || !Array.isArray(item?.transform) || item.transform.length < 6) continue;
    const transform = multiplyTransforms(viewport.transform, item.transform);
    const height = Math.hypot(transform[2], transform[3]);
    const width = Math.max(0, Number(item.width) || 0) * scale;
    const bounds = {
      left: transform[4],
      top: transform[5] - height,
      right: transform[4] + width,
      bottom: transform[5],
    };
    if (![bounds.left, bounds.top, bounds.right, bounds.bottom].every(Number.isFinite)) continue;
    normalizedItems.push(normalized);
    for (let index = 0; index < normalized.length; index += 1) characterBounds.push(bounds);
  }
  return { text: normalizedItems.join(''), characterBounds };
}

function median(values) {
  const ordered = [...values].sort((left, right) => left - right);
  if (ordered.length === 0) return null;
  const middle = Math.floor(ordered.length / 2);
  return ordered.length % 2 === 0
    ? (ordered[middle - 1] + ordered[middle]) / 2
    : ordered[middle];
}

/** Find geometry only when a normalized phrase occurs exactly once on the PDF page. */
export function findUniqueTextBounds(normalizedPageText, characterBounds, value, minCharacters = 12) {
  const phrase = normalizeOverlayAnchorText(value);
  if (phrase.length < minCharacters || !Array.isArray(characterBounds)) return null;

  const start = normalizedPageText.indexOf(phrase);
  if (start < 0 || normalizedPageText.indexOf(phrase, start + 1) >= 0) return null;

  const bounds = characterBounds.slice(start, start + phrase.length);
  if (bounds.length !== phrase.length || bounds.some((rect) => !rect
    || ![rect.left, rect.top, rect.right, rect.bottom].every(Number.isFinite))) return null;

  return {
    left: Math.min(...bounds.map((rect) => rect.left)),
    top: Math.min(...bounds.map((rect) => rect.top)),
    right: Math.max(...bounds.map((rect) => rect.right)),
    bottom: Math.max(...bounds.map((rect) => rect.bottom)),
  };
}

function leastSquares(points) {
  const meanSource = points.reduce((sum, point) => sum + point.source, 0) / points.length;
  const meanTarget = points.reduce((sum, point) => sum + point.target, 0) / points.length;
  const sourceVariance = points.reduce((sum, point) => sum + (point.source - meanSource) ** 2, 0);
  if (sourceVariance === 0) return null;
  const slope = points.reduce((sum, point) => (
    sum + (point.source - meanSource) * (point.target - meanTarget)
  ), 0) / sourceVariance;
  const offset = meanTarget - slope * meanSource;
  const residuals = points.map((point) => point.target - (slope * point.source + offset));
  return {
    slope,
    offset,
    rmse: Math.sqrt(residuals.reduce((sum, residual) => sum + residual ** 2, 0) / residuals.length),
    medianAbsoluteError: median(residuals.map(Math.abs)),
  };
}

/**
 * Fit a conservative affine axis correction using a robust median-slope seed and
 * least-squares inliers. Coordinates use PDF points, independent of UI zoom.
 */
export function fitAffineOverlayAlignment(points, {
  minPointCount = 4,
  minSourceRange = 120,
  minSlope = 0.6,
  maxSlope = 1.4,
  maxRmse = 8,
  minInlierRatio = 0,
} = {}) {
  const usable = (Array.isArray(points) ? points : []).filter((point) => (
    Number.isFinite(point?.source) && Number.isFinite(point?.target)
  ));
  if (usable.length < minPointCount) return null;

  const initialRange = Math.max(...usable.map((point) => point.source))
    - Math.min(...usable.map((point) => point.source));
  if (initialRange < minSourceRange) return null;

  const pairwiseSlopes = [];
  for (let left = 0; left < usable.length; left += 1) {
    for (let right = left + 1; right < usable.length; right += 1) {
      const sourceDelta = usable[right].source - usable[left].source;
      if (Math.abs(sourceDelta) < Math.max(8, minSourceRange * 0.08)) continue;
      pairwiseSlopes.push((usable[right].target - usable[left].target) / sourceDelta);
    }
  }
  if (pairwiseSlopes.length === 0) return null;

  const initialSlope = median(pairwiseSlopes);
  const initialOffset = median(usable.map((point) => point.target - initialSlope * point.source));
  const initialErrors = usable.map((point) => Math.abs(point.target - (initialSlope * point.source + initialOffset)));
  const typicalError = median(initialErrors);
  const errorMad = median(initialErrors.map((error) => Math.abs(error - typicalError)));
  const inlierLimit = Math.max(6, typicalError + 3 * 1.4826 * errorMad);
  const inliers = usable.filter((point) => (
    Math.abs(point.target - (initialSlope * point.source + initialOffset)) <= inlierLimit
  ));
  if (inliers.length < minPointCount
    || inliers.length / usable.length < Math.max(0, Math.min(1, minInlierRatio))) return null;

  const sourceRange = Math.max(...inliers.map((point) => point.source))
    - Math.min(...inliers.map((point) => point.source));
  if (sourceRange < minSourceRange) return null;

  const fitted = leastSquares(inliers);
  if (!fitted || fitted.slope < minSlope || fitted.slope > maxSlope || fitted.rmse > maxRmse) return null;

  return {
    ...fitted,
    pointCount: usable.length,
    inlierCount: inliers.length,
    sourceRange,
    inlierLimit,
  };
}
