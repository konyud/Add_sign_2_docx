import { fitAffineOverlayAlignment } from './pdf-overlay-alignment.js';

function median(values) {
  const sorted = [...values].sort((left, right) => left - right);
  if (sorted.length === 0) return null;
  const middle = Math.floor(sorted.length / 2);
  return sorted.length % 2 === 0
    ? (sorted[middle - 1] + sorted[middle]) / 2
    : sorted[middle];
}

function fitAxis(points, pageExtent) {
  const usable = (Array.isArray(points) ? points : []).filter((point) => (
    Number.isFinite(point?.source) && Number.isFinite(point?.target)
  ));
  if (usable.length === 0 || !Number.isFinite(pageExtent) || pageExtent <= 0) return null;

  const minimumAffineRange = Math.max(24, pageExtent * 0.06);
  const affine = fitAffineOverlayAlignment(usable, {
    minPointCount: 4,
    minSourceRange: minimumAffineRange,
    minSlope: 0.6,
    maxSlope: 1.4,
    maxRmse: Math.min(8, pageExtent * 0.01),
    minInlierRatio: 0.8,
  });
  if (affine) return { ...affine, method: 'affine' };
  if (usable.length < 2) return null;

  // A narrow one-column or one-row table cannot supply enough spread to estimate scale.
  // Keep its measured scale and apply only a translation if the anchors agree.
  const offsets = usable.map((point) => point.target - point.source);
  const offset = median(offsets);
  const errors = offsets.map((candidate) => Math.abs(candidate - offset));
  const typicalError = median(errors) || 0;
  const tolerance = Math.max(4, typicalError * 3);
  const inliers = usable.filter((point) => (
    Math.abs((point.target - point.source) - offset) <= tolerance
  ));
  if (inliers.length / usable.length < 0.8) return null;

  const inlierOffset = median(inliers.map((point) => point.target - point.source));
  const rmse = Math.sqrt(inliers.reduce((sum, point) => (
    sum + (point.target - point.source - inlierOffset) ** 2
  ), 0) / inliers.length);
  if (rmse > Math.min(8, pageExtent * 0.01)) return null;

  return {
    slope: 1,
    offset: inlierOffset,
    rmse,
    medianAbsoluteError: median(inliers.map((point) => Math.abs(point.target - point.source - inlierOffset))),
    pointCount: usable.length,
    inlierCount: inliers.length,
    sourceRange: Math.max(...inliers.map((point) => point.source))
      - Math.min(...inliers.map((point) => point.source)),
    method: 'translation',
  };
}

/**
 * Fit independent PDF-point transforms for one DOCX table, from that table's
 * matched PDF text anchors. Sparse one-row/one-column geometry gets translation
 * only; scaling is applied only when the table provides enough anchor spread.
 */
export function fitPdfTableOverlayAlignment(anchors, pageSize) {
  const usable = Array.isArray(anchors) ? anchors.filter((anchor) => (
    Number.isFinite(anchor?.sourceX) && Number.isFinite(anchor?.targetX)
    && Number.isFinite(anchor?.sourceY) && Number.isFinite(anchor?.targetY)
  )) : [];
  if (usable.length === 0) return { x: null, y: null, anchorCount: 0 };
  return {
    x: fitAxis(usable.map(({ sourceX, targetX }) => ({ source: sourceX, target: targetX })), pageSize?.width),
    y: fitAxis(usable.map(({ sourceY, targetY }) => ({ source: sourceY, target: targetY })), pageSize?.height),
    anchorCount: usable.length,
  };
}
