export function getPlacementGeometryForAsset(placement, assetId, { create = false } = {}) {
  if (!placement || !assetId) return placement;
  const adjustments = placement.condition?.assetAdjustments;
  const existing = adjustments && typeof adjustments === 'object' ? adjustments[assetId] : null;
  if (existing && typeof existing === 'object') return existing;
  if (assetId === placement.assetId) return placement;
  if (!create) return { x: placement.x, y: placement.y, width: placement.width };

  if (!placement.condition || typeof placement.condition !== 'object') placement.condition = { rules: [] };
  if (!placement.condition.assetAdjustments || typeof placement.condition.assetAdjustments !== 'object') {
    placement.condition.assetAdjustments = {};
  }
  placement.condition.assetAdjustments[assetId] = {
    x: placement.x,
    y: placement.y,
    width: placement.width,
  };
  return placement.condition.assetAdjustments[assetId];
}

export function resolvePlacementForAsset(placement, assetId) {
  if (!placement) return null;
  const adjustment = assetId && placement.condition?.assetAdjustments?.[assetId];
  return {
    ...placement,
    ...(adjustment && typeof adjustment === 'object' ? adjustment : {}),
    assetId: assetId || placement.assetId,
  };
}
