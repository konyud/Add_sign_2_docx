function isConditionalPlacement(placement) {
  return placement?.mode === 'condition' || (!placement?.mode && Boolean(placement?.condition));
}

export function getPdfEditorMetadata({ placements = [], conditionSelections = [], assets = [], fallbackUsed = false } = {}) {
  const usedDefault = conditionSelections.some((selection) => selection.usedFallback);
  const assetIds = new Set();
  for (const placement of placements) {
    if (!isConditionalPlacement(placement) && placement.assetId) assetIds.add(placement.assetId);
  }
  for (const selection of conditionSelections) {
    if (selection.assetId) assetIds.add(selection.assetId);
  }
  return {
    eligible: fallbackUsed || placements.some((placement) => !placement.cellAnchor) || usedDefault,
    reason: usedDefault
      ? 'применён файл по умолчанию'
      : fallbackUsed
        ? 'резервное размещение по координатам'
        : 'размещение по координатам',
    assets: assets
      .filter((asset) => assetIds.has(asset.id))
      .map((asset) => ({ id: asset.id, name: asset.name, aspectRatio: asset.aspectRatio })),
  };
}

export function pdfImageAspectRatio(image) {
  const width = Math.abs(image?.bounds?.x1 - image?.bounds?.x0);
  const height = Math.abs(image?.bounds?.y1 - image?.bounds?.y0);
  return width > 0 && height > 0 ? width / height : 0;
}

export function pdfImageMatchesAssetAspectRatio(image, asset) {
  const ratio = pdfImageAspectRatio(image);
  const assetRatio = Number(asset?.aspectRatio);
  if (!ratio || !Number.isFinite(assetRatio) || assetRatio <= 0) return false;
  const directDifference = Math.abs(ratio - assetRatio) / assetRatio;
  const rotatedDifference = Math.abs((1 / ratio) - assetRatio) / assetRatio;
  return Math.min(directDifference, rotatedDifference) <= 0.08;
}

export function filterPdfEditorImages(images, item, { includeIds = [] } = {}) {
  if (item?.kind !== 'batch') return images;
  const assets = Array.isArray(item.editorAssets) ? item.editorAssets : [];
  const explicitlyAdded = new Set(includeIds);
  return images.filter((image) => explicitlyAdded.has(image.id)
    || assets.some((asset) => pdfImageMatchesAssetAspectRatio(image, asset)));
}

export function findPdfEditorImageByTransform(images, match, tolerance = 0.25) {
  if (!Array.isArray(images) || !match?.bounds) return null;
  return images.find((image) => image.pageIndex === match.pageIndex
    && image.resourceName === match.resourceName
    && ['x0', 'y0', 'x1', 'y1'].every((key) => Math.abs(image.bounds[key] - match.bounds[key]) <= tolerance)) || null;
}
