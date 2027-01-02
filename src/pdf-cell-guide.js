import { cellGuideOrdinalFromRgb } from './docx-cell-guide.js';

export const CELL_GUIDE_MAX_RASTER_PIXELS = 6_000_000;
const MIN_CELL_COLOR_PIXELS = 4;

export function pdfCellGuideRasterScale(pageWidth, pageHeight) {
  const width = Number(pageWidth);
  const height = Number(pageHeight);
  if (!(width > 0) || !(height > 0)) throw new RangeError('Некорректный размер PDF-страницы.');
  return Math.min(3, Math.sqrt(CELL_GUIDE_MAX_RASTER_PIXELS / (width * height)));
}

function findComponent(components, id) {
  let root = id;
  while (components[root].parent !== root) root = components[root].parent;
  let current = id;
  while (components[current].parent !== current) {
    const next = components[current].parent;
    components[current].parent = root;
    current = next;
  }
  return root;
}

function joinComponents(components, firstId, secondId) {
  let firstRoot = findComponent(components, firstId);
  let secondRoot = findComponent(components, secondId);
  if (firstRoot === secondRoot) return firstRoot;
  if (components[firstRoot].rank < components[secondRoot].rank) [firstRoot, secondRoot] = [secondRoot, firstRoot];
  const first = components[firstRoot];
  const second = components[secondRoot];
  second.parent = firstRoot;
  if (first.rank === second.rank) first.rank += 1;
  first.left = Math.min(first.left, second.left);
  first.top = Math.min(first.top, second.top);
  first.right = Math.max(first.right, second.right);
  first.bottom = Math.max(first.bottom, second.bottom);
  first.pixelCount += second.pixelCount;
  return firstRoot;
}

/**
 * Recover per-cell rectangles from the solid, unique fills in a Word-rendered PDF.
 * Connected components keep unrelated artwork that happens to use a guide color
 * from stretching a cell's rectangle. Coordinates are normalized to the raster
 * canvas so they can be placed over the original PDF at any preview zoom.
 */
export function extractPdfCellGuideRectangles(imageData, cells, {
  coordinateWidth = imageData?.width,
  coordinateHeight = imageData?.height,
} = {}) {
  const width = Number(imageData?.width);
  const height = Number(imageData?.height);
  const normalizedWidth = Number(coordinateWidth);
  const normalizedHeight = Number(coordinateHeight);
  const data = imageData?.data;
  if (!Number.isInteger(width) || width < 1 || !Number.isInteger(height) || height < 1
    || !(normalizedWidth > 0) || !(normalizedHeight > 0)
    || !data || data.length < width * height * 4) {
    throw new TypeError('Не удалось прочитать изображение карты ячеек PDF.');
  }
  if (!Array.isArray(cells) || cells.length === 0) {
    throw new TypeError('В DOCX отсутствует карта ячеек для PDF.');
  }

  const expectedCells = new Map(cells.map((cell) => [cell.ordinal, cell]));
  const components = [];
  let previousRunsByOrdinal = new Map();
  const rowStride = width * 4;

  for (let y = 0; y < height; y += 1) {
    const currentRunsByOrdinal = new Map();
    let activeOrdinal = null;
    let activeLeft = 0;
    let offset = y * rowStride;
    const flushRun = (right) => {
      if (activeOrdinal == null) return;
      const runLength = right - activeLeft;
      const previousRuns = previousRunsByOrdinal.get(activeOrdinal) || [];
      let componentId = null;
      for (const previousRun of previousRuns) {
        if (previousRun.right < activeLeft) continue;
        if (previousRun.left > right) break;
        componentId = componentId == null
          ? findComponent(components, previousRun.componentId)
          : joinComponents(components, componentId, previousRun.componentId);
      }
      if (componentId == null) {
        componentId = components.length;
        components.push({
          ordinal: activeOrdinal,
          parent: componentId,
          rank: 0,
          left: activeLeft,
          top: y,
          right,
          bottom: y + 1,
          pixelCount: runLength,
        });
      } else {
        componentId = findComponent(components, componentId);
        const component = components[componentId];
        component.left = Math.min(component.left, activeLeft);
        component.top = Math.min(component.top, y);
        component.right = Math.max(component.right, right);
        component.bottom = Math.max(component.bottom, y + 1);
        component.pixelCount += runLength;
      }
      const runs = currentRunsByOrdinal.get(activeOrdinal) || [];
      runs.push({ left: activeLeft, right, componentId });
      currentRunsByOrdinal.set(activeOrdinal, runs);
    };

    for (let x = 0; x <= width; x += 1) {
      let ordinal = null;
      if (x < width) {
        ordinal = cellGuideOrdinalFromRgb(data[offset], data[offset + 1], data[offset + 2]);
        if (ordinal == null || !expectedCells.has(ordinal)) ordinal = null;
        offset += 4;
      }
      if (ordinal === activeOrdinal) continue;
      flushRun(x);
      activeOrdinal = ordinal;
      activeLeft = x;
    }
    previousRunsByOrdinal = currentRunsByOrdinal;
  }

  const largestComponentByOrdinal = new Map();
  for (let id = 0; id < components.length; id += 1) {
    const rootId = findComponent(components, id);
    if (rootId !== id) continue;
    const component = components[rootId];
    const current = largestComponentByOrdinal.get(component.ordinal);
    if (!current || component.pixelCount > current.pixelCount) {
      largestComponentByOrdinal.set(component.ordinal, component);
    }
  }

  const rectangles = [];
  for (const [ordinal, bounds] of largestComponentByOrdinal) {
    const pixelWidth = bounds.right - bounds.left;
    const pixelHeight = bounds.bottom - bounds.top;
    if (bounds.pixelCount < MIN_CELL_COLOR_PIXELS || pixelWidth < 2 || pixelHeight < 2) continue;
    const cell = expectedCells.get(ordinal);
    rectangles.push({
      tableIndex: cell.tableIndex,
      rowIndex: cell.rowIndex,
      cellIndex: cell.cellIndex,
      ordinal,
      left: bounds.left / normalizedWidth,
      top: bounds.top / normalizedHeight,
      width: pixelWidth / normalizedWidth,
      height: pixelHeight / normalizedHeight,
      pixelCount: bounds.pixelCount,
    });
  }
  return rectangles.sort((a, b) => a.ordinal - b.ordinal);
}

function coalesceGuideSegments(segments, coordinateTolerance, intervalTolerance, orientation) {
  const sorted = segments.sort((a, b) => a.coordinate - b.coordinate || a.start - b.start);
  const coordinateGroups = [];
  for (const segment of sorted) {
    let group = coordinateGroups.at(-1);
    if (!group || segment.coordinate - group.minCoordinate > coordinateTolerance) {
      group = { minCoordinate: segment.coordinate, segments: [] };
      coordinateGroups.push(group);
    }
    group.segments.push(segment);
  }

  const result = [];
  for (const group of coordinateGroups) {
    const weightedCoordinate = group.segments.reduce((sum, segment) => (
      sum + segment.coordinate * Math.max(segment.end - segment.start, intervalTolerance)
    ), 0) / group.segments.reduce((sum, segment) => (
      sum + Math.max(segment.end - segment.start, intervalTolerance)
    ), 0);
    const intervalSegments = group.segments.sort((a, b) => a.start - b.start || a.end - b.end);
    let start = null;
    let end = null;
    for (const segment of intervalSegments) {
      if (start == null || segment.start > end + intervalTolerance) {
        if (start != null) result.push({ orientation, coordinate: weightedCoordinate, start, end });
        start = segment.start;
        end = segment.end;
      } else {
        end = Math.max(end, segment.end);
      }
    }
    if (start != null) result.push({ orientation, coordinate: weightedCoordinate, start, end });
  }
  return result;
}

/** Merge near-coincident cell edges into one dotted guide line, without changing hitboxes. */
export function buildPdfCellGuideLines(rectangles, {
  rasterWidth = 1_000,
  rasterHeight = 1_000,
  tolerancePixels = 2,
} = {}) {
  if (!Array.isArray(rectangles) || !Number.isFinite(rasterWidth) || rasterWidth <= 0
    || !Number.isFinite(rasterHeight) || rasterHeight <= 0
    || !Number.isFinite(tolerancePixels) || tolerancePixels < 0) {
    throw new TypeError('Некорректные данные для пунктирной сетки PDF.');
  }
  const horizontalSegments = [];
  const verticalSegments = [];
  for (const rect of rectangles) {
    const right = rect.left + rect.width;
    const bottom = rect.top + rect.height;
    horizontalSegments.push(
      { coordinate: rect.top, start: rect.left, end: right },
      { coordinate: bottom, start: rect.left, end: right },
    );
    verticalSegments.push(
      { coordinate: rect.left, start: rect.top, end: bottom },
      { coordinate: right, start: rect.top, end: bottom },
    );
  }
  const horizontal = coalesceGuideSegments(
    horizontalSegments,
    tolerancePixels / rasterHeight,
    tolerancePixels / rasterWidth,
    'horizontal',
  );
  const vertical = coalesceGuideSegments(
    verticalSegments,
    tolerancePixels / rasterWidth,
    tolerancePixels / rasterHeight,
    'vertical',
  );
  return [...horizontal, ...vertical];
}
