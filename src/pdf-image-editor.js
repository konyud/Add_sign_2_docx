import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFStream,
  decodePDFRawStream,
} from 'pdf-lib';

const CONTENTS_NAME = PDFName.of('Contents');
const XOBJECT_NAME = PDFName.of('XObject');
const SUBTYPE_NAME = PDFName.of('Subtype');
const IMAGE_NAME = PDFName.of('Image');
const IDENTITY_MATRIX = [1, 0, 0, 1, 0, 0];

function isWhitespace(code) {
  return code === 0 || code === 9 || code === 10 || code === 12 || code === 13 || code === 32;
}

function isDelimiter(code) {
  return isWhitespace(code) || '()<>[]{}/%'.includes(String.fromCharCode(code));
}

function decodeName(bytes) {
  let value = '';
  for (let index = 1; index < bytes.length; index += 1) {
    const code = bytes[index];
    if (code === 35 && index + 2 < bytes.length) {
      const escaped = Number.parseInt(String.fromCharCode(bytes[index + 1], bytes[index + 2]), 16);
      if (Number.isFinite(escaped)) {
        value += String.fromCharCode(escaped);
        index += 2;
        continue;
      }
    }
    value += String.fromCharCode(code);
  }
  return value;
}

function readToken(bytes, start) {
  let index = start;
  const first = bytes[index];
  if (first === 37) {
    while (index < bytes.length && bytes[index] !== 10 && bytes[index] !== 13) index += 1;
    return { type: 'skip', value: '', start, end: index };
  }
  if (first === 40) {
    let depth = 1;
    index += 1;
    while (index < bytes.length && depth) {
      const code = bytes[index++];
      if (code === 92) {
        if (index < bytes.length) index += 1;
      } else if (code === 40) depth += 1;
      else if (code === 41) depth -= 1;
    }
    return { type: 'operand', value: '', start, end: index };
  }
  if (first === 60 && bytes[index + 1] !== 60) {
    index += 1;
    while (index < bytes.length && bytes[index] !== 62) index += 1;
    if (index < bytes.length) index += 1;
    return { type: 'operand', value: '', start, end: index };
  }
  if (first === 60 && bytes[index + 1] === 60) {
    return { type: 'delimiter', value: '<<', start, end: index + 2 };
  }
  if (first === 62 && bytes[index + 1] === 62) {
    return { type: 'delimiter', value: '>>', start, end: index + 2 };
  }
  if (first === 47) {
    index += 1;
    while (index < bytes.length && !isDelimiter(bytes[index])) index += 1;
    return { type: 'name', value: decodeName(bytes.subarray(start, index)), start, end: index };
  }
  if ('[]{}'.includes(String.fromCharCode(first))) {
    return { type: 'delimiter', value: String.fromCharCode(first), start, end: index + 1 };
  }
  while (index < bytes.length && !isDelimiter(bytes[index])) index += 1;
  if (index === start) index += 1;
  const value = String.fromCharCode(...bytes.subarray(start, Math.min(index, start + 256)));
  return { type: /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[Ee][-+]?\d+)?$/.test(value) ? 'number' : 'word', value, start, end: index };
}

function skipInlineImage(bytes, start) {
  let index = start;
  let foundData = false;
  while (index < bytes.length) {
    while (index < bytes.length && isWhitespace(bytes[index])) index += 1;
    const token = readToken(bytes, index);
    if (token.type === 'word' && token.value === 'ID') {
      index = token.end;
      if (isWhitespace(bytes[index])) index += 1;
      foundData = true;
      break;
    }
    if (token.end <= index) break;
    index = token.end;
  }
  if (!foundData) return bytes.length;
  for (index += 1; index < bytes.length - 2; index += 1) {
    if (bytes[index] !== 69 || bytes[index + 1] !== 73) continue;
    if (isWhitespace(bytes[index - 1]) && (isWhitespace(bytes[index + 2]) || '()<>[]{}/%'.includes(String.fromCharCode(bytes[index + 2])))) {
      return index + 2;
    }
  }
  return bytes.length;
}

function multiplyMatrices(left, right) {
  const [a1, b1, c1, d1, e1, f1] = left;
  const [a2, b2, c2, d2, e2, f2] = right;
  return [
    a1 * a2 + c1 * b2,
    b1 * a2 + d1 * b2,
    a1 * c2 + c1 * d2,
    b1 * c2 + d1 * d2,
    a1 * e2 + c1 * f2 + e1,
    b1 * e2 + d1 * f2 + f1,
  ];
}

function transformPoint(matrix, x, y) {
  return [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]];
}

function invertMatrix(matrix) {
  const [a, b, c, d, e, f] = matrix;
  const determinant = a * d - b * c;
  if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-10) {
    throw new Error('Не удалось восстановить координаты страницы PDF для переноса изображения.');
  }
  return [
    d / determinant,
    -b / determinant,
    -c / determinant,
    a / determinant,
    (c * f - d * e) / determinant,
    (b * e - a * f) / determinant,
  ];
}

function boundsFromPoints(points) {
  return {
    x0: Math.min(...points.map(([x]) => x)),
    y0: Math.min(...points.map(([, y]) => y)),
    x1: Math.max(...points.map(([x]) => x)),
    y1: Math.max(...points.map(([, y]) => y)),
  };
}

function boundsFromMatrix(matrix) {
  return boundsFromPoints([
    transformPoint(matrix, 0, 0),
    transformPoint(matrix, 1, 0),
    transformPoint(matrix, 0, 1),
    transformPoint(matrix, 1, 1),
  ]);
}

function rectanglePoints(matrix, x, y, width, height) {
  return [
    transformPoint(matrix, x, y),
    transformPoint(matrix, x + width, y),
    transformPoint(matrix, x + width, y + height),
    transformPoint(matrix, x, y + height),
  ];
}

function isAxisAlignedRectangle(points) {
  return points.every((point, index) => {
    const next = points[(index + 1) % points.length];
    return Math.abs(point[0] - next[0]) < 1e-5 || Math.abs(point[1] - next[1]) < 1e-5;
  });
}

function intersectBounds(left, right) {
  return {
    x0: Math.max(left.x0, right.x0),
    y0: Math.max(left.y0, right.y0),
    x1: Math.min(left.x1, right.x1),
    y1: Math.min(left.y1, right.y1),
  };
}

function isBoundsInside(inner, outer, tolerance = 0.1) {
  return inner.x0 >= outer.x0 - tolerance && inner.y0 >= outer.y0 - tolerance
    && inner.x1 <= outer.x1 + tolerance && inner.y1 <= outer.y1 + tolerance;
}

function getPageContents(page) {
  const contents = page.node.Contents();
  if (!contents) return new Uint8Array();
  const context = page.node.context;
  const entries = contents instanceof PDFArray
    ? Array.from({ length: contents.size() }, (_, index) => context.lookup(contents.get(index), PDFStream))
    : [contents];
  const chunks = [];
  let byteLength = 0;
  for (const stream of entries) {
    if (!(stream instanceof PDFStream)) continue;
    const bytes = decodePDFRawStream(stream).getBytes();
    chunks.push(bytes, Uint8Array.of(10));
    byteLength += bytes.byteLength + 1;
  }
  const combined = new Uint8Array(byteLength);
  let offset = 0;
  for (const chunk of chunks) {
    combined.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return combined;
}

function bytesToLatin1(bytes) {
  const parts = [];
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    parts.push(String.fromCharCode(...bytes.subarray(offset, offset + chunkSize)));
  }
  return parts.join('');
}

function latin1ToBytes(value) {
  const result = new Uint8Array(value.length);
  for (let index = 0; index < value.length; index += 1) result[index] = value.charCodeAt(index) & 0xff;
  return result;
}

function readPdfNumber(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : null;
}

function getImageResources(page) {
  const resources = page.node.Resources();
  const xObjects = resources?.lookupMaybe(XOBJECT_NAME, PDFDict);
  if (!xObjects) return new Map();
  const context = page.node.context;
  const images = new Map();
  for (const [key, reference] of xObjects.entries()) {
    const object = context.lookupMaybe(reference, PDFStream);
    const subtype = object?.dict?.lookupMaybe(SUBTYPE_NAME, PDFName);
    if (subtype?.asString() === IMAGE_NAME.asString()) {
      images.set(key.asString().slice(1), object);
    }
  }
  return images;
}

function scanPageImages(page, pageIndex) {
  const content = getPageContents(page);
  if (!content.byteLength) return [];
  const bytes = content;
  const images = getImageResources(page);
  const occurrences = new Map();
  const graphicsStack = [];
  const imageOperations = [];
  const pathConstructionOperators = new Set(['m', 'l', 'c', 'v', 'y', 'h']);
  const pathEndingOperators = new Set(['n', 'S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*']);
  const cropBox = page.getCropBox();
  const pageBounds = {
    x0: cropBox.x,
    y0: cropBox.y,
    x1: cropBox.x + cropBox.width,
    y1: cropBox.y + cropBox.height,
  };
  let matrix = [...IDENTITY_MATRIX];
  let clipBounds = null;
  let clipUnknown = false;
  let rootClipActive = false;
  let graphicsStateOperators = [];
  let pathBounds = null;
  let pathHasRectangle = false;
  let pathUnknown = false;
  let pendingClip = false;
  let operands = [];
  let index = 0;
  while (index < bytes.length) {
    if (isWhitespace(bytes[index])) {
      index += 1;
      continue;
    }
    const token = readToken(bytes, index);
    index = token.end;
    if (token.type === 'skip') continue;
    if (token.type === 'delimiter') {
      operands.push(token);
      continue;
    }
    if (token.type === 'name' || token.type === 'number' || token.type === 'operand') {
      operands.push(token);
      continue;
    }
    if (token.type !== 'word') continue;

    if (token.value === 'BI') {
      index = skipInlineImage(bytes, index);
      operands = [];
      continue;
    }
    if (token.value === 'q') {
      graphicsStack.push({
        matrix: [...matrix],
        clipBounds: clipBounds ? { ...clipBounds } : null,
        clipUnknown,
        graphicsStateOperators: [...graphicsStateOperators],
      });
    } else if (token.value === 'Q') {
      const graphicsState = graphicsStack.pop();
      matrix = graphicsState?.matrix || [...IDENTITY_MATRIX];
      clipBounds = graphicsState?.clipBounds || null;
      clipUnknown = graphicsState?.clipUnknown || false;
      graphicsStateOperators = graphicsState?.graphicsStateOperators || [];
    } else if (token.value === 'cm') {
      const values = operands.slice(-6).map((item) => item.type === 'number' ? readPdfNumber(item.value) : null);
      if (values.length === 6 && values.every(Number.isFinite)) matrix = multiplyMatrices(matrix, values);
    } else if (token.value === 're') {
      const values = operands.slice(-4).map((item) => item.type === 'number' ? readPdfNumber(item.value) : null);
      const points = values.length === 4 && values.every(Number.isFinite)
        ? rectanglePoints(matrix, values[0], values[1], values[2], values[3]) : [];
      if (points.length && isAxisAlignedRectangle(points) && !pathHasRectangle && !pathUnknown) {
        pathBounds = boundsFromPoints(points);
        pathHasRectangle = true;
      } else {
        pathUnknown = true;
      }
    } else if (pathConstructionOperators.has(token.value)) {
      pathUnknown = true;
    } else if (token.value === 'W' || token.value === 'W*') {
      pendingClip = true;
    } else if (pathEndingOperators.has(token.value)) {
      if (pendingClip) {
        if (!graphicsStack.length) rootClipActive = true;
        if (!pathBounds || pathUnknown) {
          clipUnknown = true;
        } else if (!clipUnknown) {
          clipBounds = clipBounds ? intersectBounds(clipBounds, pathBounds) : pathBounds;
        }
      }
      pathBounds = null;
      pathHasRectangle = false;
      pathUnknown = false;
      pendingClip = false;
    } else if (token.value === 'gs') {
      const name = operands.at(-1);
      if (name?.type === 'name') {
        graphicsStateOperators.push(bytesToLatin1(bytes.subarray(name.start, name.end)));
      }
    } else if (token.value === 'Do') {
      const name = operands.at(-1);
      if (name?.type === 'name') {
        const occurrence = occurrences.get(name.value) || 0;
        occurrences.set(name.value, occurrence + 1);
        if (images.has(name.value)) {
          imageOperations.push({
            id: `${pageIndex}:${name.value}:${occurrence}`,
            pageIndex,
            resourceName: name.value,
            occurrence,
            bounds: boundsFromMatrix(matrix),
            matrix: [...matrix],
            pageBounds: { ...pageBounds },
            clipBounds: clipBounds ? { ...clipBounds } : null,
            clipUnknown,
            graphicsStateOperators: [...graphicsStateOperators],
            nameStart: name.start,
            nameEnd: name.end,
            rawResourceName: bytesToLatin1(bytes.subarray(name.start, name.end)),
            doEnd: token.end,
          });
        }
      }
    }
    operands = [];
  }
  const clipCanEscape = !rootClipActive && graphicsStack.length === 0;
  const pageEndMatrix = [...matrix];
  return imageOperations.map((image) => ({
    ...image,
    clipCanEscape,
    pageEndMatrix,
  }));
}

function getPageImageOperations(document, pageIndex) {
  const page = document.getPages()[pageIndex];
  if (!page) throw new Error(`Страница ${pageIndex + 1} не найдена.`);
  return scanPageImages(page, pageIndex);
}

export async function inspectPdfImages(pdfBytes) {
  const document = await PDFDocument.load(pdfBytes, { updateMetadata: false });
  return document.getPages().flatMap((_, pageIndex) => getPageImageOperations(document, pageIndex));
}

function formatPdfNumber(value) {
  if (!Number.isFinite(value)) return '0';
  return Number(value.toFixed(5)).toString();
}

function getLocalTranslation(matrix, deltaX, deltaY) {
  const [a, b, c, d] = matrix;
  const determinant = a * d - b * c;
  if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-10) {
    throw new Error('Не удалось вычислить координаты выбранного изображения.');
  }
  return [
    (d * deltaX - c * deltaY) / determinant,
    (-b * deltaX + a * deltaY) / determinant,
  ];
}

function findCurrentImage(content, page, image) {
  const currentImage = scanPageImages(page, image.pageIndex).find((item) => (
    item.resourceName === image.resourceName && item.occurrence === image.occurrence
  ));
  if (!currentImage) throw new Error('Выбранное изображение больше не найдено в PDF.');
  const rawName = content.slice(currentImage.nameStart, currentImage.nameEnd);
  if (rawName !== currentImage.rawResourceName) {
    throw new Error('Имя объекта изображения в PDF содержит кодировку, которую редактор не поддерживает.');
  }
  return currentImage;
}

function writePageContents(page, content) {
  const stream = page.node.context.flateStream(latin1ToBytes(content));
  page.node.set(CONTENTS_NAME, page.node.context.register(stream));
}

function rewriteImageOperation(page, image, { deltaX = 0, deltaY = 0, scaleX = 1, scaleY = 1 } = {}) {
  if (![deltaX, deltaY, scaleX, scaleY].every(Number.isFinite) || scaleX <= 0 || scaleY <= 0
    || scaleX > 20 || scaleY > 20) {
    throw new Error('Недопустимые координаты или размер изображения.');
  }
  const content = bytesToLatin1(getPageContents(page));
  const currentImage = findCurrentImage(content, page, image);
  const [localX, localY] = getLocalTranslation(currentImage.matrix, deltaX, deltaY);
  // Scale in image-local coordinates around its center, then translate in page coordinates.
  const translateX = localX + (1 - scaleX) / 2;
  const translateY = localY + (1 - scaleY) / 2;
  const transformedMatrix = multiplyMatrices(currentImage.matrix, [scaleX, 0, 0, scaleY, translateX, translateY]);
  const transformedBounds = boundsFromMatrix(transformedMatrix);
  if (!isBoundsInside(transformedBounds, currentImage.pageBounds)) {
    throw new Error('Изменение выйдет за видимые границы страницы PDF. Оно отменено, чтобы рисунок не оказался частично за листом.');
  }
  const escapesClip = currentImage.clipUnknown
    || (currentImage.clipBounds && !isBoundsInside(transformedBounds, currentImage.clipBounds));
  if (escapesClip && !currentImage.clipCanEscape) {
    throw new Error('У этой страницы нет безопасной точки вне маски PDF. Изображение не изменено; пришлите тестовый PDF для поддержки его обрезки.');
  }

  let updatedContent;
  if (escapesClip) {
    const pageSpaceMatrix = multiplyMatrices(invertMatrix(currentImage.pageEndMatrix), transformedMatrix);
    const graphicsState = currentImage.graphicsStateOperators.map((name) => `${name} gs`).join('\n');
    const appendedOperation = `\nq\n${graphicsState ? `${graphicsState}\n` : ''}${pageSpaceMatrix.map(formatPdfNumber).join(' ')} cm\n${currentImage.rawResourceName} Do\nQ\n`;
    updatedContent = `${content.slice(0, currentImage.nameStart)}${content.slice(currentImage.doEnd)}${appendedOperation}`;
  } else {
    const transform = ` ${formatPdfNumber(scaleX)} 0 0 ${formatPdfNumber(scaleY)} ${formatPdfNumber(translateX)} ${formatPdfNumber(translateY)} cm`;
    const replacement = `q\n${transform}\n${content.slice(currentImage.nameStart, currentImage.doEnd)}\nQ`;
    updatedContent = `${content.slice(0, currentImage.nameStart)}${replacement}${content.slice(currentImage.doEnd)}`;
  }
  writePageContents(page, updatedContent);
}

function removeImageOperation(page, image) {
  const content = bytesToLatin1(getPageContents(page));
  const currentImage = findCurrentImage(content, page, image);
  const updatedContent = `${content.slice(0, currentImage.nameStart)}${content.slice(currentImage.doEnd)}`;
  writePageContents(page, updatedContent);
}

export async function transformPdfImages(pdfBytes, transformations) {
  if (!Array.isArray(transformations) || !transformations.length) return new Uint8Array(pdfBytes);
  const document = await PDFDocument.load(pdfBytes, { updateMetadata: false });
  for (const transformation of transformations) {
    if (!transformation?.image) continue;
    const deltaX = Number(transformation.deltaX ?? 0);
    const deltaY = Number(transformation.deltaY ?? 0);
    const scaleX = Number(transformation.scaleX ?? 1);
    const scaleY = Number(transformation.scaleY ?? 1);
    if (![deltaX, deltaY, scaleX, scaleY].every(Number.isFinite)) {
      throw new Error('Недопустимые координаты или размер изображения.');
    }
    if (Math.abs(deltaX) < 1e-5 && Math.abs(deltaY) < 1e-5
      && Math.abs(scaleX - 1) < 1e-5 && Math.abs(scaleY - 1) < 1e-5) continue;
    const page = document.getPages()[transformation.image.pageIndex];
    if (!page) throw new Error(`Страница ${transformation.image.pageIndex + 1} не найдена.`);
    rewriteImageOperation(page, transformation.image, { deltaX, deltaY, scaleX, scaleY });
  }
  return document.save({ useObjectStreams: false });
}

export async function movePdfImages(pdfBytes, moves) {
  return transformPdfImages(pdfBytes, moves?.map((move) => ({
    ...move,
    scaleX: 1,
    scaleY: 1,
  })) || moves);
}

export async function resizePdfImages(pdfBytes, resizes) {
  return transformPdfImages(pdfBytes, resizes?.map((resize) => ({
    ...resize,
    deltaX: 0,
    deltaY: 0,
  })) || resizes);
}

export async function deletePdfImages(pdfBytes, images) {
  if (!Array.isArray(images) || !images.length) return new Uint8Array(pdfBytes);
  const document = await PDFDocument.load(pdfBytes, { updateMetadata: false });
  const ordered = [...images].filter((image) => image && Number.isInteger(image.pageIndex))
    .sort((left, right) => left.pageIndex - right.pageIndex
      || left.resourceName.localeCompare(right.resourceName)
      || right.occurrence - left.occurrence);
  for (const image of ordered) {
    const page = document.getPages()[image.pageIndex];
    if (!page) throw new Error(`Страница ${image.pageIndex + 1} не найдена.`);
    removeImageOperation(page, image);
  }
  return document.save({ useObjectStreams: false });
}

export async function addPdfImage(pdfBytes, {
  pageIndex,
  imageBytes,
  mimeType,
  x,
  y,
  width,
  height,
} = {}) {
  if (!Number.isInteger(pageIndex) || pageIndex < 0) throw new Error('Не выбрана страница для вставки изображения.');
  if (!imageBytes?.byteLength) throw new Error('Файл изображения пуст.');
  const normalizedType = String(mimeType || '').toLowerCase().split(';')[0].trim();
  const document = await PDFDocument.load(pdfBytes, { updateMetadata: false });
  const page = document.getPages()[pageIndex];
  if (!page) throw new Error(`Страница ${pageIndex + 1} не найдена.`);
  let embeddedImage;
  try {
    if (normalizedType === 'image/png') embeddedImage = await document.embedPng(imageBytes);
    else if (normalizedType === 'image/jpeg' || normalizedType === 'image/jpg') embeddedImage = await document.embedJpg(imageBytes);
    else throw new Error('Добавить можно только изображение PNG или JPG.');
  } catch (error) {
    if (error.message === 'Добавить можно только изображение PNG или JPG.') throw error;
    throw new Error(`Не удалось прочитать изображение: ${error.message || 'проверьте формат файла.'}`);
  }
  const pageWidth = page.getWidth();
  const pageHeight = page.getHeight();
  const requestedWidth = Number(width);
  const aspectRatio = embeddedImage.width / embeddedImage.height;
  const drawWidth = Number.isFinite(requestedWidth) && requestedWidth > 0
    ? requestedWidth
    : Math.min(144, pageWidth * 0.24, pageHeight * 0.24 * aspectRatio);
  const drawHeight = Number.isFinite(Number(height)) && Number(height) > 0
    ? Number(height)
    : drawWidth / aspectRatio;
  const drawX = Number.isFinite(Number(x)) ? Number(x) : (pageWidth - drawWidth) / 2;
  const drawY = Number.isFinite(Number(y)) ? Number(y) : (pageHeight - drawHeight) / 2;
  if (![drawX, drawY, drawWidth, drawHeight].every(Number.isFinite) || drawWidth <= 0 || drawHeight <= 0) {
    throw new Error('Не удалось определить размер и положение изображения.');
  }
  page.drawImage(embeddedImage, { x: drawX, y: drawY, width: drawWidth, height: drawHeight });
  return document.save({ useObjectStreams: false });
}
