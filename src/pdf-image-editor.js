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

function boundsFromMatrix(matrix) {
  const points = [
    transformPoint(matrix, 0, 0),
    transformPoint(matrix, 1, 0),
    transformPoint(matrix, 0, 1),
    transformPoint(matrix, 1, 1),
  ];
  return {
    x0: Math.min(...points.map(([x]) => x)),
    y0: Math.min(...points.map(([, y]) => y)),
    x1: Math.max(...points.map(([x]) => x)),
    y1: Math.max(...points.map(([, y]) => y)),
  };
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
  let matrix = [...IDENTITY_MATRIX];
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
      graphicsStack.push([...matrix]);
    } else if (token.value === 'Q') {
      matrix = graphicsStack.pop() || [...IDENTITY_MATRIX];
    } else if (token.value === 'cm') {
      const values = operands.slice(-6).map((item) => item.type === 'number' ? readPdfNumber(item.value) : null);
      if (values.length === 6 && values.every(Number.isFinite)) matrix = multiplyMatrices(matrix, values);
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
  return imageOperations;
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

function rewriteImageOperation(page, image, deltaX, deltaY) {
  const contentBytes = getPageContents(page);
  const content = bytesToLatin1(contentBytes);
  const currentImage = scanPageImages(page, image.pageIndex).find((item) => (
    item.resourceName === image.resourceName && item.occurrence === image.occurrence
  ));
  if (!currentImage) throw new Error('Выбранное изображение больше не найдено в PDF.');
  const [localX, localY] = getLocalTranslation(currentImage.matrix, deltaX, deltaY);
  const rawName = content.slice(currentImage.nameStart, currentImage.nameEnd);
  if (rawName !== currentImage.rawResourceName) {
    throw new Error('Имя объекта изображения в PDF содержит кодировку, которую редактор не поддерживает.');
  }
  const replacement = `q\n1 0 0 1 ${formatPdfNumber(localX)} ${formatPdfNumber(localY)} cm\n${content.slice(currentImage.nameStart, currentImage.doEnd)}\nQ`;
  const updatedContent = `${content.slice(0, currentImage.nameStart)}${replacement}${content.slice(currentImage.doEnd)}`;
  const stream = page.node.context.flateStream(latin1ToBytes(updatedContent));
  page.node.set(CONTENTS_NAME, page.node.context.register(stream));
}

export async function movePdfImages(pdfBytes, moves) {
  if (!Array.isArray(moves) || !moves.length) return new Uint8Array(pdfBytes);
  const document = await PDFDocument.load(pdfBytes, { updateMetadata: false });
  for (const move of moves) {
    if (!move?.image || !Number.isFinite(move.deltaX) || !Number.isFinite(move.deltaY)
      || (Math.abs(move.deltaX) < 1e-5 && Math.abs(move.deltaY) < 1e-5)) continue;
    const page = document.getPages()[move.image.pageIndex];
    if (!page) throw new Error(`Страница ${move.image.pageIndex + 1} не найдена.`);
    rewriteImageOperation(page, move.image, move.deltaX, move.deltaY);
  }
  return document.save({ useObjectStreams: false });
}
