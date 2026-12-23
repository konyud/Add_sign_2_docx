/**
 * Собирает ZIP потоком, чтобы сборку можно было приостановить, и сообщает о прогрессе.
 * JSZip не имеет отдельного события прогресса: у потока есть только data, end и error,
 * а метаданные ({ percent, currentFile }) приходят вторым аргументом события data.
 *
 * onStream получает поток до начала сборки — через него работают пауза и продолжение.
 */
export function generateArchive(zip, { onProgress, onStream } = {}) {
  const stream = zip.generateInternalStream({
    type: 'uint8array',
    mimeType: 'application/zip',
    compression: 'DEFLATE',
    compressionOptions: { level: 5 },
  });
  onStream?.(stream);
  return new Promise((resolve, reject) => {
    const chunks = [];
    stream.on('data', (chunk, metadata) => {
      chunks.push(chunk);
      onProgress?.(metadata);
    });
    stream.on('error', reject);
    stream.on('end', () => resolve(new Blob(chunks, { type: 'application/zip' })));
    stream.resume();
  });
}
