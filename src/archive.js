export function createArchiveStream(zip, onProgress) {
  const stream = zip.generateInternalStream({
    type: 'uint8array',
    mimeType: 'application/zip',
    compression: 'DEFLATE',
    compressionOptions: { level: 5 },
  });

  const promise = new Promise((resolve, reject) => {
    const chunks = [];
    stream.on('data', (chunk, metadata) => {
      chunks.push(chunk);
      onProgress?.(metadata);
    });
    stream.on('error', reject);
    stream.on('end', () => resolve(new Blob(chunks, { type: 'application/zip' })));
    stream.resume();
  });

  return { stream, promise };
}
