export const MAX_PDF_BATCH_FILES = 8;
export const MAX_PDF_BATCH_BYTES = 80 * 1024 * 1024;
export const OFFICE_CONVERSION_TIMEOUT_MS = 10 * 60 * 1000;
export const OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS = 5 * 60 * 1000;
export const OFFICE_CONVERSION_TIMEOUT_MINUTES = OFFICE_CONVERSION_TIMEOUT_MS / 60_000;
export const OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MINUTES = OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS / 60_000;

export function chunkPdfJobs(jobs, maxFiles = MAX_PDF_BATCH_FILES, maxBytes = MAX_PDF_BATCH_BYTES) {
  const batches = [];
  let batch = [];
  let byteLength = 0;

  for (const job of jobs) {
    const size = Number(job.bytes?.byteLength ?? job.bytes?.size ?? 0);
    if (batch.length && (batch.length >= maxFiles || byteLength + size > maxBytes)) {
      batches.push(batch);
      batch = [];
      byteLength = 0;
    }
    batch.push(job);
    byteLength += size;
  }

  if (batch.length) batches.push(batch);
  return batches;
}
