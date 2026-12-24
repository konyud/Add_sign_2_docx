import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { generateArchive } from '../src/archive.js';

function sampleZip() {
  const zip = new JSZip();
  zip.file('Договоры/акт.docx', new Uint8Array(200_000).map((_, index) => (index * 31) % 251));
  zip.file('Договоры/акт.pdf', new Uint8Array([1, 2, 3]));
  return zip;
}

test('builds a readable ZIP and reports progress up to 100%', async () => {
  const percents = [];
  const blob = await generateArchive(sampleZip(), { onProgress: ({ percent }) => percents.push(percent) });

  assert.equal(blob.type, 'application/zip');
  const restored = await JSZip.loadAsync(await blob.arrayBuffer());
  assert.equal((await restored.file('Договоры/акт.docx').async('uint8array')).length, 200_000);
  assert.deepEqual(await restored.file('Договоры/акт.pdf').async('uint8array'), new Uint8Array([1, 2, 3]));
  assert.ok(percents.length > 1, 'прогресс должен приходить по ходу сборки');
  assert.equal(Math.round(percents.at(-1)), 100);
});

test('can be paused and resumed through the exposed stream', async () => {
  let stream;
  let paused = false;
  let finished = false;
  const archive = generateArchive(sampleZip(), {
    onStream: (value) => { stream = value; },
    onProgress: () => {
      if (paused) return;
      paused = true;
      stream.pause();
    },
  }).then((blob) => { finished = true; return blob; });

  await new Promise((resolve) => { setTimeout(resolve, 60); });
  assert.equal(paused, true);
  assert.equal(finished, false, 'на паузе сборка не должна завершаться');
  stream.resume();
  const restored = await JSZip.loadAsync(await (await archive).arrayBuffer());
  assert.equal((await restored.file('Договоры/акт.docx').async('uint8array')).length, 200_000);
});

test('rejects when an archived file cannot be read', async () => {
  const zip = new JSZip();
  zip.file('сбой.docx', Promise.reject(new Error('файл недоступен')));
  await assert.rejects(generateArchive(zip), /файл недоступен/);
});
