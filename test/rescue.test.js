import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { createRescueArchive } from '../src/rescue.js';

async function names(blob) {
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  return Object.values(zip.files).filter((entry) => !entry.dir).map((entry) => entry.name).sort();
}

test('collects unsaved files into one ZIP and keeps their folders', async () => {
  const archives = [];
  const rescue = createRescueArchive({ name: 'Не записано', onArchive: (blob, filename) => archives.push({ blob, filename }) });
  await rescue.add('01-14/01-14-01/акт.pdf', new Uint8Array([1, 2]));
  await rescue.add('01-14/договор.pdf', new Uint8Array([3]));
  assert.equal(archives.length, 0);
  await rescue.finish();
  await rescue.finish();

  assert.equal(rescue.count, 2);
  assert.equal(archives.length, 1, 'повторное завершение не должно скачивать архив ещё раз');
  assert.equal(archives[0].filename, 'Не записано.zip');
  assert.deepEqual(await names(archives[0].blob), ['01-14/01-14-01/акт.pdf', '01-14/договор.pdf']);
});

test('splits a large set into parts without losing files', async () => {
  const archives = [];
  const rescue = createRescueArchive({ name: 'Не записано', maxBytes: 100, onArchive: (blob, filename) => archives.push({ blob, filename }) });
  for (let index = 1; index <= 5; index += 1) await rescue.add(`${index}.pdf`, new Uint8Array(60));
  await rescue.finish();

  assert.deepEqual(archives.map((item) => item.filename), ['Не записано (часть 1).zip', 'Не записано (часть 2).zip', 'Не записано (часть 3).zip']);
  const all = (await Promise.all(archives.map((item) => names(item.blob)))).flat();
  assert.deepEqual(all, ['1.pdf', '2.pdf', '3.pdf', '4.pdf', '5.pdf']);
});

test('does nothing when every file was written to the folder', async () => {
  const rescue = createRescueArchive({ name: 'Не записано', onArchive: () => assert.fail('архив не нужен') });
  await rescue.finish();
  assert.equal(rescue.count, 0);
});

test('keeps files queued when an archive could not be handed over', async () => {
  const archives = [];
  let broken = true;
  const rescue = createRescueArchive({
    name: 'Не записано',
    maxBytes: 10,
    onArchive: (blob, filename) => {
      if (broken) throw new Error('нет памяти');
      archives.push({ blob, filename });
    },
  });
  await rescue.add('а.pdf', new Uint8Array(20));
  assert.equal(rescue.pending, 1);
  await assert.rejects(rescue.finish(), /нет памяти/);
  assert.equal(rescue.pending, 1);

  broken = false;
  await rescue.finish();
  assert.equal(rescue.pending, 0);
  assert.deepEqual(await names(archives[0].blob), ['а.pdf']);
});

test('retries unsaved files and archives only those that still fail', async () => {
  const archives = [];
  const rescue = createRescueArchive({ name: 'Не записано', onArchive: (blob, filename) => archives.push({ blob, filename }) });
  for (const name of ['а.pdf', 'б.pdf', 'в.pdf']) await rescue.add(name, new Uint8Array([1]));
  await rescue.retry(async (name) => name !== 'б.pdf');
  assert.equal(rescue.count, 1);
  assert.equal(rescue.pending, 1);
  await rescue.finish();
  assert.deepEqual(await names(archives[0].blob), ['б.pdf']);
});
