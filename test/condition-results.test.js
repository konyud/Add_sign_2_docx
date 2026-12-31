import test from 'node:test';
import assert from 'node:assert/strict';
import { summarizeConditionalFallback } from '../src/condition-results.js';

const placements = [{ id: 'conditional-one' }];
const assets = [{ id: 'fallback', name: 'Запасная.png' }];

function selection({ issue = '' } = {}) {
  return { placement: placements[0], assetId: 'fallback', usedFallback: true, issue };
}

test('reports the default image and possible FIO table mismatch when an existing cell has no matching rule', () => {
  const summary = summarizeConditionalFallback({
    selections: [selection()],
    placements,
    assets,
  });

  assert.match(summary.message, /не нашлось совпадающего правила/);
  assert.match(summary.message, /Возможна проблема с выбранной таблицей/);
  assert.match(summary.message, /применён файл по умолчанию/);
  assert.match(summary.note, /позиция 1: «Запасная\.png»/);
});

test('reports a missing or unreadable FIO cell separately from an unmatched value', () => {
  const summary = summarizeConditionalFallback({
    selections: [selection({ issue: 'Ячейка таблицы не найдена.' })],
    placements,
    assets,
  });

  assert.match(summary.message, /Не удалось прочитать выбранную ячейку ФИО/);
  assert.match(summary.note, /Проблемы чтения ячейки/);
  assert.doesNotMatch(summary.message, /не нашлось совпадающего правила/);
});

test('does not report a fallback when a conditional rule matched', () => {
  assert.equal(summarizeConditionalFallback({
    selections: [{ placement: placements[0], assetId: 'fallback', usedFallback: false }],
    placements,
    assets,
  }), null);
});
