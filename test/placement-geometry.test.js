import test from 'node:test';
import assert from 'node:assert/strict';
import { getPlacementGeometryForAsset, resolvePlacementForAsset } from '../src/placement-geometry.js';

const placement = () => ({
  id: 'place-1',
  assetId: 'fallback',
  x: 0.3,
  y: 0.4,
  width: 0.2,
  condition: { rules: [{ matchText: 'Иванов', assetId: 'ivanov' }] },
});

test('conditional asset geometry inherits the shared placement until adjusted', () => {
  const item = placement();
  const inherited = getPlacementGeometryForAsset(item, 'ivanov');
  assert.deepEqual(inherited, { x: 0.3, y: 0.4, width: 0.2 });
  assert.notEqual(inherited, item);
  assert.equal(item.condition.assetAdjustments, undefined);
});

test('conditional asset adjustments are independent and do not alter the fallback', () => {
  const item = placement();
  const alternate = getPlacementGeometryForAsset(item, 'ivanov', { create: true });
  alternate.x = 0.42;
  alternate.y = 0.37;
  alternate.width = 0.14;

  assert.deepEqual(item, {
    id: 'place-1', assetId: 'fallback', x: 0.3, y: 0.4, width: 0.2,
    condition: {
      rules: [{ matchText: 'Иванов', assetId: 'ivanov' }],
      assetAdjustments: { ivanov: { x: 0.42, y: 0.37, width: 0.14 } },
    },
  });
  assert.deepEqual(resolvePlacementForAsset(item, 'ivanov'), {
    ...item,
    assetId: 'ivanov',
    x: 0.42,
    y: 0.37,
    width: 0.14,
  });
  assert.equal(resolvePlacementForAsset(item, 'fallback').width, 0.2);
});

test('uses an existing asset adjustment if that conditional asset later becomes the fallback', () => {
  const item = placement();
  item.assetId = 'ivanov';
  item.condition.assetAdjustments = { ivanov: { x: 0.41, y: 0.52, width: 0.17 } };
  const geometry = getPlacementGeometryForAsset(item, 'ivanov');
  assert.deepEqual(geometry, { x: 0.41, y: 0.52, width: 0.17 });
  assert.notEqual(geometry, item);
  assert.equal(resolvePlacementForAsset(item, 'ivanov').width, 0.17);
});

test('fallback asset resolves to base geometry and asset changes do not mutate the model', () => {
  const item = placement();
  const resolved = resolvePlacementForAsset(item, 'fallback');
  assert.equal(resolved.x, item.x);
  assert.equal(resolved.assetId, 'fallback');
  assert.equal(item.condition.assetAdjustments, undefined);
});
