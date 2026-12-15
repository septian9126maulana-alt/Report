import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import {
  buildItrListPayload,
  buildItrPayload,
  buildItrReportPayload,
  buildPoReportPayload,
  buildStorePayload,
  clampStr,
  safeNum,
  safeStatus,
  sanitizeDocId,
} from './firestoreSanitize';
import {
  SEED_ITR_LIST_RECORDS,
  SEED_ITR_RECORDS,
  SEED_ITR_REPORT_RECORDS,
  SEED_SO_REPORT_RECORDS,
  SEED_STORES,
} from '../data/seedData';

const blueprint = JSON.parse(
  fs.readFileSync(path.resolve(process.cwd(), 'firebase-blueprint.json'), 'utf8')
) as {
  entities: Record<string, { required: string[]; properties: Record<string, { maxLength?: number }> }>;
};

test('sanitizeDocId enforces ^[a-zA-Z0-9_-]+$ and <= 128 chars', () => {
  assert.equal(sanitizeDocId('itr-123_ABC', 'itr'), 'itr-123_ABC');
  assert.match(sanitizeDocId('bad$id/with spaces..*', 'itr'), /^[a-zA-Z0-9_-]{1,128}$/);
  assert.match(sanitizeDocId('', 'itr'), /^itr_[a-zA-Z0-9_-]+$/);
  assert.equal(sanitizeDocId('a'.repeat(200), 'itr').length, 128);
});

test('clampStr, safeNum, and safeStatus enforce schema bounds cleanly', () => {
  assert.equal(clampStr('x'.repeat(600), 500).length, 500);
  assert.equal(clampStr(null, 50), '');
  assert.equal(safeNum('1,250.5'), 1250.5);
  assert.equal(safeNum('not-a-number'), 0);
  assert.equal(safeStatus('Closed'), 'Closed');
  assert.equal(safeStatus(''), '');
});

test('all payload builders match firebase-blueprint.json properties (minus timestamps), include all required keys, and enforce maxLength bounds', () => {
  const checkEntity = (entityName: string, payload: Record<string, unknown>) => {
    const def = blueprint.entities[entityName];
    const expectedKeys = Object.keys(def.properties).filter((k) => k !== 'createdAt' && k !== 'updatedAt').sort();
    const requiredKeys = def.required.filter((k) => k !== 'createdAt' && k !== 'updatedAt');
    const actualKeys = Object.keys(payload).sort();
    assert.deepEqual(actualKeys, expectedKeys, `Key mismatch for ${entityName}`);
    for (const reqKey of requiredKeys) {
      assert.ok(reqKey in payload, `Missing required key ${entityName}.${reqKey}`);
    }

    for (const [key, prop] of Object.entries(def.properties)) {
      if (key === 'createdAt' || key === 'updatedAt') continue;
      if (prop.maxLength !== undefined) {
        const val = payload[key];
        assert.equal(typeof val, 'string', `${entityName}.${key} must be string`);
        assert.ok(
          (val as string).length <= prop.maxLength,
          `${entityName}.${key} exceeds maxLength ${prop.maxLength}`
        );
      }
    }
  };

  checkEntity(
    'ItrRecord',
    buildItrPayload(
      { ...SEED_ITR_RECORDS[0], remarks: 'R'.repeat(999), driver: 'D'.repeat(250), placeOfArrival: 'A'.repeat(300) },
      'uid1',
      'uid1'
    )
  );
  checkEntity('ItrReportRecord', buildItrReportPayload(SEED_ITR_REPORT_RECORDS[0], 'uid1', 'uid1'));
  checkEntity(
    'PoReportRecord',
    buildPoReportPayload(
      { ...SEED_SO_REPORT_RECORDS[0], awb: 'W'.repeat(250), received: 'R'.repeat(250) },
      'uid1',
      'uid1'
    )
  );
  checkEntity('ItrListRecord', buildItrListPayload(SEED_ITR_LIST_RECORDS[0], 'uid1', 'uid1'));
  checkEntity('StoreItem', buildStorePayload(SEED_STORES[0], 'uid1', 'uid1'));
});
