import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

const rulesPath = path.resolve(process.cwd(), 'firestore.rules');
const blueprintPath = path.resolve(process.cwd(), 'firebase-blueprint.json');
const rulesText = fs.readFileSync(rulesPath, 'utf8');
const blueprint = JSON.parse(fs.readFileSync(blueprintPath, 'utf8')) as {
  entities: Record<string, { required?: string[]; properties: Record<string, { maxLength?: number }> }>;
  firestore: Record<string, unknown>;
};

test('firestore.rules begins with rules_version 2 and default-deny safety net', () => {
  assert.match(rulesText, /^rules_version = '2';/);
  assert.match(rulesText, /match \/\{document=\*\*\} \{\s*allow read, write: if false;\s*\}/);
});

test('every collection in firebase-blueprint.json has a matching block in firestore.rules', () => {
  const expectedSegments = [
    'match /users/{userId}',
    'match /workspaces/{workspaceId}',
    'match /members/{memberId}',
    'match /itr_records/{recordId}',
    'match /itr_report_records/{recordId}',
    'match /so_report_records/{recordId}',
    'match /intercompany_report_records/{recordId}',
    'match /itr_list_records/{recordId}',
    'match /stores/{storeId}',
    'match /sessions/{sessionId}',
    'match /table_chunks/{chunkId}',
  ];
  for (const segment of expectedSegments) {
    assert.ok(rulesText.includes(segment), `Missing match block: ${segment}`);
  }
  assert.equal(Object.keys(blueprint.firestore).length, expectedSegments.length);
});

test('Dirty Dozen security invariants are strictly enforced in firestore.rules', () => {
  // 1 & 2. Verified email & bootstrap admin email_verified check
  assert.ok(rulesText.includes('request.auth.token.email_verified == true'));
  assert.ok(rulesText.includes("request.auth.token.email.lower() == 'septian09maulana@gmail.com'"));

  // 3 & 4. PII isolation and non-admin/non-owner privilege escalation guards
  assert.ok(rulesText.includes("incoming().role == 'user' ||"));
  assert.ok(rulesText.includes('incoming().role == existing().role'));
  assert.ok(rulesText.includes("(incoming().role == 'owner' && isWorkspaceOwner(workspaceId))"));
  assert.ok(rulesText.includes("(incoming().role == 'member' && isOpenWorkspace(workspaceId))"));

  // 5. Shadow field prevention (hasAll + hasOnly + affectedKeys().hasOnly)
  assert.ok(rulesText.includes('let k = data.keys();') || rulesText.includes('data.keys().hasAll('));
  assert.ok(rulesText.includes('k.hasAll(req)') || rulesText.includes('data.keys().hasAll('));
  assert.ok(rulesText.includes('k.hasOnly(req)') || rulesText.includes('data.keys().hasOnly('));
  assert.ok(rulesText.includes('incoming().diff(existing()).affectedKeys().hasOnly('));

  // 6 & 7. Owner immutability and timestamp integrity
  assert.ok(rulesText.includes('incoming().ownerId == request.auth.uid'));
  assert.ok(rulesText.includes('incoming().ownerId == existing().ownerId'));
  assert.ok(rulesText.includes('incoming().createdAt == request.time'));
  assert.ok(rulesText.includes('incoming().updatedAt == request.time'));
  assert.ok(rulesText.includes('incoming().createdAt == existing().createdAt'));
  assert.ok(rulesText.includes('incoming().joinedAt == request.time'));
  assert.ok(rulesText.includes('incoming().joinedAt == existing().joinedAt'));

  // 8 & 9. Master Gate membership check and Path ID regex guard
  assert.ok(rulesText.includes('isWorkspaceMember(workspaceId)'));
  assert.ok(rulesText.includes("id.matches('^[a-zA-Z0-9_\\\\-]+$')"));

  // 10 & 11. Size bounds and transfer status enum guard
  assert.ok(rulesText.includes("val in ['Open', 'TIn', 'Closed', 'Cancel Y', '']"));
  assert.ok(rulesText.includes('isStr(data.remarks, 500)'));

  // 12. No get()/exists() inside allow list blocks and every allow list checks resource.data
  const listBlocks = rulesText.match(/allow list:[^;]+;/g) || [];
  assert.ok(listBlocks.length >= 11);
  for (const block of listBlocks) {
    assert.ok(!block.includes('get('), `get() forbidden inside allow list: ${block}`);
    assert.ok(!block.includes('exists('), `exists() forbidden inside allow list: ${block}`);
    assert.ok(
      block.includes('resource.data.ownerId == request.auth.uid') ||
        block.includes('resource.data.uid == request.auth.uid') ||
        block.includes('resource.data.workspaceId == workspaceId'),
      `allow list must restrict resource.data: ${block}`
    );
  }
});

test('Delivery & Logistics 22 fields are optionally validated and allowlisted on ITR and SO/Intercompany rules', () => {
  const deliveryKeys = [
    'departureTime', 'kmReadingDeparture', 'placeOfDeparture', 'arivelTime',
    'kmReadingArrival', 'placeOfArrival', 'storeEmpOrPax', 'signature',
    'drDate', 'dnNumber', 'deliveryBrand', 'hsf', 'numOfItems', 'numOfPcs',
    'amount', 'deliverySpacer', 'awb', 'dateDelivery', 'driver', 'policeNum',
    'dateReceived', 'received',
  ];
  assert.ok(rulesText.includes('function hasValidDeliveryFields(data)'));
  assert.ok(rulesText.includes('k.hasOnly(allowed)'));
  for (const key of deliveryKeys) {
    assert.ok(rulesText.includes(`'${key}'`), `Missing delivery key ${key} in firestore.rules`);
    assert.ok(rulesText.includes(`data.${key}`), `Missing validation for data.${key} in firestore.rules`);
  }
});

test('TableChunk compact storage rules enforce bounds, encoding, and immutable keys', () => {
  assert.ok(rulesText.includes('function isValidTableChunk(data, workspaceId)'));
  assert.ok(rulesText.includes("data.encoding == 'tuple-v1'"));
  assert.ok(rulesText.includes('isStr(data.payload, 450000)'));
  assert.ok(rulesText.includes('incoming().tableKey == existing().tableKey'));
  assert.ok(rulesText.includes('incoming().chunkIndex == existing().chunkIndex'));
});

