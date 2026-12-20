import assert from 'node:assert/strict';
import test from 'node:test';
import {
  formatTemplateNumber,
  persistGridNumberValue,
  stripKnownNumberAffixes,
  templateNumberSuffix,
} from './templateNumberFormat';

test('number columns get a source prefix and a YUNA or GPS suffix', () => {
  assert.equal(templateNumberSuffix('ITR - TOut - TIn Report YUNA'), '-Y');
  assert.equal(templateNumberSuffix('ITR - TOut - TIn Report GPS'), '-G');
  assert.equal(templateNumberSuffix('Intercompany Report'), '');

  assert.equal(formatTemplateNumber('193300000', 'ITR Number', 'ITR - TOut - TIn Report YUNA'), 'ITR-193300000-Y');
  assert.equal(formatTemplateNumber('193300000', 'Document Number', 'ITR YUNA'), 'ITR-193300000-Y');
  assert.equal(formatTemplateNumber('191000000', 'SO Number', 'SO WHOLESALE YUNA'), 'SO-191000000-Y');
  assert.equal(formatTemplateNumber('191000000', 'Number SO', 'SO WHOLESALE GPS'), 'SO-191000000-G');
  assert.equal(formatTemplateNumber('191000000', 'Document Number', 'SO GPS'), 'SO-191000000-G');
  assert.equal(formatTemplateNumber('193500005', 'TO Number', 'ITR - TOut - TIn Report GPS'), 'TO-193500005-G');
  assert.equal(formatTemplateNumber('193600000', 'TIn Number', 'ITR - TOut - TIn Report YUNA'), 'TI-193600000-Y');
  assert.equal(formatTemplateNumber('192100000', 'PO GPS', 'Intercompany Report'), 'PO-192100000-G');
  assert.equal(formatTemplateNumber('191000000', 'SO YUNA', 'Intercompany Report'), 'SO-191000000-Y');
  assert.equal(formatTemplateNumber('191100985', 'DO YUNA', 'Intercompany Report'), 'DO-191100985-Y');
  assert.equal(formatTemplateNumber('192200006', 'GRPO GPS', 'Intercompany Report'), 'GR-192200006-G');
  assert.equal(formatTemplateNumber('193500032', 'TO Number', 'Intercompany Report'), 'TO-193500032-G');
  assert.equal(formatTemplateNumber('193800030', 'TI Number', 'Intercompany Report'), 'TI-193800030-G');
  assert.equal(formatTemplateNumber('193500056', 'TO Retur Number', 'Intercompany Report'), 'TO-193500056-G');
  assert.equal(formatTemplateNumber('193800095', 'TI Retur Number', 'Intercompany Report'), 'TI-193800095-G');
  assert.equal(formatTemplateNumber('192100000', 'Ref Number', 'SO WHOLESALE YUNA'), '192100000');
});

test('stored source numbers stay raw after edit or paste', () => {
  assert.equal(stripKnownNumberAffixes('ITR-193300000-Y'), '193300000');
  assert.equal(persistGridNumberValue('ITR-193300000-Y', 'ITR Number', 'ITR - TOut - TIn Report YUNA'), '193300000');
  assert.equal(persistGridNumberValue('193300000', 'ITR Number', 'ITR - TOut - TIn Report YUNA'), '193300000');
  assert.equal(persistGridNumberValue('PO-192100000-G', 'PO GPS', 'Intercompany Report'), '192100000');
  assert.equal(persistGridNumberValue('GR-192200006-G', 'GRPO GPS', 'Intercompany Report'), '192200006');
  assert.equal(persistGridNumberValue('SO-191000000-Y', 'SO YUNA', 'Intercompany Report'), '191000000');
  assert.equal(persistGridNumberValue('TO-193500056-G', 'TO Retur Number', 'Intercompany Report'), '193500056');
  assert.equal(persistGridNumberValue('TI-193800095-G', 'TI Retur Number', 'Intercompany Report'), '193800095');
});
