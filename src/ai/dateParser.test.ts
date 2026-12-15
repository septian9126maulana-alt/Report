import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { interpretCommandLocally } from './aiInterpreter';
import {
  detectDateFormatStyleIntent,
  evaluateDateCondition,
  extractDateFiltersFromPrompt,
  formatDateValue,
  parseDmyFlexibleDate,
  parseIndonesianSpelledNumber,
  parseNaturalDateQuery,
} from './dateParser';
import { buildInstructionPreview, reviseInstructionPreview } from './previewEngine';
import { executeCommandPlan } from './taskPlanner';
import { buildTemplateCatalog } from './templateRegistry';
import type { AiDataset } from './types';

function makeDateTestCatalog(): ReturnType<typeof buildTemplateCatalog> {
  const ds1: AiDataset = {
    id: 'tpl-1',
    name: 'Data ITR',
    description: 'Template 1',
    sourceType: 'app-template',
    columns: ['ITR Date', 'Brand', 'Store Name', 'Qty'],
    numericColumns: ['Qty'],
    rows: [
      { 'ITR Date': '10.04.19', Brand: 'Nike', 'Store Name': 'Store A', Qty: 10 },
      { 'ITR Date': '15.04.19', Brand: 'Adidas', 'Store Name': 'Store B', Qty: 20 },
      { 'ITR Date': '02.05.19', Brand: 'Nike', 'Store Name': 'Store C', Qty: 15 },
      { 'ITR Date': '25.12.24', Brand: 'Puma', 'Store Name': 'Store D', Qty: 30 },
    ],
  };

  return {
    descriptors: [
      {
        id: 'tpl-1',
        index: 1,
        name: 'Data ITR',
        shortName: 'ITR',
        description: 'Template 1',
        sourceType: 'app-template',
        columns: ds1.columns,
        rowCount: ds1.rows.length,
      },
    ],
    datasetsById: new Map<string, AiDataset>([['tpl-1', ds1]]),
  };
}

describe('DD.MM.YY (Tanggal Kiri · Bulan Tengah · Tahun Kanan) & Tulisan Huruf Date Engine', () => {
  it('parses 10.04.19 strictly as 10 April 2019 (NOT October 4)', () => {
    const parsed = parseDmyFlexibleDate('10.04.19');
    assert.ok(parsed);
    assert.equal(parsed.day, 10);
    assert.equal(parsed.month, 4);
    assert.equal(parsed.year, 2019);
    assert.equal(parsed.idLong, '10 April 2019');
    assert.equal(parsed.idShort, '10 Apr 2019');
    assert.equal(parsed.idMonthYear, 'April 2019');
    assert.equal(parsed.idFullWithWeekday, 'Rabu, 10 April 2019');
    assert.equal(parsed.dmyShort, '10.04.19');
  });

  it('parses Indonesian spelled-out numbers and spelled-out full dates', () => {
    assert.equal(parseIndonesianSpelledNumber('sepuluh'), 10);
    assert.equal(parseIndonesianSpelledNumber('dua puluh lima'), 25);
    assert.equal(parseIndonesianSpelledNumber('dua ribu sembilan belas'), 2019);

    const p1 = parseDmyFlexibleDate('sepuluh April 2019');
    assert.ok(p1);
    assert.equal(p1.isoKey, '2019-04-10');

    const p2 = parseDmyFlexibleDate('sepuluh april dua ribu sembilan belas');
    assert.ok(p2);
    assert.equal(p2.isoKey, '2019-04-10');

    const q1 = parseNaturalDateQuery('bulan April 2019');
    assert.deepEqual(q1, { precision: 'month_year', year: 2019, month: 4, label: 'April 2019' });

    const q2 = parseNaturalDateQuery('bulan April');
    assert.deepEqual(q2, { precision: 'month', month: 4, label: 'April' });
  });

  it('evaluates DD.MM.YY cells against spelled-out Indonesian month/date conditions', () => {
    assert.equal(evaluateDateCondition('10.04.19', 'eq', '10 April 2019'), true);
    assert.equal(evaluateDateCondition('10.04.19', 'eq', 'sepuluh April 2019'), true);
    assert.equal(evaluateDateCondition('10.04.19', 'eq', 'April 2019'), true);
    assert.equal(evaluateDateCondition('10.04.19', 'eq', 'April'), true);
    assert.equal(evaluateDateCondition('10.04.19', 'eq', 'Oktober 2019'), false);
    assert.equal(evaluateDateCondition('02.05.19', 'gt', '15 April 2019'), true);
    assert.equal(evaluateDateCondition('10.04.19', 'lte', '15 April 2019'), true);
    assert.equal(evaluateDateCondition('25.12.24', 'eq', 'Desember 2024'), true);
  });

  it('filters DD.MM.YY dataset when user commands in spelled-out Indonesian words', () => {
    const catalog = makeDateTestCatalog();
    const execCtx = { catalog, uploadedFiles: [] };

    // 1. Exact spelled-out date: "tanggal sepuluh April 2019"
    const pExact = interpretCommandLocally({
      prompt: 'Tampilkan data tanggal sepuluh April 2019 dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resExact = executeCommandPlan(pExact, execCtx);
    assert.equal(resExact.status, 'success');
    assert.equal(resExact.dataset?.rows.length, 1);
    assert.equal(resExact.dataset?.rows[0]['ITR Date'], '10.04.19');

    // 2. Month + Year: "bulan April 2019"
    const pMonth = interpretCommandLocally({
      prompt: 'Filter data bulan April 2019 dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resMonth = executeCommandPlan(pMonth, execCtx);
    assert.equal(resMonth.dataset?.rows.length, 2);

    // 3. Date range: "dari 1 April 2019 sampai 12 April 2019"
    const rangeFilters = extractDateFiltersFromPrompt(
      'Tampilkan data dari tanggal 1 April 2019 sampai 12 April 2019'
    );
    assert.equal(rangeFilters.length, 2);
    const pRange = interpretCommandLocally({
      prompt: 'Tampilkan data dari tanggal 1 April 2019 sampai 12 April 2019 dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resRange = executeCommandPlan(pRange, execCtx);
    assert.equal(resRange.dataset?.rows.length, 1);
    assert.equal(resRange.dataset?.rows[0]['ITR Date'], '10.04.19');

    // 4. Filter bulan April 2019 + SUM Qty per Brand
    const pCombo = interpretCommandLocally({
      prompt: 'Filter bulan April 2019 lalu jumlahkan Qty berdasarkan Brand dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resCombo = executeCommandPlan(pCombo, execCtx);
    assert.equal(resCombo.dataset?.rows.length, 2);
    const adidasRow = resCombo.dataset?.rows.find((r) => r.Brand === 'Adidas');
    assert.equal(adidasRow?.['Total Qty'], 20);
  });

  it('converts DD.MM.YY date columns into Indonesian words ("tulisan huruf") and formats properly', () => {
    assert.equal(formatDateValue('10.04.19', 'long_id'), '10 April 2019');
    assert.equal(formatDateValue('10.04.19', 'full_weekday_id'), 'Rabu, 10 April 2019');
    assert.equal(formatDateValue('10.04.19', 'short_id'), '10 Apr 2019');
    assert.equal(formatDateValue('10.04.19', 'month_year_id'), 'April 2019');

    assert.equal(detectDateFormatStyleIntent('Ubah tanggal menjadi tulisan huruf'), 'long_id');
    assert.equal(
      detectDateFormatStyleIntent('Ubah format tanggal jadi 10 April 2019'),
      'long_id'
    );
    assert.equal(
      detectDateFormatStyleIntent('Ubah tanggal menjadi tulisan huruf dengan nama hari'),
      'full_weekday_id'
    );

    const catalog = makeDateTestCatalog();
    const execCtx = { catalog, uploadedFiles: [] };
    const plan = interpretCommandLocally({
      prompt: 'Ubah format tanggal menjadi tulisan huruf dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const res = executeCommandPlan(plan, execCtx);
    assert.equal(res.status, 'success');
    assert.equal(res.dataset?.rows[0]['ITR Date'], '10 April 2019');
    assert.equal(res.dataset?.rows[1]['ITR Date'], '15 April 2019');
    assert.equal(res.dataset?.rows[2]['ITR Date'], '2 Mei 2019');
    assert.equal(res.dataset?.rows[3]['ITR Date'], '25 Desember 2024');
  });

  it('groups Qty per bulan into Indonesian month labels and sorts DD.MM.YY dates chronologically', () => {
    const catalog = makeDateTestCatalog();
    const execCtx = { catalog, uploadedFiles: [] };

    // Group by Bulan
    const pGroup = interpretCommandLocally({
      prompt: 'Jumlahkan Qty per bulan dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resGroup = executeCommandPlan(pGroup, execCtx);
    assert.equal(resGroup.status, 'success');
    const aprilRow = resGroup.dataset?.rows.find((r) => r.Bulan === 'April 2019');
    assert.equal(aprilRow?.['Total Qty'], 30); // 10 + 20
    const meiRow = resGroup.dataset?.rows.find((r) => r.Bulan === 'Mei 2019');
    assert.equal(meiRow?.['Total Qty'], 15);

    // Chronological sort (02.05.19 must come AFTER 15.04.19 when ascending!)
    const pSort = interpretCommandLocally({
      prompt: 'Urutkan data dari tanggal terlama dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const resSort = executeCommandPlan(pSort, execCtx);
    assert.deepEqual(
      resSort.dataset?.rows.map((r) => r['ITR Date']),
      ['10.04.19', '15.04.19', '02.05.19', '25.12.24']
    );
  });

  it('supports interactive preview revision to filter by month in words and format dates into words', () => {
    const catalog = makeDateTestCatalog();
    const execCtx = { catalog, uploadedFiles: [] };
    const prompt = 'Filter data bulan April 2019 dari template 1';
    const plan = interpretCommandLocally({
      prompt,
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });

    const rev1 = buildInstructionPreview({
      plan,
      originalPrompt: prompt,
      selectedTemplateIds: [],
      execCtx,
    });
    assert.equal(rev1.outputStructure.estimatedRows, 2);

    const rev2 = reviseInstructionPreview({
      currentPreview: rev1,
      correctionPrompt: 'Ubah tanggal menjadi tulisan huruf',
      interpretCtx: { catalog, uploadedFiles: [] },
      execCtx,
    });
    assert.equal(rev2.revision, 2);
    assert.ok(rev2.plan.steps.some((s) => s.action === 'format_dates'));

    const finalRes = executeCommandPlan(rev2.plan, execCtx);
    assert.equal(finalRes.dataset?.rows.length, 2);
    assert.equal(finalRes.dataset?.rows[0]['ITR Date'], '10 April 2019');
    assert.equal(finalRes.dataset?.rows[1]['ITR Date'], '15 April 2019');
  });

  it('never stacks "(Terfilter)" suffixes and automatically re-bases consecutive same-column filters to match user commands', () => {
    const catalog = makeDateTestCatalog();

    // Step 1: Filter exact date 10 April 2019 from Template 1
    const plan1 = interpretCommandLocally({
      prompt: 'Filter data tanggal 10 April 2019 dari template 1',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
    });
    const res1 = executeCommandPlan(plan1, { catalog, uploadedFiles: [] });
    assert.equal(res1.dataset?.rows.length, 1);
    assert.equal(res1.dataset?.rows[0]['ITR Date'], '10.04.19');
    assert.ok(!res1.dataset?.name.includes('(Terfilter)'));

    // Step 2: Follow-up on activeDataset asking for a DIFFERENT date ("Filter data tanggal 15 April 2019")
    const plan2 = interpretCommandLocally({
      prompt: 'Filter data tanggal 15 April 2019',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
      activeDataset: res1.dataset,
    });
    const res2 = executeCommandPlan(plan2, {
      catalog,
      uploadedFiles: [],
      activeDataset: res1.dataset,
    });
    assert.equal(res2.dataset?.rows.length, 1);
    assert.equal(res2.dataset?.rows[0]['ITR Date'], '15.04.19');
    assert.equal(res2.dataset?.rows[0].Brand, 'Adidas');
    assert.ok(!res2.dataset?.name.includes('(Terfilter)'));

    // Step 3: Follow-up expanding to whole month "Filter data bulan April 2019" (same column) -> returns both April rows!
    const plan3 = interpretCommandLocally({
      prompt: 'Filter data bulan April 2019',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
      activeDataset: res2.dataset,
    });
    const res3 = executeCommandPlan(plan3, {
      catalog,
      uploadedFiles: [],
      activeDataset: res2.dataset,
    });
    assert.equal(res3.dataset?.rows.length, 2);

    // Step 4: Follow-up narrowing a DIFFERENT column ("Filter Brand = Nike") -> keeps only Nike in April 2019
    const plan4 = interpretCommandLocally({
      prompt: 'Filter Brand = "Nike"',
      selectedTemplateIds: [],
      catalog,
      uploadedFiles: [],
      activeDataset: res3.dataset,
    });
    const res4 = executeCommandPlan(plan4, {
      catalog,
      uploadedFiles: [],
      activeDataset: res3.dataset,
    });
    assert.equal(res4.dataset?.rows.length, 1);
    assert.equal(res4.dataset?.rows[0].Brand, 'Nike');
    assert.equal(res4.dataset?.rows[0]['ITR Date'], '10.04.19');
    assert.ok(!res4.dataset?.name.includes('(Terfilter)'));
  });
});

