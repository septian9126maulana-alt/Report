import type { Express, Request, Response } from 'express';
import { GoogleGenAI, Type } from '@google/genai';

const ALLOWED_MODELS = new Set(['gemini-4-hydrogen', 'gemini-3.5-flash-lite']);
const ALLOWED_ACTIONS = new Set([
  'select_source',
  'merge_append',
  'combine_sheets',
  'join_lookup',
  'group_sum',
  'deduplicate',
  'compare_diff',
  'filter_rows',
  'exclude_inactive',
  'split_rows',
  'sort_rows',
  'add_total_row',
  'format_dates',
  'conditional_column',
  'recap_summary',
  'build_custom_table',
  'project_columns',
  'exclude_columns',
  'add_percentage_column',
  'apply_example_format',
  'apply_formula_column',
  'audit_fix_formulas',
  'pivot_table',
  'text_to_columns',
  'flash_fill',
  'find_extreme',
  'workdays_calc',
  'configure_excel_features',
  'generate_chart',
  'formula_compatibility_test',
  'excel_to_word',
  'generate_report',
  'generate_letter',
  'update_word_doc',
  'fill_word_template',
  'export_file',
  'save_template',
  'save_format',
  'apply_saved_format',
  'verify_result',
  'inspect_templates',
]);

function getValidGeminiApiKey(): string | null {
  const raw = (process.env.GEMINI_API_KEY || '').trim();
  if (!raw || raw === 'MY_GEMINI_API_KEY') return null;
  return raw;
}

let cachedClient: GoogleGenAI | null = null;
let cachedKey: string | null = null;

function getGeminiClient(): GoogleGenAI | null {
  const apiKey = getValidGeminiApiKey();
  if (!apiKey) return null;
  if (!cachedClient || cachedKey !== apiKey) {
    cachedClient = new GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          'User-Agent': 'aistudio-build',
        },
      },
    });
    cachedKey = apiKey;
  }
  return cachedClient;
}

const PLAN_RESPONSE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    intentSummary: {
      type: Type.STRING,
      description: 'Ringkasan singkat rencana eksekusi dalam bahasa Indonesia.',
    },
    clarification: {
      type: Type.OBJECT,
      description:
        'Isi HANYA jika instruksi benar-benar ambigu atau sumber file wajib belum tersedia sehingga perlu klarifikasi pengguna.',
      properties: {
        question: { type: Type.STRING },
        reason: { type: Type.STRING },
        options: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              label: { type: Type.STRING },
              command: { type: Type.STRING },
            },
            required: ['label', 'command'],
          },
        },
      },
      required: ['question', 'reason', 'options'],
    },
    steps: {
      type: Type.ARRAY,
      description: 'Langkah-langkah berurutan yang akan dieksekusi langsung oleh Excel Engine & Word Engine.',
      items: {
        type: Type.OBJECT,
        properties: {
          action: {
            type: Type.STRING,
            description:
              'Salah satu dari: select_source, merge_append, combine_sheets, join_lookup, group_sum, deduplicate, compare_diff, filter_rows, exclude_inactive, split_rows, sort_rows, add_total_row, format_dates, conditional_column, recap_summary, build_custom_table, project_columns, exclude_columns, add_percentage_column, apply_example_format, apply_formula_column, audit_fix_formulas, pivot_table, text_to_columns, flash_fill, find_extreme, workdays_calc, configure_excel_features, generate_chart, formula_compatibility_test, excel_to_word, generate_report, generate_letter, update_word_doc, fill_word_template, export_file, save_template, save_format, apply_saved_format, verify_result, inspect_templates',
          },
          label: {
            type: Type.STRING,
            description: 'Deskripsi singkat langkah kerja dalam bahasa Indonesia.',
          },
          sources: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'ID template, nama template, ID file upload, atau "__ACTIVE__" untuk hasil sebelumnya.',
          },
          groupBy: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'Kolom pengelompokan / deduplikasi.',
          },
          keyColumn: {
            type: Type.STRING,
            description: 'Kolom kunci untuk VLOOKUP/XLOOKUP/INDEX_MATCH atau compare_diff.',
          },
          rightKeyColumn: {
            type: Type.STRING,
            description: 'Kolom kunci di tabel kedua jika namanya berbeda.',
          },
          valueColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'Kolom nilai/Qty untuk SUM/SUMIF/AVG atau kolom yang diambil saat lookup.',
          },
          aggregation: {
            type: Type.STRING,
            description: 'Salah satu dari: SUM, SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVG',
          },
          lookupMode: {
            type: Type.STRING,
            description: 'Salah satu dari: VLOOKUP, XLOOKUP, INDEX_MATCH',
          },
          filters: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                column: { type: Type.STRING },
                operator: {
                  type: Type.STRING,
                  description: 'eq, neq, gt, gte, lt, lte, contains, not_contains, is_empty, is_not_empty',
                },
                value: { type: Type.STRING },
              },
              required: ['column', 'operator', 'value'],
            },
          },
          splitSecondaryLabel: {
            type: Type.STRING,
            description: 'Nama dataset terpisah saat menggunakan split_rows (mis. "Barang Tanpa Kode").',
          },
          sortDirection: {
            type: Type.STRING,
            description: 'asc atau desc',
          },
          sortBy: {
            type: Type.STRING,
            description: 'Nama kolom pengurutan.',
          },
          outputColumn: {
            type: Type.STRING,
            description: 'Nama kolom output untuk conditional_column (IF/IFS).',
          },
          conditionalRules: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                column: { type: Type.STRING },
                operator: { type: Type.STRING },
                value: { type: Type.STRING },
                resultLabel: { type: Type.STRING },
              },
              required: ['column', 'operator', 'value', 'resultLabel'],
            },
          },
          defaultLabel: {
            type: Type.STRING,
          },
          formulaTemplate: {
            type: Type.STRING,
            description: 'Template rumus Excel per baris (mis. "=B{row}*C{row}" atau "=NETWORKDAYS(A{row},B{row})").',
          },
          autoRepairFormulas: { type: Type.BOOLEAN },
          pivotRowColumn: { type: Type.STRING },
          pivotColColumn: { type: Type.STRING },
          pivotValueColumn: { type: Type.STRING },
          pivotAgg: { type: Type.STRING, description: 'SUM, AVG, COUNT, MAX, atau MIN' },
          sourceColumn: { type: Type.STRING },
          delimiter: { type: Type.STRING },
          flashFillPattern: {
            type: Type.STRING,
            description: 'prefix, suffix, upper, proper, initials, year, atau digits',
          },
          extremeMode: { type: Type.STRING, description: 'max atau min' },
          extremeTopN: { type: Type.NUMBER },
          startDateColumn: { type: Type.STRING },
          endDateColumn: { type: Type.STRING },
          namedRangeName: { type: Type.STRING },
          protectSheet: { type: Type.BOOLEAN },
          asExcelTable: { type: Type.BOOLEAN },
          chartType: { type: Type.STRING, description: 'bar, line, atau pie' },
          chartTitle: { type: Type.STRING },
          docTitle: { type: Type.STRING },
          docRecipient: { type: Type.STRING },
          docSubject: { type: Type.STRING },
          docSender: { type: Type.STRING },
          docBodyNotes: { type: Type.STRING },
          exportFormat: {
            type: Type.STRING,
            description: 'xlsx, xls, docx, atau pdf',
          },
          saveTemplateName: { type: Type.STRING },
          formatName: {
            type: Type.STRING,
            description: 'Nama format kerja pada Memori untuk save_format atau apply_saved_format.',
          },
          requestedColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'Daftar tepat nama kolom sesuai urutan perintah pengguna untuk build_custom_table atau project_columns.',
          },
          excludedColumns: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
            description: 'Daftar nama kolom yang diminta pengguna untuk tidak dimasukkan / dihapus (exclude_columns).',
          },
          includeRowCount: { type: Type.BOOLEAN },
          includePercentage: { type: Type.BOOLEAN },
          includeTotalRow: { type: Type.BOOLEAN },
          includeChart: { type: Type.BOOLEAN },
          includeSourceColumn: { type: Type.BOOLEAN },
          includeConclusion: { type: Type.BOOLEAN },
          onlyDifferences: { type: Type.BOOLEAN },
          exampleFileId: { type: Type.STRING },
          dateFormatStyle: {
            type: Type.STRING,
            description:
              'Gaya format tanggal untuk action format_dates: long_id (10 April 2019), full_weekday_id (Rabu, 10 April 2019), short_id (10 Apr 2019), month_year_id (April 2019), month_only_id (April), dmy_dot (10.04.19), dmy_slash (10/04/2019), iso (2019-04-10).',
          },
        },
        required: ['action', 'label'],
      },
    },
    outputSpec: {
      type: Type.OBJECT,
      description: 'Kontrak spesifikasi output persis sesuai perintah pengguna (tanpa asumsi tambahan).',
      properties: {
        outputType: {
          type: Type.STRING,
          description:
            'excel_table, merged_excel, multi_sheet_excel, custom_table, pivot_table, recap, comparison, chart, word_document, word_report, official_letter, pdf_document, example_format, formula_audit',
        },
        requestedColumns: {
          type: Type.ARRAY,
          items: { type: Type.STRING },
        },
        strictColumnMode: { type: Type.BOOLEAN },
        includePercentage: { type: Type.BOOLEAN },
        includeRowCount: { type: Type.BOOLEAN },
        includeTotalRow: { type: Type.BOOLEAN },
        includeChart: { type: Type.BOOLEAN },
        includeConclusion: { type: Type.BOOLEAN },
        includeSourceColumn: { type: Type.BOOLEAN },
        exampleFileId: { type: Type.STRING },
        requestedFileFormat: { type: Type.STRING },
      },
    },
    suggestedFollowUps: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
      description: 'Maksimal 3 saran perintah lanjutan singkat dalam bahasa Indonesia.',
    },
  },
  required: ['intentSummary', 'steps'],
};

interface InterpretRequestBody {
  prompt?: unknown;
  model?: unknown;
  selectedTemplateIds?: unknown;
  templates?: unknown;
  uploadedFiles?: unknown;
  activeResult?: unknown;
  memoryContext?: unknown;
  recentHistory?: unknown;
}

async function generateWithRetry(
  ai: GoogleGenAI,
  model: string,
  systemInstruction: string,
  userContent: string
) {
  let lastErr: unknown;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    try {
      return await ai.models.generateContent({
        model,
        contents: userContent,
        config: {
          systemInstruction,
          responseMimeType: 'application/json',
          responseSchema: PLAN_RESPONSE_SCHEMA,
        },
      });
    } catch (err) {
      lastErr = err;
      const msg = err instanceof Error ? err.message : String(err);
      if (attempt === 0 && /503|unavailable|timeout|ECONNRESET/i.test(msg)) {
        await new Promise((r) => setTimeout(r, 600));
        continue;
      }
      throw err;
    }
  }
  throw lastErr;
}

export function registerAiRoutes(app: Express): void {
  app.get('/api/ai/status', (_req: Request, res: Response) => {
    res.json({
      geminiConfigured: Boolean(getValidGeminiApiKey()),
      models: Array.from(ALLOWED_MODELS),
    });
  });

  app.post('/api/ai/interpret', async (req: Request, res: Response) => {
    const body = (req.body ?? {}) as InterpretRequestBody;
    const prompt = typeof body.prompt === 'string' ? body.prompt.trim() : '';
    const requestedModel = typeof body.model === 'string' ? body.model.trim() : 'gemini-4-hydrogen';

    if (!prompt) {
      res.status(400).json({ error: 'Perintah tidak boleh kosong.' });
      return;
    }
    if (prompt.length > 4000) {
      res.status(400).json({ error: 'Perintah terlalu panjang (maksimal 4.000 karakter).' });
      return;
    }
    if (!ALLOWED_MODELS.has(requestedModel)) {
      res.status(400).json({ error: 'Model AI yang dipilih tidak didukung.' });
      return;
    }

    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        error:
          'GEMINI_API_KEY belum terkonfigurasi di server. Periksa panel Settings > Secrets atau gunakan Mode Lokal (Gratis) yang berjalan penuh di perangkat Anda.',
      });
      return;
    }

    // Sanitize & cap compact metadata sent to Gemini (never raw table rows)
    const templates = Array.isArray(body.templates) ? body.templates.slice(0, 20) : [];
    const uploadedFiles = Array.isArray(body.uploadedFiles) ? body.uploadedFiles.slice(0, 10) : [];
    const selectedTemplateIds = Array.isArray(body.selectedTemplateIds)
      ? body.selectedTemplateIds.filter((x): x is string => typeof x === 'string').slice(0, 10)
      : [];
    const activeResult =
      body.activeResult && typeof body.activeResult === 'object' ? body.activeResult : null;
    const memoryContext =
      body.memoryContext && typeof body.memoryContext === 'object' ? body.memoryContext : null;
    const recentHistory = Array.isArray(body.recentHistory) ? body.recentHistory.slice(-6) : [];

    const systemInstruction = [
      'Anda adalah Professional AI Work Agent & Exact Instruction Execution Planner untuk aplikasi operasional PT. YUNA ASIA (ITR · TOut · TIn · SO · Intercompany · Store Name).',
      'ATURAN UTAMA (EXACT INSTRUCTION EXECUTION & FLEKSIBILITAS FILE ASLI): APA YANG DIPERINTAHKAN PENGGUNA = APA YANG HARUS DIHASILKAN APLIKASI, dengan mengikuti struktur kolom asli dari file/template sumber.',
      'DILARANG KERAS membuat asumsi atau memaksakan format baku (seperti memaksa tabel Brand | Total ITR Qty | Total TO Qty | Total TIn Qty | Kontribusi (%)): JANGAN otomatis membuat recap_summary, kolom Jumlah Baris, kolom Kontribusi (%), baris TOTAL, grafik/chart, atau kolom Sumber Data kecuali pengguna SECARA EKSPLISIT memintanya!',
      'Aturan penting:',
      '1. Gunakan ID template persis seperti daftar templates ("tpl-itr", "tpl-itr-report", "tpl-so", dll.) atau ID uploadedFiles atau "__ACTIVE__" untuk melanjutkan hasil tabel aktif sebelumnya secara in-place. Jika pengguna meng-upload file baru dan tidak menyebut template bawaan atau "hasil sebelumnya", PRIORITASKAN file yang di-upload.',
      '2. Jika pengguna meminta operasi tingkat baris (tampilkan data, filter, urutkan, hapus duplikat, ubah format tanggal, tambah kolom rumus, hapus kolom), PERTAHANKAN SELURUH KOLOM ASLI dari file sumber tanpa merangkum atau menghilangkan kolom lain.',
      '3. Jika pengguna meminta kolom spesifik (mis. "Buatkan tabel dengan kolom Brand, Total Qty, dan Persentase", "Tampilkan kolom Wilayah, Customer, Omzet", atau "Buat rekap dengan kolom Cabang dan Total Omzet"), WAJIB gunakan "project_columns" (jika tanpa agregasi) atau "build_custom_table" (jika ada agregasi/persentase) dengan requestedColumns persis sesuai nama dan urutan yang diminta, serta set outputSpec.strictColumnMode = true.',
      '4. Jika pengguna meminta menambahkan persentase pada tabel aktif (mis. "Tambahkan persentase"), gunakan select_source(["__ACTIVE__"]) lalu "add_percentage_column" agar tabel yang sama dimodifikasi tanpa membuat ulang rekap baru.',
      '5. Jika pengguna meminta mengikuti format file contoh yang di-upload (mis. "Buat format Excel seperti contoh yang saya upload"), gunakan "apply_example_format" dengan exampleFileId mengarah ke file contoh tersebut (jangan gabungkan baris file contoh ke data sumber).',
      '6. Untuk "pivot_table" dan "recap_summary": set includeRowCount=false, includePercentage=false, includeTotalRow=false, includeChart=false KECUALI diminta secara eksplisit oleh pengguna. Gunakan nama kolom persis seperti pada file sumber (jangan selalu mengasumsikan Brand atau ITR Qty jika file memiliki kolom lain seperti Wilayah, Customer, Omzet, Penjualan, dll.).',
      '7. Untuk "group_sum": set includeRowCount=false KECUALI pengguna meminta jumlah baris/COUNTIF. Isi valueColumns hanya dengan kolom angka yang diminta pengguna jika disebut secara spesifik. Jika pengguna meminta "jangan sampai ada kode barang yang dobel, kalau ada kode yang sama jumlahkan Qty-nya", gunakan merge_append lalu group_sum berdasarkan Kode Barang (JANGAN deduplicate sebelum group_sum).',
      '8. Untuk "merge_append": set includeSourceColumn=false KECUALI pengguna meminta kolom sumber data. Jika pengguna hanya meminta "Gabungkan template 1 dan template 2", berhenti di merge_append (JANGAN tambahkan recap_summary atau total row). NAMUN jika pengguna meminta menyatukan pilihan yang dicentang / beberapa template / beberapa file ke dalam 1 file Excel dengan MASING-MASING SHEET terpisah (mis. "menjadi satu file namun masing masing sheet", "per sheet", "beda sheet", "sheet terpisah"), WAJIB gunakan action "combine_sheets" dengan sources berisi seluruh template/file yang dipilih dan set outputSpec.outputType="multi_sheet_excel" (JANGAN gunakan merge_append).',
      '9. Untuk laporan Word dengan kesimpulan ("Ubah data ini menjadi laporan Word dengan tabel dan kesimpulan"), gunakan "excel_to_word" atau "generate_report" dengan includeConclusion=true dan outputSpec.outputType="word_report".',
      '10. Gunakan "exclude_inactive", "split_rows", "save_format", "apply_saved_format", "update_word_doc", "verify_result", "workdays_calc", "find_extreme", "apply_formula_column", "audit_fix_formulas", "text_to_columns", "flash_fill", "configure_excel_features", "generate_chart", "format_dates", dan "formula_compatibility_test" hanya bila sesuai perintah pengguna.',
      '11. Jika instruksi pengguna benar-benar ambigu (misalnya menyuruh "jumlahkan Qty" padahal file memiliki beberapa kolom Qty berbeda seperti Qty Masuk & Qty Keluar tanpa menyebut mana yang dimaksud), isi field clarification dengan pertanyaan singkat + opsi pilihan.',
      '12. FORMAT TANGGAL WORKSPACE (DD.MM.YY): Semua tanggal pada data aplikasi dan Excel mengikuti aturan TANGGAL paling kiri, BULAN di tengah, TAHUN paling kanan (contoh: "10.04.19" berarti tanggal 10, bulan 04 / April, tahun 2019 — BUKAN 4 Oktober). Jika pengguna menyebut tanggal atau bulan dalam tulisan huruf (mis. "bulan April 2019", "tanggal 10 April 2019", "sepuluh April 2019", "dari 1 April sampai 15 April 2019"), gunakan "filter_rows" dengan column="Tanggal" (atau kolom tanggal spesifik) dan value tulisan huruf tersebut karena mesin otomatis mencocokkannya ke DD.MM.YY. Jika pengguna meminta mengubah tampilan tanggal ke tulisan huruf, gunakan action "format_dates" dengan dateFormatStyle="long_id" (atau "full_weekday_id"/"short_id"/"month_year_id"). Untuk rekap per bulan atau per tahun, gunakan "group_sum" dengan groupBy=["Bulan"] atau ["Tahun"].',
    ].join('\n');

    const userContent = JSON.stringify(
      {
        perintahPengguna: prompt,
        templateDipilihPengguna: selectedTemplateIds,
        daftarTemplateTersedia: templates,
        fileUploadTersedia: uploadedFiles,
        hasilAktifSebelumnya: activeResult,
        memoriPengguna: memoryContext,
        riwayatPercakapanTerakhir: recentHistory,
      },
      null,
      2
    );

    try {
      const response = await generateWithRetry(ai, requestedModel, systemInstruction, userContent);
      const rawText = (response.text ?? '').trim();
      if (!rawText) {
        res.status(502).json({ error: 'Gemini mengembalikan respons kosong.' });
        return;
      }

      const parsed = JSON.parse(rawText) as {
        intentSummary?: string;
        steps?: Array<Record<string, unknown>>;
        suggestedFollowUps?: string[];
        clarification?: {
          question?: string;
          reason?: string;
          options?: Array<{ label?: string; command?: string }>;
        };
      };

      const rawSteps = Array.isArray(parsed.steps) ? parsed.steps : [];
      const validatedSteps = rawSteps.filter(
        (s) => typeof s.action === 'string' && ALLOWED_ACTIONS.has(s.action)
      );

      const hasClarification =
        parsed.clarification &&
        typeof parsed.clarification.question === 'string' &&
        parsed.clarification.question.trim().length > 0;

      if (validatedSteps.length === 0 && !hasClarification) {
        res.status(422).json({
          error:
            'Gemini tidak menghasilkan langkah eksekusi yang valid untuk perintah ini. Coba perjelas instruksi atau gunakan Mode Lokal (Gratis).',
        });
        return;
      }

      res.json({
        model: requestedModel,
        plan: {
          intentSummary:
            typeof parsed.intentSummary === 'string' && parsed.intentSummary.trim()
              ? parsed.intentSummary.trim()
              : 'Rencana eksekusi disusun oleh Gemini AI',
          steps: validatedSteps,
          outputSpec:
            (parsed as { outputSpec?: Record<string, unknown> }).outputSpec &&
            typeof (parsed as { outputSpec?: Record<string, unknown> }).outputSpec === 'object'
              ? (parsed as { outputSpec?: Record<string, unknown> }).outputSpec
              : undefined,
          suggestedFollowUps: Array.isArray(parsed.suggestedFollowUps)
            ? parsed.suggestedFollowUps.filter((x): x is string => typeof x === 'string').slice(0, 4)
            : [],
          clarification: hasClarification
            ? {
                question: parsed.clarification!.question!.trim(),
                reason: parsed.clarification?.reason?.trim() || 'Diperlukan klarifikasi tambahan.',
                options: Array.isArray(parsed.clarification?.options)
                  ? parsed.clarification!.options
                      .filter((o) => typeof o.label === 'string' && typeof o.command === 'string')
                      .slice(0, 4)
                  : [],
              }
            : undefined,
        },
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (/RESOURCE_EXHAUSTED|429|quota/i.test(msg)) {
        res.status(429).json({
          error:
            'Kuota Gemini API sedang tercapai (429). Anda dapat meningkatkan kuota API key di panel Settings > Secrets atau beralih ke Mode Lokal (Gratis) untuk memproses Excel & Word tanpa batas.',
        });
        return;
      }
      if (/API_KEY_INVALID|PERMISSION_DENIED|403|401/i.test(msg)) {
        res.status(403).json({
          error:
            'API key Gemini tidak valid atau tidak memiliki izin. Silakan periksa konfigurasi di panel Settings > Secrets, atau gunakan Mode Lokal (Gratis).',
        });
        return;
      }
      if (/NOT_FOUND|404/i.test(msg)) {
        res.status(404).json({
          error: `Model ${requestedModel} tidak ditemukan di endpoint API saat ini. Coba ganti model lain atau gunakan Mode Lokal (Gratis).`,
        });
        return;
      }
      res.status(500).json({
        error: `Gagal memproses perintah dengan Gemini AI: ${msg.slice(0, 220)}`,
      });
    }
  });
}
