import type {
  AiJobHistoryEntry,
  AiLearnedPattern,
  AiPersistentMemory,
  AiPlanStep,
  AiSavedWorkflowFormat,
  AiUserPreferenceRule,
} from './types';

export const PERSISTENT_MEMORY_STORAGE_KEY = 'yuna_ai_persistent_memory_v1';
const MAX_JOB_HISTORY = 40;
const MAX_LEARNED_PATTERNS = 20;

export function createEmptyMemory(): AiPersistentMemory {
  return {
    version: 1,
    savedFormats: [],
    preferences: [],
    learnedColumnAliases: [],
    learnedPatterns: [],
    jobHistory: [],
  };
}

export function loadPersistentMemory(): AiPersistentMemory {
  if (typeof window === 'undefined' || !window.localStorage) return createEmptyMemory();
  try {
    const raw = window.localStorage.getItem(PERSISTENT_MEMORY_STORAGE_KEY);
    if (!raw) return createEmptyMemory();
    const parsed = JSON.parse(raw) as Partial<AiPersistentMemory>;
    return {
      version: 1,
      savedFormats: Array.isArray(parsed.savedFormats) ? parsed.savedFormats : [],
      preferences: Array.isArray(parsed.preferences) ? parsed.preferences : [],
      learnedColumnAliases: Array.isArray(parsed.learnedColumnAliases)
        ? parsed.learnedColumnAliases
        : [],
      learnedPatterns: Array.isArray(parsed.learnedPatterns) ? parsed.learnedPatterns : [],
      jobHistory: Array.isArray(parsed.jobHistory) ? parsed.jobHistory.slice(0, MAX_JOB_HISTORY) : [],
    };
  } catch {
    return createEmptyMemory();
  }
}

export function savePersistentMemory(memory: AiPersistentMemory): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    const compact: AiPersistentMemory = {
      ...memory,
      learnedPatterns: memory.learnedPatterns.slice(0, MAX_LEARNED_PATTERNS),
      jobHistory: memory.jobHistory.slice(0, MAX_JOB_HISTORY),
    };
    window.localStorage.setItem(PERSISTENT_MEMORY_STORAGE_KEY, JSON.stringify(compact));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

function normName(v: string): string {
  return v.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

/**
 * Strips source-specific IDs from steps when storing a reusable Format so it can be applied to ANY new files/templates!
 */
export function generalizeWorkflowSteps(steps: AiPlanStep[]): AiPlanStep[] {
  return steps
    .filter((s) => s.action !== 'save_format' && s.action !== 'save_template' && s.action !== 'inspect_templates')
    .map((s) => {
      const clone: AiPlanStep = { ...s };
      if (clone.sources) {
        delete clone.sources;
      }
      return clone;
    });
}

export function upsertSavedFormat(
  memory: AiPersistentMemory,
  name: string,
  steps: AiPlanStep[],
  description?: string
): { memory: AiPersistentMemory; saved: AiSavedWorkflowFormat } {
  const cleanName = name.trim();
  const generalized = generalizeWorkflowSteps(steps);
  const now = new Date().toISOString();
  const existingIdx = memory.savedFormats.findIndex(
    (f) => normName(f.name) === normName(cleanName)
  );

  const summaryDesc =
    description?.trim() ||
    generalized.map((s) => s.label).join(' → ') ||
    'Format pengolahan data tersimpan';

  let saved: AiSavedWorkflowFormat;
  let nextFormats: AiSavedWorkflowFormat[];

  if (existingIdx >= 0) {
    const prev = memory.savedFormats[existingIdx];
    saved = {
      ...prev,
      name: cleanName,
      description: summaryDesc,
      steps: generalized,
      updatedAt: now,
    };
    nextFormats = memory.savedFormats.map((f, idx) => (idx === existingIdx ? saved : f));
  } else {
    saved = {
      id: `fmt-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      name: cleanName,
      description: summaryDesc,
      steps: generalized,
      usageCount: 1,
      createdAt: now,
      updatedAt: now,
    };
    nextFormats = [saved, ...memory.savedFormats];
  }

  return {
    memory: { ...memory, savedFormats: nextFormats },
    saved,
  };
}

export function findSavedFormatByName(
  memory: AiPersistentMemory,
  query: string
): AiSavedWorkflowFormat | null {
  const q = normName(query).replace(/^(format|pola|workflow|template)\s+/i, '').trim();
  if (!q) return null;

  // 1. Exact normalized match
  const exact = memory.savedFormats.find(
    (f) => normName(f.name) === q || normName(f.name).replace(/^format\s+/i, '') === q
  );
  if (exact) return exact;

  // 2. Partial match (longest format name first)
  const sorted = [...memory.savedFormats].sort((a, b) => b.name.length - a.name.length);
  for (const fmt of sorted) {
    const fn = normName(fmt.name).replace(/^format\s+/i, '');
    if (fn.length >= 3 && (q.includes(fn) || fn.includes(q))) {
      return fmt;
    }
  }
  return null;
}

export function incrementFormatUsage(
  memory: AiPersistentMemory,
  formatId: string
): AiPersistentMemory {
  return {
    ...memory,
    savedFormats: memory.savedFormats.map((f) =>
      f.id === formatId
        ? { ...f, usageCount: f.usageCount + 1, updatedAt: new Date().toISOString() }
        : f
    ),
  };
}

export function upsertPreferenceRule(
  memory: AiPersistentMemory,
  rule: Omit<AiUserPreferenceRule, 'id' | 'createdAt'> & { id?: string }
): AiPersistentMemory {
  const now = new Date().toISOString();
  if (rule.id) {
    return {
      ...memory,
      preferences: memory.preferences.map((p) =>
        p.id === rule.id
          ? {
              ...p,
              label: rule.label.trim(),
              instruction: rule.instruction.trim(),
              category: rule.category,
              enabled: rule.enabled,
            }
          : p
      ),
    };
  }
  const created: AiUserPreferenceRule = {
    id: `pref-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    label: rule.label.trim(),
    instruction: rule.instruction.trim(),
    category: rule.category,
    enabled: rule.enabled,
    createdAt: now,
  };
  return {
    ...memory,
    preferences: [created, ...memory.preferences],
  };
}

export function recordLearnedPattern(
  memory: AiPersistentMemory,
  steps: AiPlanStep[]
): AiPersistentMemory {
  const generalized = generalizeWorkflowSteps(steps).filter(
    (s) => s.action !== 'select_source' && s.action !== 'export_file' && s.action !== 'verify_result'
  );
  if (generalized.length === 0) return memory;

  const signature = generalized
    .map((s) => `${s.action}:${(s.groupBy ?? []).join(',')}:${s.aggregation ?? ''}`)
    .join('|');
  const label = generalized.map((s) => s.label).slice(0, 3).join(' → ');
  const now = new Date().toISOString();

  const existing = memory.learnedPatterns.find((p) => p.signature === signature);
  let nextPatterns: AiLearnedPattern[];
  if (existing) {
    nextPatterns = memory.learnedPatterns.map((p) =>
      p.signature === signature ? { ...p, count: p.count + 1, lastUsedAt: now, steps: generalized } : p
    );
  } else {
    nextPatterns = [
      {
        id: `pat-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
        signature,
        label,
        steps: generalized,
        count: 1,
        lastUsedAt: now,
      },
      ...memory.learnedPatterns,
    ];
  }

  nextPatterns.sort((a, b) => b.count - a.count || b.lastUsedAt.localeCompare(a.lastUsedAt));
  return {
    ...memory,
    learnedPatterns: nextPatterns.slice(0, MAX_LEARNED_PATTERNS),
  };
}

export function getPreferredLearnedPattern(memory: AiPersistentMemory): AiLearnedPattern | null {
  if (memory.learnedPatterns.length === 0) return null;
  const sorted = [...memory.learnedPatterns].sort(
    (a, b) => b.count - a.count || b.lastUsedAt.localeCompare(a.lastUsedAt)
  );
  return sorted[0] ?? null;
}

export function appendJobHistory(
  memory: AiPersistentMemory,
  entry: Omit<AiJobHistoryEntry, 'id' | 'timestamp'>
): AiPersistentMemory {
  const item: AiJobHistoryEntry = {
    ...entry,
    id: `job-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
    timestamp: new Date().toISOString(),
  };
  return {
    ...memory,
    jobHistory: [item, ...memory.jobHistory].slice(0, MAX_JOB_HISTORY),
  };
}

export function buildCompactMemoryContextForPrompt(memory: AiPersistentMemory) {
  return {
    savedFormats: memory.savedFormats.slice(0, 12).map((f) => ({
      name: f.name,
      description: f.description,
      usageCount: f.usageCount,
    })),
    activePreferences: memory.preferences
      .filter((p) => p.enabled)
      .slice(0, 10)
      .map((p) => ({ label: p.label, instruction: p.instruction })),
    topLearnedPattern: getPreferredLearnedPattern(memory)
      ? {
          label: getPreferredLearnedPattern(memory)!.label,
          count: getPreferredLearnedPattern(memory)!.count,
        }
      : null,
    learnedColumnAliases: memory.learnedColumnAliases.slice(0, 12),
  };
}
