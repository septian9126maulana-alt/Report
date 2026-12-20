const KNOWN_PREFIXES = ['ITR-', 'SO-', 'TO-', 'DO-', 'TI-', 'TIN-', 'PO-', 'GR-'] as const;
const KNOWN_SUFFIXES = ['-YW', '-GW', '-IN', '-Y', '-G'] as const;

const INTERCOMPANY_COLUMN_AFFIXES: Record<string, { prefix: string; suffix: string }> = {
  'PO GPS': { prefix: 'PO-', suffix: '-G' },
  'SO YUNA': { prefix: 'SO-', suffix: '-Y' },
  'DO YUNA': { prefix: 'DO-', suffix: '-Y' },
  'GRPO GPS': { prefix: 'GR-', suffix: '-G' },
  'TO NUMBER': { prefix: 'TO-', suffix: '-G' },
  'TI NUMBER': { prefix: 'TI-', suffix: '-G' },
  'TO RETUR NUMBER': { prefix: 'TO-', suffix: '-G' },
  'TI RETUR NUMBER': { prefix: 'TI-', suffix: '-G' },
};

export function isIntercompanyTemplate(templateName: string): boolean {
  return templateName.trim().toUpperCase().includes('INTERCOMPANY');
}

export function intercompanyColumnAffix(
  columnLabel: string
): { prefix: string; suffix: string } | null {
  return INTERCOMPANY_COLUMN_AFFIXES[columnLabel.trim().toUpperCase()] ?? null;
}

export function templateNumberSuffix(templateName: string): string {
  const name = templateName.trim().toUpperCase();
  if (!name) return '';
  if (name.endsWith('GPS')) return '-G';
  if (name.includes('YUNA')) return '-Y';
  return '';
}

export function numberColumnPrefix(columnLabel: string, templateName: string): string | null {
  const label = columnLabel.trim().toUpperCase();
  if (!label) return null;
  if (isIntercompanyTemplate(templateName)) {
    return intercompanyColumnAffix(label)?.prefix ?? null;
  }
  if (label.includes('IREAP') || label === 'REF NUMBER' || label === 'DN#') return null;

  const isNumberColumn =
    label.includes('NUMBER') ||
    label === 'SO YUNA' ||
    label === 'DO YUNA' ||
    label === 'DOCUMENT NUMBER';
  if (!isNumberColumn) return null;

  if (label.includes('ITR')) return 'ITR-';
  if (label.includes('NUMBER SO') || label.includes('SO NUMBER') || label.includes('SO YUNA') || label === 'SO') {
    return 'SO-';
  }
  if (label === 'DOCUMENT NUMBER') {
    const template = templateName.trim().toUpperCase();
    if (template.includes('ITR')) return 'ITR-';
    if (template.includes('SO')) return 'SO-';
    return null;
  }
  if (label.includes('TIN') || /(^|[^A-Z])TI([^A-Z]|$)/.test(label)) return 'TI-';
  if (/(^|[^A-Z])DO([^A-Z]|$)/.test(label) || label.includes('DO YUNA')) return 'DO-';
  if (/(^|[^A-Z])TO([^A-Z]|$)/.test(label)) return 'TO-';
  return null;
}

export function stripKnownNumberAffixes(raw: string): string {
  let value = raw.trim();
  if (!value) return '';
  const upper = value.toUpperCase();
  for (const prefix of KNOWN_PREFIXES) {
    if (upper.startsWith(prefix) && value.length > prefix.length) {
      value = value.slice(prefix.length).trim();
      break;
    }
  }
  const strippedUpper = value.toUpperCase();
  for (const suffix of KNOWN_SUFFIXES) {
    if (strippedUpper.endsWith(suffix) && value.length > suffix.length) {
      value = value.slice(0, value.length - suffix.length).trim();
      break;
    }
  }
  return value;
}

export function formatTemplateNumber(
  raw: string,
  columnLabel: string,
  templateName: string
): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const prefix = numberColumnPrefix(columnLabel, templateName);
  if (!prefix) return trimmed;
  const suffix = isIntercompanyTemplate(templateName)
    ? intercompanyColumnAffix(columnLabel)?.suffix ?? ''
    : templateNumberSuffix(templateName);
  let core = stripKnownNumberAffixes(trimmed) || trimmed;
  if (isIntercompanyTemplate(templateName) && columnLabel.trim().toUpperCase() === 'GRPO GPS') {
    core = core.replace(/^GRPO-/i, '').replace(/^GR-/i, '').trim() || core;
  }
  return `${prefix}${core}${suffix}`;
}

export function shouldFormatTemplateNumbers(templateName: string): boolean {
  const name = templateName.trim().toUpperCase();
  if (!name || name.includes('REPORT ALL') || name.includes('LIST OF SO') || name.includes('STORE NAME')) {
    return false;
  }
  return Boolean(
    templateNumberSuffix(name) ||
      name.includes('ITR') ||
      name.includes('SO') ||
      name.includes('INTERCOMPANY')
  );
}

export function formatGridNumberDisplay(
  raw: string,
  columnLabel: string,
  templateName: string
): string {
  if (!shouldFormatTemplateNumbers(templateName)) return raw;
  if (!numberColumnPrefix(columnLabel, templateName)) return raw;
  return formatTemplateNumber(raw, columnLabel, templateName);
}

export function persistGridNumberValue(
  raw: string,
  columnLabel: string,
  templateName: string
): string {
  if (!shouldFormatTemplateNumbers(templateName)) return raw;
  if (!numberColumnPrefix(columnLabel, templateName)) return raw;
  const trimmed = raw.trim();
  if (!trimmed) return '';
  return stripKnownNumberAffixes(trimmed);
}
