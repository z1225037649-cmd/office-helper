/**
 * A caller-supplied specification, not an approved unit template or a native plan.
 * This first contract covers explicit paragraph fonts/size/spacing and section
 * margins/distances plus explicit alignment. Omitted properties are preserved;
 * no business defaults exist. This contract itself never authorizes a write.
 */
export interface TemplatePointValue {
  unit: 'pt';
  value: number;
}

export type TemplateLineSpacing =
  { mode: 'multiple'; value: number } | { mode: 'exact' | 'atLeast'; unit: 'pt'; value: number };

export interface TemplateParagraphProperties {
  fontLatin?: string;
  fontEastAsia?: string;
  fontComplexScript?: string;
  fontSize?: TemplatePointValue;
  lineSpacing?: TemplateLineSpacing;
  alignment?: 'left' | 'center' | 'right' | 'both';
}

export interface TemplateSectionProperties {
  marginTop?: TemplatePointValue;
  marginRight?: TemplatePointValue;
  marginBottom?: TemplatePointValue;
  marginLeft?: TemplatePointValue;
  headerDistance?: TemplatePointValue;
  footerDistance?: TemplatePointValue;
}

export type TemplatePropertyName =
  keyof TemplateParagraphProperties | keyof TemplateSectionProperties;
export type TemplatePropertyValue = string | TemplatePointValue | TemplateLineSpacing;

interface TemplateRuleBase {
  id: string;
  /** An opaque caller label, never inferred from Normal, text or heading patterns. */
  role: string;
  sourceIds: string[];
}

export type DocumentTemplateRule =
  | (TemplateRuleBase & { kind: 'paragraph'; properties: TemplateParagraphProperties })
  | (TemplateRuleBase & { kind: 'section'; properties: TemplateSectionProperties });

export interface DocumentTemplateSpec {
  schemaVersion: 1;
  id: string;
  version: string;
  title: string;
  sources: {
    id: string;
    title: string;
    reference: string;
    provenance: 'caller-supplied';
  }[];
  scope: { documentRole: string; applicability: string };
  /** Caller-declared gaps; an empty list does not certify completeness. */
  unresolvedFields: string[];
  rules: DocumentTemplateRule[];
}

/** Necessary conditions only: no restoration implementation or permission. */
export const templateRestorationContract = Object.freeze({
  status: 'requirements-only' as const,
  writePermission: false as const,
  restorePermission: false as const,
  unspecifiedProperties: 'preserve' as const,
  requirements: Object.freeze([
    'native-document-and-location-identity',
    'native-original-values-and-representation-per-property',
    'explicitly-supported-read-write-and-restore-per-property',
    'pre-confirmation-document-and-property-recheck',
    'native-post-write-readback-and-expected-values',
    'preservation-proof-for-unrequested-content-and-structure',
    'refuse-restoration-after-conflicting-later-edits',
    'separate-word-and-wps-native-verification',
  ] as const),
});

export const templateParagraphPropertyNames = Object.freeze([
  'fontLatin',
  'fontEastAsia',
  'fontComplexScript',
  'fontSize',
  'lineSpacing',
  'alignment',
] as const);
export const templateSectionPropertyNames = Object.freeze([
  'marginTop',
  'marginRight',
  'marginBottom',
  'marginLeft',
  'headerDistance',
  'footerDistance',
] as const);

export function templateContractError(path: string, message: string): never {
  throw new TypeError(`${path}: ${message}`);
}

/**
 * Capture each own data descriptor once. Consumers read the detached record,
 * never caller ordinary getters. Nested records are captured when parsed;
 * prototype/descriptor Proxy traps may still execute caller code.
 */
export function templateRecord(
  input: unknown,
  allowedKeys: readonly string[],
  requiredKeys: readonly string[],
  path: string,
): Record<string, unknown> {
  if (
    !input ||
    typeof input !== 'object' ||
    Array.isArray(input) ||
    ![Object.prototype, null].includes(Object.getPrototypeOf(input))
  )
    return templateContractError(path, 'expected a plain data object');
  const snapshot: Record<string, unknown> = Object.create(null);
  for (const key of Reflect.ownKeys(input)) {
    const descriptor = Object.getOwnPropertyDescriptor(input, key);
    if (
      typeof key !== 'string' ||
      !allowedKeys.includes(key) ||
      !descriptor?.enumerable ||
      !('value' in descriptor)
    )
      return templateContractError(path, 'unknown or non-data key');
    snapshot[key] = descriptor.value;
  }
  if (requiredKeys.some((key) => !Object.hasOwn(snapshot, key)))
    return templateContractError(path, 'missing required key');
  return Object.freeze(snapshot);
}

export function templateText(input: unknown, path: string): string {
  if (typeof input !== 'string' || !input.trim() || input.length > 2000)
    return templateContractError(path, 'expected non-empty text of at most 2000 characters');
  // Preserve exact caller labels. Whitespace normalization could merge identities.
  return input;
}

export function templateArray(input: unknown, path: string, allowEmpty = false): unknown[] {
  if (!Array.isArray(input)) return templateContractError(path, 'expected a bounded data array');
  const lengthDescriptor = Object.getOwnPropertyDescriptor(input, 'length');
  const length: unknown = lengthDescriptor?.value;
  if (
    !lengthDescriptor ||
    !('value' in lengthDescriptor) ||
    typeof length !== 'number' ||
    !Number.isSafeInteger(length) ||
    length < 0 ||
    length > 1500 ||
    (!allowEmpty && length === 0) ||
    Reflect.ownKeys(input).some(
      (key) =>
        key !== 'length' &&
        (typeof key !== 'string' || !/^(0|[1-9]\d*)$/u.test(key) || Number(key) >= length),
    )
  )
    return templateContractError(path, 'expected a bounded data array');
  // Array.map/every skip holes; inspect each descriptor before reading values.
  return Array.from({ length }, (_, index) => {
    const descriptor = Object.getOwnPropertyDescriptor(input, String(index));
    if (!descriptor?.enumerable || !('value' in descriptor))
      return templateContractError(`${path}[${index}]`, 'missing or non-data entry');
    return descriptor.value as unknown;
  });
}

function positiveNumber(input: unknown, path: string, allowZero = false): number {
  if (typeof input !== 'number' || !Number.isFinite(input) || (allowZero ? input < 0 : input <= 0))
    return templateContractError(
      path,
      allowZero ? 'expected a finite non-negative number' : 'expected a finite positive number',
    );
  return input;
}

export function parseTemplateProperty(
  property: TemplatePropertyName,
  input: unknown,
  path: string,
): TemplatePropertyValue {
  if (
    !(
      [...templateParagraphPropertyNames, ...templateSectionPropertyNames] as readonly string[]
    ).includes(property)
  )
    return templateContractError(path, 'unknown template property');
  if (property === 'fontLatin' || property === 'fontEastAsia' || property === 'fontComplexScript')
    return templateText(input, path);
  if (property === 'alignment') {
    if (!['left', 'center', 'right', 'both'].includes(input as string))
      return templateContractError(path, 'expected explicit left/center/right/both alignment');
    return input as NonNullable<TemplateParagraphProperties['alignment']>;
  }
  if (property === 'lineSpacing') {
    const record = templateRecord(input, ['mode', 'unit', 'value'], ['mode', 'value'], path);
    if (record.mode === 'multiple') {
      if (Object.hasOwn(record, 'unit'))
        return templateContractError(path, 'multiple spacing has no point unit');
      return { mode: 'multiple', value: positiveNumber(record.value, `${path}.value`) };
    }
    if ((record.mode !== 'exact' && record.mode !== 'atLeast') || record.unit !== 'pt')
      return templateContractError(
        path,
        'expected exact/atLeast spacing in pt or multiple spacing',
      );
    return {
      mode: record.mode,
      unit: 'pt',
      value: positiveNumber(record.value, `${path}.value`),
    };
  }
  const record = templateRecord(input, ['unit', 'value'], ['unit', 'value'], path);
  if (record.unit !== 'pt')
    return templateContractError(path, 'only explicit pt units are supported');
  return {
    unit: 'pt',
    value: positiveNumber(record.value, `${path}.value`, property !== 'fontSize'),
  };
}

export function templatePropertyNames(
  kind: 'paragraph' | 'section',
): readonly TemplatePropertyName[] {
  if (kind !== 'paragraph' && kind !== 'section')
    return templateContractError('kind', 'unknown target kind');
  return kind === 'paragraph' ? templateParagraphPropertyNames : templateSectionPropertyNames;
}

/**
 * Parse unknown caller data into a detached contract. Validity is structural,
 * not approval of its source, unit policy, host support or document coverage.
 */
export function parseDocumentTemplateSpec(input: unknown): DocumentTemplateSpec {
  const root = templateRecord(
    input,
    ['schemaVersion', 'id', 'version', 'title', 'sources', 'scope', 'unresolvedFields', 'rules'],
    ['schemaVersion', 'id', 'version', 'title', 'sources', 'scope', 'unresolvedFields', 'rules'],
    'template',
  );
  if (root.schemaVersion !== 1)
    return templateContractError('template.schemaVersion', 'expected 1');
  const sourceIds = new Set<string>();
  const sources = templateArray(root.sources, 'template.sources').map((input, index) => {
    const path = `template.sources[${index}]`;
    const source = templateRecord(
      input,
      ['id', 'title', 'reference', 'provenance'],
      ['id', 'title', 'reference', 'provenance'],
      path,
    );
    const id = templateText(source.id, `${path}.id`);
    if (sourceIds.has(id)) return templateContractError(path, 'duplicate source id');
    sourceIds.add(id);
    if (source.provenance !== 'caller-supplied')
      return templateContractError(path, 'source provenance must remain caller-supplied');
    return {
      id,
      title: templateText(source.title, `${path}.title`),
      reference: templateText(source.reference, `${path}.reference`),
      provenance: 'caller-supplied' as const,
    };
  });
  const scope = templateRecord(
    root.scope,
    ['documentRole', 'applicability'],
    ['documentRole', 'applicability'],
    'template.scope',
  );
  const unresolvedFields = templateArray(
    root.unresolvedFields,
    'template.unresolvedFields',
    true,
  ).map((value, index) => templateText(value, `template.unresolvedFields[${index}]`));
  if (new Set(unresolvedFields).size !== unresolvedFields.length)
    return templateContractError('template.unresolvedFields', 'duplicate unresolved field');
  const ruleIds = new Set<string>();
  const occupiedProperties = new Set<string>();
  const rules = templateArray(root.rules, 'template.rules').map(
    (input, index): DocumentTemplateRule => {
      const path = `template.rules[${index}]`;
      const rule = templateRecord(
        input,
        ['id', 'kind', 'role', 'sourceIds', 'properties'],
        ['id', 'kind', 'role', 'sourceIds', 'properties'],
        path,
      );
      const id = templateText(rule.id, `${path}.id`);
      if (ruleIds.has(id)) return templateContractError(path, 'duplicate rule id');
      ruleIds.add(id);
      if (rule.kind !== 'paragraph' && rule.kind !== 'section')
        return templateContractError(path, 'unknown target kind');
      const kind = rule.kind;
      const role = templateText(rule.role, `${path}.role`);
      const references = templateArray(rule.sourceIds, `${path}.sourceIds`).map(
        (value, referenceIndex) => {
          const sourceId = templateText(value, `${path}.sourceIds[${referenceIndex}]`);
          if (!sourceIds.has(sourceId))
            return templateContractError(path, 'unknown source reference');
          return sourceId;
        },
      );
      if (new Set(references).size !== references.length)
        return templateContractError(path, 'duplicate source reference');
      const properties = templateRecord(
        rule.properties,
        templatePropertyNames(kind),
        [],
        `${path}.properties`,
      );
      if (!Object.keys(properties).length)
        return templateContractError(path, 'a rule must specify at least one property');
      const parsed: Partial<Record<TemplatePropertyName, TemplatePropertyValue>> = {};
      for (const property of templatePropertyNames(kind)) {
        if (!Object.hasOwn(properties, property)) continue;
        const conflictKey = JSON.stringify([kind, role, property]);
        if (occupiedProperties.has(conflictKey))
          return templateContractError(path, 'overlapping rules for the same role and property');
        occupiedProperties.add(conflictKey);
        parsed[property] = parseTemplateProperty(
          property,
          properties[property],
          `${path}.properties.${property}`,
        );
      }
      return { id, kind, role, sourceIds: references, properties: parsed } as DocumentTemplateRule;
    },
  );
  return {
    schemaVersion: 1,
    id: templateText(root.id, 'template.id'),
    version: templateText(root.version, 'template.version'),
    title: templateText(root.title, 'template.title'),
    sources,
    scope: {
      documentRole: templateText(scope.documentRole, 'template.scope.documentRole'),
      applicability: templateText(scope.applicability, 'template.scope.applicability'),
    },
    unresolvedFields,
    rules,
  };
}
