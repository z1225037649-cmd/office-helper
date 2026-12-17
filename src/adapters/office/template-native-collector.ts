import {
  parseDocumentTemplateReadView,
  type DocumentTemplateReadView,
  type NativeTemplateLocationView,
  type NativeTemplatePropertyObservation,
} from '../../features/document-styles/template-native-contract';
import { templateRecord } from '../../features/document-styles/template-spec';
import { indexWordTemplateBody } from './template-native-spacing';

/** Code-unit budgets apply before any XML is hashed; nothing is truncated. */
export const wordTemplateCollectorLimits = Object.freeze({
  locations: 1500,
  tables: 1500,
  textCodeUnits: 120_000,
  xmlCodeUnits: 1_000_000,
  totalXmlCodeUnits: 8_000_000,
  batchSize: 20,
});

interface Loadable {
  load(properties: string | string[]): unknown;
}
interface NativeResult {
  readonly value: unknown;
}
interface NativeRange {
  getOoxml(): NativeResult;
}
interface NativeFont extends Loadable {
  readonly nameAscii: unknown;
  readonly nameOther: unknown;
  readonly nameFarEast: unknown;
  readonly size: unknown;
}
interface NativeParagraph extends Loadable {
  readonly text: unknown;
  readonly isListItem: unknown;
  readonly tableNestingLevel: unknown;
  readonly alignment: unknown;
  readonly lineSpacing: unknown;
  readonly font: NativeFont;
  getRange(location: 'Whole'): NativeRange;
}
interface NativeCollection<T> extends Loadable {
  readonly items: readonly T[];
}
interface NativePageSetup extends Loadable {
  readonly topMargin: unknown;
  readonly rightMargin: unknown;
  readonly bottomMargin: unknown;
  readonly leftMargin: unknown;
  readonly headerDistance: unknown;
  readonly footerDistance: unknown;
}
interface NativeSection {
  readonly pageSetup: NativePageSetup;
}

/** Only the SDK's read operations used by this collector are exposed. */
export interface WordTemplateCollectorContext {
  readonly document: Loadable & {
    readonly body: {
      readonly paragraphs: NativeCollection<NativeParagraph>;
      readonly tables: NativeCollection<unknown>;
      getOoxml(): NativeResult;
    };
    readonly sections: NativeCollection<NativeSection>;
    readonly changeTrackingMode: unknown;
  };
  sync(): PromiseLike<unknown>;
}

export interface WordTemplateCollectorPort {
  isSetSupported(set: 'WordApi' | 'WordApiDesktop', version: '1.3' | '1.4'): boolean;
  run<T>(read: (context: WordTemplateCollectorContext) => Promise<T>): PromiseLike<T>;
}

export type WordTemplateProofGroup =
  'structure' | 'bodyXml' | 'paragraphXml' | 'paragraphText' | 'paragraphFormat' | 'pageSetup';

export type WordTemplateProofDigests = Readonly<Record<WordTemplateProofGroup, string>>;

export interface WordTemplateCollectorOptions {
  /** All four fields are this call's labels, never native identity evidence. */
  readonly adapterSession: string;
  readonly ownerId: string;
  readonly lifetimeGeneration: number;
  readonly readSequence: number;
  readonly diagnosticName?: string;
  readonly signal?: AbortSignal;
  /** A false, non-boolean or throwing result invalidates this call. */
  readonly isCurrent?: () => boolean;
}

export type WordTemplateCollectorStage =
  | 'input'
  | 'requirements-word-api13'
  | 'requirements-word-api14'
  | 'requirements-word-api-desktop13'
  | 'run'
  | 'collections'
  | 'revisions'
  | 'body-ooxml'
  | 'paragraph-load'
  | 'paragraph-ooxml'
  | 'paragraph-text'
  | 'paragraph-structure'
  | 'paragraph-fonts'
  | 'paragraph-font-size'
  | 'paragraph-line-spacing'
  | 'paragraph-alignment'
  | 'section-load'
  | 'section-page-setup'
  | 'digest'
  | 'publish';

export type WordTemplateCollectorFailureCode =
  | 'invalid-input'
  | 'cancelled'
  | 'invalidated'
  | 'unsupported-requirement'
  | 'requirement-check-failed'
  | 'native-read-failed'
  | 'invalid-native-return'
  | 'budget-exceeded'
  | 'digest-unavailable'
  | 'digest-failed';

/** A fixed scalar classification, without raw strings, objects or native errors. */
export type WordTemplateCollectorFontSizeDiagnostic = {
  readonly schemaVersion: 1;
  readonly kind: 'paragraph-font-size';
  readonly index: number;
} & (
  | {
      readonly returnedKind:
        'null' | 'string' | 'boolean' | 'undefined' | 'object' | 'function' | 'symbol' | 'bigint';
    }
  | {
      readonly returnedKind: 'number';
      readonly numberKind: 'finite';
      readonly numericValue: number;
    }
  | { readonly returnedKind: 'number'; readonly numberKind: 'NaN' | '+inf' | '-inf' }
);

interface NoNativePermission {
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
}
export type WordTemplateCollectorResult = NoNativePermission &
  (
    | {
        readonly ok: true;
        readonly read: DocumentTemplateReadView;
        readonly requirementsSummary: {
          readonly wordApi13: true;
          readonly wordApi14: true;
          readonly wordApiDesktop13: true;
        };
      }
    | {
        readonly ok: false;
        readonly failure: {
          readonly code: WordTemplateCollectorFailureCode;
          readonly stage: WordTemplateCollectorStage;
          readonly diagnostic?: WordTemplateCollectorFontSizeDiagnostic;
        };
      }
  );

const noPermission = {
  nativeVerified: false,
  writePermission: false,
  restorePermission: false,
} as const;
const pageFields = [
  ['marginTop', 'topMargin'],
  ['marginRight', 'rightMargin'],
  ['marginBottom', 'bottomMargin'],
  ['marginLeft', 'leftMargin'],
  ['headerDistance', 'headerDistance'],
  ['footerDistance', 'footerDistance'],
] as const;
const unavailable: NativeTemplatePropertyObservation = Object.freeze({
  status: 'unavailable',
  reason: 'unproven',
  directOrigin: 'unproven',
});

interface CollectionFailure {
  readonly code: WordTemplateCollectorFailureCode;
  readonly stage: WordTemplateCollectorStage;
  readonly diagnostic?: WordTemplateCollectorFontSizeDiagnostic;
}
// Never inspect an unknown thrown object's prototype or public fields. A port
// can catch a failure, but cannot change or forge its private enum metadata.
const internalFailures = new WeakMap<object, Readonly<CollectionFailure>>();
function collectionFailure(error: unknown): Readonly<CollectionFailure> | undefined {
  return (typeof error === 'object' && error !== null) || typeof error === 'function'
    ? internalFailures.get(error)
    : undefined;
}
function fail(
  code: WordTemplateCollectorFailureCode,
  stage: WordTemplateCollectorStage,
  diagnostic?: WordTemplateCollectorFontSizeDiagnostic,
): never {
  const error: object = Object.freeze(Object.create(null));
  internalFailures.set(
    error,
    Object.freeze({ code, stage, ...(diagnostic === undefined ? {} : { diagnostic }) }),
  );
  throw error;
}
function failure(error: CollectionFailure): WordTemplateCollectorResult {
  return Object.freeze({
    ...noPermission,
    ok: false,
    failure: Object.freeze({
      code: error.code,
      stage: error.stage,
      ...(error.diagnostic === undefined ? {} : { diagnostic: error.diagnostic }),
    }),
  });
}
function label(value: unknown): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 200)
    return fail('invalid-input', 'input');
  return value;
}
function sequence(value: unknown): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)
    return fail('invalid-input', 'input');
  return value === 0 ? 0 : value;
}
function items<T>(value: readonly T[], maximum: number): T[] {
  if (!Array.isArray(value)) return fail('invalid-native-return', 'collections');
  if (value.length > maximum) return fail('budget-exceeded', 'collections');
  const detached: T[] = [];
  for (let index = 0; index < value.length; index++) {
    if (
      !Object.hasOwn(value, index) ||
      value[index] == null ||
      typeof value[index] !== 'object' ||
      Array.isArray(value[index])
    )
      return fail('invalid-native-return', 'collections');
    detached.push(value[index]!);
  }
  return detached;
}
function finite(value: unknown, stage: WordTemplateCollectorStage, allowZero = true): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || (allowZero ? value < 0 : value <= 0))
    return fail('invalid-native-return', stage);
  return value;
}
function text(value: unknown, stage: WordTemplateCollectorStage): string {
  if (typeof value !== 'string') return fail('invalid-native-return', stage);
  return value;
}
function xmlPayload(value: unknown, stage: WordTemplateCollectorStage): string {
  const raw = text(value, stage);
  if (raw.length > wordTemplateCollectorLimits.xmlCodeUnits) return fail('budget-exceeded', stage);
  if (!raw.trim()) return fail('invalid-native-return', stage);
  return raw;
}
function revisionMode(value: unknown) {
  if (value === 'Off' || value === 'TrackAll' || value === 'TrackMineOnly') return value;
  return fail('invalid-native-return', 'revisions');
}
function paragraphFontName(value: unknown): string | null {
  return value === null ? null : text(value, 'paragraph-fonts');
}
function fontSizeDiagnostic(
  value: unknown,
  index: number,
): WordTemplateCollectorFontSizeDiagnostic {
  const base = { schemaVersion: 1, kind: 'paragraph-font-size', index } as const;
  const returnedKind = typeof value;
  if (returnedKind === 'number') {
    const numericValue = value as number;
    if (Number.isFinite(numericValue))
      return Object.freeze({
        ...base,
        returnedKind: 'number',
        numberKind: 'finite',
        numericValue,
      });
    return Object.freeze({
      ...base,
      returnedKind: 'number',
      numberKind: Number.isNaN(numericValue) ? 'NaN' : numericValue > 0 ? '+inf' : '-inf',
    });
  }
  // typeof and null comparison do not access fields, traverse or coerce objects.
  return Object.freeze({ ...base, returnedKind: value === null ? 'null' : returnedKind });
}
function paragraphFontSize(value: unknown, index: number): number | null {
  if (value === null) return null;
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0)
    return fail('invalid-native-return', 'paragraph-font-size', fontSizeDiagnostic(value, index));
  return value;
}
function known(value: NativeTemplatePropertyObservation & { status: 'known' }) {
  return value;
}
function point(
  value: number,
  directOrigin: 'captured' | 'unproven' = 'unproven',
): NativeTemplatePropertyObservation {
  return known({ status: 'known', value: { unit: 'pt', value }, directOrigin });
}
function numberText(value: number): string {
  return Object.is(value, -0) ? '-0' : String(value);
}
function rawFrame(value: string | number | boolean | null): string {
  if (value === null) return 'null:';
  if (typeof value === 'number') return `number:${numberText(value)}`;
  return `${typeof value}:${value}`;
}
function alignment(value: unknown): NativeTemplatePropertyObservation {
  if (value === 'Mixed') return { status: 'mixed', directOrigin: 'unproven' };
  if (value === 'Unknown') return unavailable;
  const values = { Left: 'left', Centered: 'center', Right: 'right', Justified: 'both' } as const;
  if (typeof value !== 'string' || !Object.hasOwn(values, value))
    return fail('invalid-native-return', 'paragraph-alignment');
  return known({
    status: 'known',
    value: values[value as keyof typeof values],
    directOrigin: 'unproven',
  });
}

const nativePort: WordTemplateCollectorPort = {
  isSetSupported: (set, version) =>
    typeof Office !== 'undefined' && Office.context.requirements.isSetSupported(set, version),
  run: (read) => Word.run(read),
};

/**
 * An isolated read, with no tracked anchors, writer, receipt or shared owner.
 * Labels identify this invocation only. Even a corroborated direct property
 * establishes neither native identity nor a safe write or restore target.
 */
export async function collectWordTemplateRead(
  options: WordTemplateCollectorOptions,
  port: WordTemplateCollectorPort = nativePort,
  // Paired diagnostics only. Keep group hashes out of the exported read contract.
  pairedDigests?: WeakMap<DocumentTemplateReadView, WordTemplateProofDigests>,
): Promise<WordTemplateCollectorResult> {
  let stage: WordTemplateCollectorStage = 'input';
  let check = (_stage: WordTemplateCollectorStage) => {};
  try {
    // Snapshot data descriptors and callback references before the first await.
    const input = templateRecord(
      options,
      [
        'adapterSession',
        'ownerId',
        'lifetimeGeneration',
        'readSequence',
        'diagnosticName',
        'signal',
        'isCurrent',
      ],
      ['adapterSession', 'ownerId', 'lifetimeGeneration', 'readSequence'],
      'collector.options',
    );
    const binding = {
      adapterSession: label(input.adapterSession),
      ownerId: label(input.ownerId),
      lifetimeGeneration: sequence(input.lifetimeGeneration),
      readSequence: sequence(input.readSequence),
      ...(Object.hasOwn(input, 'diagnosticName')
        ? { diagnosticName: label(input.diagnosticName) }
        : {}),
    };
    const portInput = templateRecord(
      port,
      ['isSetSupported', 'run'],
      ['isSetSupported', 'run'],
      'collector.port',
    );
    if (typeof portInput.isSetSupported !== 'function' || typeof portInput.run !== 'function')
      return fail('invalid-input', 'input');
    const supports = portInput.isSetSupported as WordTemplateCollectorPort['isSetSupported'];
    const run = portInput.run as WordTemplateCollectorPort['run'];
    if (Object.hasOwn(input, 'isCurrent') && typeof input.isCurrent !== 'function')
      return fail('invalid-input', 'input');
    const isCurrent = input.isCurrent as (() => boolean) | undefined;
    const signal = input.signal;
    const aborted = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted')!.get!;
    if (Object.hasOwn(input, 'signal')) {
      try {
        aborted.call(signal);
      } catch {
        return fail('invalid-input', 'input');
      }
    }
    check = (currentStage) => {
      try {
        if (signal !== undefined && aborted.call(signal)) fail('cancelled', currentStage);
        if (isCurrent !== undefined && isCurrent() !== true) fail('invalidated', currentStage);
        if (signal !== undefined && aborted.call(signal)) fail('cancelled', currentStage);
      } catch (error) {
        if (collectionFailure(error)) throw error;
        fail('invalidated', currentStage);
      }
    };
    const awaitRead = async <T>(
      currentStage: WordTemplateCollectorStage,
      action: () => PromiseLike<T>,
      code: WordTemplateCollectorFailureCode = 'native-read-failed',
      guard: (currentStage: WordTemplateCollectorStage) => void = check,
    ): Promise<T> => {
      stage = currentStage;
      guard(currentStage);
      let value: T;
      try {
        value = await action();
      } catch (error) {
        const recorded = collectionFailure(error);
        try {
          guard(currentStage);
        } catch (expired) {
          // Recheck even on rejection, but retain the first precise point at
          // which an inner sync/hash already observed this invalidation.
          if (recorded && (recorded.code === 'cancelled' || recorded.code === 'invalidated'))
            throw error;
          throw expired;
        }
        if (recorded) throw error;
        return fail(code, currentStage);
      }
      guard(currentStage);
      return value;
    };
    for (const [set, version, requirementStage] of [
      ['WordApi', '1.3', 'requirements-word-api13'],
      ['WordApi', '1.4', 'requirements-word-api14'],
      ['WordApiDesktop', '1.3', 'requirements-word-api-desktop13'],
    ] as const) {
      stage = requirementStage;
      check(stage);
      let supported: unknown;
      try {
        supported = supports(set, version);
      } catch {
        check(stage);
        return fail('requirement-check-failed', stage);
      }
      check(stage);
      if (typeof supported !== 'boolean') return fail('invalid-native-return', stage);
      if (!supported) return fail('unsupported-requirement', stage);
    }

    let callbackCalls = 0;
    let runClosed = false;
    let capturedRead: DocumentTemplateReadView | undefined;
    let digests: WordTemplateProofDigests | undefined;
    let returnedRead: DocumentTemplateReadView;
    try {
      returnedRead = await awaitRead('run', () =>
        run(async (context) => {
          callbackCalls++;
          const checkNative = (currentStage: WordTemplateCollectorStage) => {
            check(currentStage);
            if (runClosed || callbackCalls !== 1) fail('invalid-native-return', currentStage);
          };
          const awaitNative = <T>(
            currentStage: WordTemplateCollectorStage,
            action: () => PromiseLike<T>,
            code: WordTemplateCollectorFailureCode = 'native-read-failed',
          ) => awaitRead(currentStage, action, code, checkNative);
          checkNative('run');
          try {
            stage = 'collections';
            checkNative(stage);
            const document = context.document;
            const body = document.body;
            const paragraphCollection = body.paragraphs;
            const tableCollection = body.tables;
            const sectionCollection = document.sections;
            paragraphCollection.load('items');
            tableCollection.load('items');
            sectionCollection.load('items');
            const queueBodyRead = () => {
              stage = 'revisions';
              document.load('changeTrackingMode');
              stage = 'body-ooxml';
              return body.getOoxml();
            };
            const bodyResult = queueBodyRead();
            await awaitNative('collections', () => context.sync());
            const paragraphs = items(
              paragraphCollection.items,
              wordTemplateCollectorLimits.locations,
            );
            const sections = items(sectionCollection.items, wordTemplateCollectorLimits.locations);
            const tables = items(tableCollection.items, wordTemplateCollectorLimits.tables);
            if (paragraphs.length + sections.length > wordTemplateCollectorLimits.locations)
              return fail('budget-exceeded', 'collections');
            stage = 'revisions';
            const revision = revisionMode(document.changeTrackingMode);
            let xmlLength = 0;
            let textLength = 0;
            const xml = (value: unknown, xmlStage: WordTemplateCollectorStage): string => {
              const raw = xmlPayload(value, xmlStage);
              xmlLength += raw.length;
              if (xmlLength > wordTemplateCollectorLimits.totalXmlCodeUnits)
                return fail('budget-exceeded', xmlStage);
              return raw;
            };
            stage = 'body-ooxml';
            const bodyXml = xml(bodyResult?.value, stage);
            let closingBody: NativeResult | undefined;
            const bodyIndex =
              revision === 'Off' && tables.length === 0 && sections.length === 1
                ? indexWordTemplateBody(bodyXml, paragraphs.length)
                : undefined;
            let sectionTwips = bodyIndex?.sectionTwips;
            // Typed positional string frames distinguish null, "null", 0 and -0.
            // JSON preserves exact strings, including unpaired UTF-16 surrogates,
            // before UTF-8 encoding for SHA-256.
            const structure = [
              'office-word-template-read-v2',
              'WordApi1.3=true;WordApi1.4=true;WordApiDesktop1.3=true',
              rawFrame(revision),
              rawFrame(paragraphs.length),
              rawFrame(tables.length),
              rawFrame(sections.length),
            ];
            const bodyFrame = rawFrame(bodyXml);
            const proof = [...structure, bodyFrame];
            const locations: NativeTemplateLocationView[] = [];
            const groups: Record<WordTemplateProofGroup, string[]> | undefined = pairedDigests && {
              structure,
              bodyXml: [bodyFrame],
              paragraphXml: [],
              paragraphText: [],
              paragraphFormat: [],
              pageSetup: [],
            };
            for (
              let start = 0;
              start < paragraphs.length;
              start += wordTemplateCollectorLimits.batchSize
            ) {
              stage = 'paragraph-load';
              const pending = paragraphs
                .slice(start, start + wordTemplateCollectorLimits.batchSize)
                .map((paragraph, offset) => {
                  paragraph.load([
                    'text',
                    'isListItem',
                    'tableNestingLevel',
                    'alignment',
                    'lineSpacing',
                  ]);
                  const font = paragraph.font;
                  font.load(['nameAscii', 'nameOther', 'nameFarEast', 'size']);
                  return {
                    paragraph,
                    font,
                    index: start + offset,
                    result: paragraph.getRange('Whole').getOoxml(),
                  };
                });
              if (sections.length === 0 && start + pending.length === paragraphs.length)
                closingBody = queueBodyRead();
              await awaitNative('paragraph-load', () => context.sync());
              for (const { paragraph, font, index, result } of pending) {
                stage = 'paragraph-ooxml';
                const paragraphXml = xml(result.value, stage);
                stage = 'paragraph-text';
                const paragraphText = text(paragraph.text, stage);
                textLength += paragraphText.length;
                if (textLength > wordTemplateCollectorLimits.textCodeUnits)
                  return fail('budget-exceeded', stage);
                stage = 'paragraph-structure';
                const inTable = finite(paragraph.tableNestingLevel, stage);
                const listItem = paragraph.isListItem;
                if (!Number.isSafeInteger(inTable) || typeof listItem !== 'boolean')
                  return fail('invalid-native-return', stage);
                if (inTable !== 0) sectionTwips = undefined;
                stage = 'paragraph-fonts';
                const ascii = paragraphFontName(font.nameAscii);
                const other = paragraphFontName(font.nameOther);
                const eastAsia = paragraphFontName(font.nameFarEast);
                if ([ascii, other, eastAsia].some((name) => name !== null && name.length > 2000))
                  return fail('budget-exceeded', stage);
                stage = 'paragraph-font-size';
                const size = paragraphFontSize(font.size, index);
                stage = 'paragraph-line-spacing';
                const rawLineSpacing = paragraph.lineSpacing;
                const lineSpacing = rawLineSpacing === null ? null : finite(rawLineSpacing, stage);
                stage = 'paragraph-alignment';
                const rawAlignment = paragraph.alignment;
                const observedAlignment = alignment(rawAlignment);
                const xmlFrame = rawFrame(paragraphXml);
                const textFrame = rawFrame(paragraphText);
                const structureFrames = [rawFrame(listItem), rawFrame(inTable)];
                const formatFrames = [
                  rawFrame(ascii),
                  rawFrame(other),
                  rawFrame(eastAsia),
                  rawFrame(size),
                  rawFrame(lineSpacing),
                  rawFrame(rawAlignment as string),
                ];
                proof.push(
                  'paragraph',
                  rawFrame(index),
                  xmlFrame,
                  textFrame,
                  ...structureFrames,
                  ...formatFrames,
                );
                if (groups) {
                  groups.paragraphXml.push(xmlFrame);
                  groups.paragraphText.push(textFrame);
                  groups.structure.push(...structureFrames);
                  groups.paragraphFormat.push(...formatFrames);
                }
                const direct =
                  !listItem && inTable === 0
                    ? bodyIndex?.readParagraph?.(index, paragraphXml, paragraphText, {
                        fontEastAsia: eastAsia,
                        fontSize: size,
                        lineSpacing,
                        alignment: observedAlignment,
                      })
                    : undefined;
                const { eastAsiaOrigins, ...directProperties } = direct ?? {};
                locations.push({
                  kind: 'paragraph',
                  index,
                  id: `paragraph:${index}`,
                  pureSupport: 'unknown',
                  carrier: 'unknown',
                  ...(eastAsiaOrigins ? { eastAsiaOrigins } : {}),
                  properties: {
                    // Script getters do not prove all Unicode Latin text or OOXML
                    // hAnsi origin; retain their exact values only in the proof.
                    fontLatin: unavailable,
                    fontEastAsia:
                      eastAsia !== null && eastAsia.trim()
                        ? known({ status: 'known', value: eastAsia, directOrigin: 'unproven' })
                        : unavailable,
                    // Formatting null can mean default/unset or differing values;
                    // it does not establish a single value or mixed formatting.
                    fontSize: size === null ? unavailable : point(size),
                    // The points getter alone cannot distinguish exact from other modes.
                    lineSpacing: unavailable,
                    alignment: observedAlignment,
                    ...directProperties,
                  },
                });
              }
            }
            for (
              let start = 0;
              start < sections.length;
              start += wordTemplateCollectorLimits.batchSize
            ) {
              stage = 'section-load';
              const pending = sections
                .slice(start, start + wordTemplateCollectorLimits.batchSize)
                .map((section, offset) => {
                  const pageSetup = section.pageSetup;
                  pageSetup.load(pageFields.map(([, native]) => native));
                  return { pageSetup, index: start + offset };
                });
              if (start + pending.length === sections.length) closingBody = queueBodyRead();
              await awaitNative('section-load', () => context.sync());
              for (const { pageSetup, index } of pending) {
                stage = 'section-page-setup';
                const values = pageFields.map(([property, native]) => {
                  const value = finite(pageSetup[native], stage);
                  const frames = ['section-property', rawFrame(index), property, rawFrame(value)];
                  proof.push(...frames);
                  groups?.pageSetup.push(...frames);
                  return { property, value };
                });
                // Word exposes effective values. Only corroborate the complete set of six
                // originals when every getter round-trips to the body's explicit pgMar.
                const twips = sectionTwips;
                const matched =
                  twips &&
                  values.every(
                    ({ property, value }) =>
                      value * 20 === twips[property] && Object.is(value, twips[property] / 20),
                  );
                const properties: NativeTemplateLocationView['properties'] = Object.fromEntries(
                  values.map(({ property, value }) => [
                    property,
                    point(value, matched ? 'captured' : 'unproven'),
                  ]),
                );
                locations.push({
                  kind: 'section',
                  index,
                  id: `section:${index}`,
                  pureSupport: 'unknown',
                  carrier: 'not-applicable',
                  properties,
                });
              }
            }
            // Check the same body and tracking mode at the end of the last native batch.
            // Equal endpoints cannot prove atomicity (changes can be undone mid-read).
            if (paragraphs.length === 0 && sections.length === 0) {
              closingBody = queueBodyRead();
              await awaitNative('body-ooxml', () => context.sync());
            }
            stage = 'revisions';
            if (revisionMode(document.changeTrackingMode) !== revision)
              return fail('invalidated', stage);
            stage = 'body-ooxml';
            // The duplicate verifier has its own payload limit and contributes no proof frame.
            if (xmlPayload(closingBody?.value, stage) !== bodyXml)
              return fail('invalidated', stage);
            stage = 'digest';
            checkNative(stage);
            const subtle = globalThis.crypto?.subtle;
            if (!subtle || typeof subtle.digest !== 'function')
              return fail('digest-unavailable', stage);
            const digestFrames = async (frames: string[]) => {
              const bytes = new TextEncoder().encode(JSON.stringify(frames));
              const digest = await awaitNative(
                'digest',
                () => subtle.digest('SHA-256', bytes),
                'digest-failed',
              );
              if (!(digest instanceof ArrayBuffer) || digest.byteLength !== 32)
                return fail('digest-failed', 'digest');
              return Array.from(new Uint8Array(digest), (byte) =>
                byte.toString(16).padStart(2, '0'),
              ).join('');
            };
            const hash = await digestFrames(proof);
            if (groups) {
              const values = {} as Record<WordTemplateProofGroup, string>;
              for (const key of Object.keys(groups) as WordTemplateProofGroup[])
                values[key] = await digestFrames(groups[key]);
              digests = Object.freeze(values);
            }
            const read = parseDocumentTemplateReadView({
              ...binding,
              ...noPermission,
              kind: 'document-template-native-read-view',
              source: 'office-word-native-observation',
              contentProofKey: `sha256:${hash}`,
              requirements: {
                wordApi13: { status: 'known', value: true },
                wordApiDesktop13: { status: 'known', value: true },
              },
              identity: { status: 'known', value: 'unproven' },
              revisions: { status: 'known', value: revision },
              tables: { status: 'known', value: tables.length },
              sections: { status: 'known', value: sections.length },
              locations,
            });
            checkNative('publish');
            capturedRead = read;
            return read;
          } catch (error) {
            if (collectionFailure(error)) throw error;
            return fail('native-read-failed', stage);
          }
        }),
      );
    } finally {
      // A port that abandons or retains the callback cannot resume native work
      // after the outer run settles, on either fulfillment or rejection.
      runClosed = true;
    }
    stage = 'publish';
    check(stage);
    if (callbackCalls !== 1 || capturedRead === undefined || returnedRead !== capturedRead)
      return fail('invalid-native-return', stage);
    let read: DocumentTemplateReadView;
    try {
      read = parseDocumentTemplateReadView(returnedRead);
    } catch {
      check(stage);
      return fail('invalid-native-return', stage);
    }
    check(stage);
    if (digests) pairedDigests?.set(read, digests);
    return Object.freeze({
      ...noPermission,
      ok: true,
      read,
      requirementsSummary: Object.freeze({
        wordApi13: true,
        wordApi14: true,
        wordApiDesktop13: true,
      }),
    });
  } catch (error) {
    const recorded = collectionFailure(error);
    if (recorded) stage = recorded.stage;
    try {
      check(stage);
    } catch (expired) {
      const invalidation = collectionFailure(expired);
      if (invalidation) return failure(invalidation);
    }
    return failure(
      recorded ?? { code: stage === 'input' ? 'invalid-input' : 'native-read-failed', stage },
    );
  }
}
