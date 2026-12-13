import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { genericReportRequestProfile } from './generic-profile';

interface RecordedProfile {
  id: string;
  version: string;
  sourceSha256: string;
  documentContentIsInstruction: boolean;
  categories: { id: string; decision: Record<string, unknown> }[];
}

describe('public generic template runtime profile', () => {
  it('binds the exact preserved source version and every explicitly selected property', () => {
    const recorded = JSON.parse(
      readFileSync(
        new URL('../../../docs/templates/generic-report-request-v1/profile.json', import.meta.url),
        'utf8',
      ),
    ) as RecordedProfile;
    const source = readFileSync(
      new URL(
        '../../../docs/templates/generic-report-request-v1/reference-original.docx',
        import.meta.url,
      ),
    );
    const sourceBefore = Buffer.from(source);
    const decisions = new Map(recorded.categories.map(({ id, decision }) => [id, decision]));
    const runtime = genericReportRequestProfile;
    expect(runtime.referenceSha256).toBe(recorded.sourceSha256);
    expect(createHash('sha256').update(source).digest('hex')).toBe(runtime.referenceSha256);
    expect(runtime.specification).toMatchObject({ id: recorded.id, version: recorded.version });
    expect(recorded.documentContentIsInstruction).toBe(false);
    const roles = decisions.get('scope-and-roles')!.roles as string[];
    expect(runtime.specification.rules.map((rule) => rule.role)).toEqual(roles);
    expect(decisions.get('scope-and-roles')).toMatchObject({
      binding: 'explicit-only',
      automaticContentOrStyleInference: false,
    });
    const fonts = decisions.get('fonts')!.eastAsia as Record<string, string>;
    const sizes = decisions.get('font-sizes')!;
    const lines = decisions.get('line-spacing')!;
    const margins = decisions.get('page-margins')!;
    const distances = decisions.get('headers-footers-page-numbers')!;
    for (const rule of runtime.specification.rules) {
      if (rule.kind === 'paragraph') {
        expect(rule.properties).toEqual({
          fontEastAsia: fonts[rule.role],
          fontSize: { unit: 'pt', value: sizes[rule.role] },
          lineSpacing: { mode: 'exact', unit: 'pt', value: lines[rule.role] },
          ...(rule.role === 'title' ? { alignment: decisions.get('alignment')!.title } : {}),
        });
      } else {
        expect(rule.properties).toEqual({
          marginTop: { unit: 'pt', value: margins.top },
          marginBottom: { unit: 'pt', value: margins.bottom },
          marginLeft: { unit: 'pt', value: margins.left },
          marginRight: { unit: 'pt', value: margins.right },
          headerDistance: { unit: 'pt', value: distances.headerDistancePt },
          footerDistance: { unit: 'pt', value: distances.footerDistancePt },
        });
      }
    }
    expect(runtime.specification.unresolvedFields.join('；')).toMatch(/原生.*尚未验证/u);
    expect(source).toEqual(sourceBefore);
    expect(runtime.specification).not.toHaveProperty('nativeVerified');
  });
});
