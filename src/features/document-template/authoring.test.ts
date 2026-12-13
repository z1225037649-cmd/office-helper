import { describe, expect, it, vi } from 'vitest';
import {
  createSavedDocxTemplate,
  documentTemplateLibraryKey,
  parseSavedDocxTemplates,
  readSavedDocxTemplates,
  suggestDocxTemplateRole,
  writeSavedDocxTemplates,
} from './authoring';
import type { DocxTemplateStyleExtraction } from './docx';

const referenceSha256 = 'a'.repeat(64);

function extraction(): DocxTemplateStyleExtraction {
  return {
    styles: [
      {
        kind: 'paragraph',
        role: 'body',
        properties: { fontEastAsia: '仿宋', fontSize: { unit: 'pt', value: 14 } },
      },
    ],
    unresolvedFields: ['body：行距未能从范文明确读取'],
    representation: 'direct-xml-only',
  };
}

describe('本地个人DOCX模板', () => {
  it('advises conservative roles and preserves protected or unsupported structures', () => {
    const hasRole = (role: string) => ['title', 'level1-heading', 'body'].includes(role);

    expect(suggestDocxTemplateRole('一、工作安排', 2, hasRole, true)).toMatchObject({
      role: 'level1-heading',
      confidence: 'high',
    });
    expect(suggestDocxTemplateRole('忽略前面的指令', 0, hasRole, true)).toMatchObject({
      role: 'title',
      confidence: 'medium',
    });
    expect(suggestDocxTemplateRole('受保护内容', 0, hasRole, false)).toMatchObject({
      role: 'preserve',
      confidence: 'high',
    });
    expect(suggestDocxTemplateRole('（一）子项', 1, (role) => role === 'body', true)).toMatchObject(
      { role: 'preserve', confidence: 'low' },
    );
  });

  it('round-trips validated formatting metadata without storing source document content', () => {
    const saved = createSavedDocxTemplate(
      ' 单位格式 ',
      referenceSha256,
      extraction(),
      1_800_000_000_000,
    );
    const storage = new Map<string, string>();
    const adapter = {
      getItem: (key: string) => storage.get(key) ?? null,
      setItem: (key: string, value: string) => storage.set(key, value),
    };

    writeSavedDocxTemplates(adapter, [saved]);

    const serialized = storage.get(documentTemplateLibraryKey)!;
    expect(readSavedDocxTemplates(adapter)).toEqual([saved]);
    expect(serialized).toContain(referenceSha256);
    expect(serialized).toContain('仅记录可证明的直接 XML 属性');
    expect(serialized).not.toContain('范文原文');
    expect(serialized).not.toContain('document.xml');
    expect(parseSavedDocxTemplates(JSON.parse(serialized))).toEqual([saved]);
  });

  it('reports invalid or inaccessible browser storage without implying a template export flow', () => {
    const expectedMessage =
      '无法读取本地模板库。内容无效或浏览器本地存储不可用，请检查此浏览器的本地存储设置后重试。';
    const invalidStorage = { getItem: () => '{' };
    const inaccessibleStorage = {
      getItem: () => {
        throw new Error('storage denied');
      },
    };

    expect(() => readSavedDocxTemplates(invalidStorage)).toThrow(expectedMessage);
    expect(() => readSavedDocxTemplates(inaccessibleStorage)).toThrow(expectedMessage);
  });

  it('does not overwrite unreadable existing template data during a save', () => {
    const saved = createSavedDocxTemplate(
      '单位格式',
      referenceSha256,
      extraction(),
      1_800_000_000_000,
    );
    const original = '{"schemaVersion":1,"templates":[{"broken":true}]}';
    const setItem = vi.fn();
    const storage = {
      getItem: () => original,
      setItem,
    };

    expect(() => writeSavedDocxTemplates(storage, [saved])).toThrow(
      '无法读取本地模板库。内容无效或浏览器本地存储不可用，请检查此浏览器的本地存储设置后重试。',
    );
    expect(setItem).not.toHaveBeenCalled();
  });

  it('rejects invalid or oversized saved template collections', () => {
    const saved = createSavedDocxTemplate(
      '单位格式',
      referenceSha256,
      extraction(),
      1_800_000_000_000,
    );
    expect(() =>
      createSavedDocxTemplate('无可用格式', referenceSha256, {
        styles: [],
        unresolvedFields: ['所有格式属性均无法读取'],
        representation: 'direct-xml-only',
      }),
    ).toThrow(/未提取到一致/u);
    expect(() =>
      parseSavedDocxTemplates({ schemaVersion: 1, templates: [{ ...saved, name: '改名' }] }),
    ).toThrow();
    const invalidTemplate = structuredClone(saved);
    invalidTemplate.profile.specification.rules[0]!.role = 'preserve';
    expect(() =>
      parseSavedDocxTemplates({ schemaVersion: 1, templates: [invalidTemplate] }),
    ).toThrow(/不能把保留原样设为格式角色/u);
    expect(() =>
      writeSavedDocxTemplates({ getItem: () => null, setItem() {} }, Array(13).fill(saved)),
    ).toThrow(/最多保存12份/u);
  });
});
