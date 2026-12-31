import { createPresetLibrary, hasExactKeys } from '../../services/preset-library';
import { parseResidualTerms } from './residuals';

export interface AuditSettings {
  baseline: string;
  previousTerms: string[] | null;
}

export const auditPresetLibrary = createPresetLibrary<AuditSettings>(
  'office-helper.audit-presets.v1',
  (settings) => {
    const { baseline, previousTerms } = settings;
    if (
      !hasExactKeys(settings, ['baseline', 'previousTerms']) ||
      typeof baseline !== 'string' ||
      !(baseline === 'common' || baseline === 'generic' || /^personal:\S.*$/u.test(baseline)) ||
      (previousTerms !== null &&
        (!Array.isArray(previousTerms) || !previousTerms.every((term) => typeof term === 'string')))
    )
      throw new TypeError('文档核查方案格式无效。');
    return {
      baseline,
      previousTerms: previousTerms === null ? null : parseResidualTerms(previousTerms),
    };
  },
);
