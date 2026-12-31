import { createPresetLibrary, hasExactKeys, isRecord } from '../../services/preset-library';
import { stampPageNumbers } from './layout';

export interface PdfOverlaySettings {
  pageNumber: boolean;
  numberFormat: 'page-of-total' | 'page-only';
  numberPosition: 'bottom-center' | 'bottom-right';
  skipFirst: boolean;
  numberSize: number;
  watermark: boolean;
  watermarkText: string;
  watermarkOpacity: number;
  watermarkSize: number;
  watermarkAngle: number;
  tiled: boolean;
  stamp: boolean;
  stampMode: 'single' | 'crossPage';
  stampEdge: 'right' | 'left';
  removeWhite: boolean;
  whiteStrength: number;
  stampWidth: number;
  stampOpacity: number;
  stampPages: string;
  stampX: number;
  stampY: number;
}
export const overlayDefaults: PdfOverlaySettings = {
  pageNumber: false,
  numberFormat: 'page-of-total',
  numberPosition: 'bottom-center',
  skipFirst: false,
  numberSize: 10,
  watermark: false,
  watermarkText: '仅供本次使用',
  watermarkOpacity: 0.15,
  watermarkSize: 28,
  watermarkAngle: -35,
  tiled: false,
  stamp: false,
  stampMode: 'single',
  stampEdge: 'right',
  removeWhite: true,
  whiteStrength: 50,
  stampWidth: 42,
  stampOpacity: 0.9,
  stampPages: '1',
  stampX: 0.75,
  stampY: 0.75,
};

const keys = Object.keys(overlayDefaults) as (keyof PdfOverlaySettings)[];
const bounds = {
  numberSize: [6, 24],
  watermarkOpacity: [0.05, 0.8],
  watermarkSize: [10, 72],
  watermarkAngle: [-90, 90],
  whiteStrength: [0, 100],
  stampWidth: [15, 80],
  stampOpacity: [0.1, 1],
  stampX: [0, 1],
  stampY: [0, 1],
} as const;

export function captureOverlays(settings: PdfOverlaySettings): PdfOverlaySettings {
  return Object.fromEntries(
    keys.map((key) => [key, settings[key]]),
  ) as unknown as PdfOverlaySettings;
}

export const pdfPresetLibrary = createPresetLibrary<{ settings: PdfOverlaySettings }>(
  'office-helper.pdf-presets.v1',
  (value) => {
    const { settings } = value;
    if (
      !hasExactKeys(value, ['settings']) ||
      !isRecord(settings) ||
      !hasExactKeys(settings, keys) ||
      keys.some((key) => typeof settings[key] !== typeof overlayDefaults[key])
    )
      throw new TypeError('PDF 方案字段无效。');
    const parsed = settings as unknown as PdfOverlaySettings;
    for (const [key, [min, max]] of Object.entries(bounds)) {
      const amount = settings[key];
      if (typeof amount !== 'number' || !Number.isFinite(amount) || amount < min || amount > max)
        throw new TypeError('PDF 方案数值超出范围。');
    }
    if (
      !['page-of-total', 'page-only'].includes(parsed.numberFormat) ||
      !['bottom-center', 'bottom-right'].includes(parsed.numberPosition) ||
      !['single', 'crossPage'].includes(parsed.stampMode) ||
      !['right', 'left'].includes(parsed.stampEdge) ||
      parsed.watermarkText.length > 100 ||
      /\p{Cc}/u.test(parsed.watermarkText) ||
      (parsed.watermark && !parsed.watermarkText.trim())
    )
      throw new TypeError('请检查 PDF 页码、印章模式或水印文字。');
    if (parsed.stampPages.trim() && parsed.stampPages.trim() !== '全部') {
      try {
        stampPageNumbers(parsed.stampPages, 500, parsed.stamp ? parsed.stampMode : undefined);
      } catch (reason) {
        throw new TypeError(reason instanceof Error ? reason.message : '盖章页码无效。');
      }
    }
    return { settings: captureOverlays(parsed) };
  },
);
