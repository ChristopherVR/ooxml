/**
 * `format-pane-strings.ts` as this package's build bundles it (`tsup.config.ts`): its `controls`
 * and `chart-format-locales` entries export every translation (`CHART_FORMAT_STRINGS`) anyway, so
 * the pane reads them at once instead of loading them. Same exports, checked by
 * `format-pane-strings.test.ts`.
 *
 * @module chart/format-pane-strings-static
 */
import { CHART_FORMAT_STRINGS } from './format-pane-locales/index';
import type { ChartFormatLocale } from './format-pane-locales/locales';

export const chartFormatStrings = (locale: ChartFormatLocale): Readonly<Record<string, string>> =>
	CHART_FORMAT_STRINGS[locale];

export const loadChartFormatStrings = (): Promise<void> => Promise.resolve();

export const requestChartFormatStrings = (_locale: ChartFormatLocale, _ready: () => void): void =>
	undefined;
