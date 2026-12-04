// Where the Excel chart engine (`chart-kit.ts`) is kept once it has loaded. A leaf module: the kit
// registers itself here when it is evaluated, and `chart-engine.ts` (which loads the kit) and every
// light module that calls into it read it from here, so the kit and its loader never import each
// other at evaluation time. The record lives on `globalThis` (`sharedRecord`), so every published
// entry that holds a copy of these modules sees the kit any of them has loaded.
import { sharedRecord } from '../docx/shared-state';
import type { XlsxChartKit } from './chart-kit';

export const chartEngineState = sharedRecord('xlsx.chartEngine.v1', () => ({
	kit: undefined as XlsxChartKit | undefined,
	loading: undefined as Promise<void> | undefined,
	listeners: new Set<() => void>(),
}));

/** Records the kit; called by `chart-kit.ts` when it is evaluated. */
export function registerXlsxChartKit(kit: XlsxChartKit): void {
	chartEngineState.kit ??= kit;
}
