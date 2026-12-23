// The small, always loaded half of View > Window: where the shell says what a window needs and the
// commands read how many there are. The windows themselves load on the first New Window.
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { EditorCore } from '../editor-core';
import type { WorkbookWindows } from './controller';

export interface WindowHost {
	readonly core: EditorCore;
	/** The element the grid is mounted in; the windows lay it out while there are several. */
	readonly gridHost: HTMLElement;
}

const hosts = new WeakMap<EditorContext, WindowHost>();

export function provideWindowHost(ctx: EditorContext, host: WindowHost): void {
	hosts.set(ctx, host);
}

export const hasWindowHost = (ctx: EditorContext): boolean => hosts.has(ctx);

/** The open windows, or undefined while the workbook has only its first one. */
export const windowsOf = (ctx: EditorContext): WorkbookWindows | undefined =>
	hosts.get(ctx)?.core.windows;

/** The windows of the workbook, created with its first window on the first call. */
export async function openWindows(ctx: EditorContext): Promise<WorkbookWindows | undefined> {
	const host = hosts.get(ctx);
	if (!host?.core.workbook) return undefined;
	const { workbook } = host.core;
	const { WorkbookWindows } = await import('./controller');
	if (host.core.workbook !== workbook) return undefined;
	return (host.core.windows ??= new WorkbookWindows(host));
}
