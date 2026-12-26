import type { EditorCore } from './editor-core';

const CELL = 'td, .dve-print-cell';

/** Loads the row and column resize handles when a pointer first reaches a table. */
export function attachTableResize(core: EditorCore): void {
	const { canvas } = core.shell;
	if (!canvas) return;
	const reach = (event: PointerEvent) => {
		if (!(event.target instanceof Element) || !event.target.closest(CELL)) return;
		canvas.removeEventListener('pointerover', reach);
		void import('./table-resize')
			.then(({ startTableResize }) => startTableResize(core, canvas, event))
			.catch((error: unknown) => {
				canvas.addEventListener('pointerover', reach);
				core.host.reportError(error);
			});
	};
	canvas.addEventListener('pointerover', reach);
}
