/**
 * Paints the page and the slide picture of View > Notes Page with the DOM slide renderer. The
 * view loads this module, and the renderer with it, when it first opens.
 *
 * @module dom/notes-page-artwork
 */
import { createTranslator } from '../i18n/translator';
import type { NotesPageLayout, NotesPageViewState } from '../render';
import { onPptxChartEngine } from './chart-engine';
import { createLazyChartRegistry } from './elements';
import { disposePptxRenderStage, renderSlideStage } from './slide-stage';

export interface NotesPageArtwork {
	paint(state: NotesPageViewState, layout: NotesPageLayout): void;
	dispose(): void;
}

export function createNotesPageArtwork(
	pageHost: HTMLElement,
	slideHost: HTMLElement,
): NotesPageArtwork {
	const registry = createLazyChartRegistry();
	let repaint: (() => void) | undefined;
	const unwatchCharts = onPptxChartEngine(() => repaint?.());
	const clear = (host: HTMLElement) => {
		for (const child of host.children) disposePptxRenderStage(child);
		host.replaceChildren();
	};
	return {
		paint(state, layout) {
			repaint = () => {
				const theme = state.theme;
				const shared = {
					document: pageHost.ownerDocument,
					mediaDataUrls: state.mediaDataUrls ?? new Map<string, string>(),
					registry,
					t: state.translate ?? createTranslator(),
					exposeElementIds: false,
					linkedContent: state.linkedContent === true,
					...(theme?.colorScheme && { colorScheme: theme.colorScheme }),
					...(theme?.fontScheme && { fontScheme: theme.fontScheme }),
					...(theme?.formatScheme && { formatScheme: theme.formatScheme }),
					...(state.tableStyleMap && { tableStyleMap: state.tableStyleMap }),
				};
				clear(pageHost);
				clear(slideHost);
				pageHost.append(
					renderSlideStage({
						...shared,
						slide: layout.page,
						canvasSize: layout.size,
						fieldContext: layout.pageFields,
					}),
				);
				if (layout.slideFrame) {
					slideHost.append(
						renderSlideStage({
							...shared,
							slide: layout.slide,
							canvasSize: state.canvasSize,
							fieldContext: layout.pageFields,
							scale: layout.slideFrame.width / state.canvasSize.width,
						}),
					);
				}
			};
			repaint();
		},
		dispose() {
			unwatchCharts();
			repaint = undefined;
			clear(pageHost);
			clear(slideHost);
		},
	};
}
