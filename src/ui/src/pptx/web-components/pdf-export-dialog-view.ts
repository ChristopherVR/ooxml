/**
 * What `pptx-ui-pdf-export-dialog` shows once open: the frame, the options and their messages.
 * Loaded the first time the dialog opens (`on-demand.ts`).
 */
import { createInsertDialogFrame } from '../../dialog/insert-dialog-frame';
import {
	initialPdfExportChoice,
	resolvePdfExportSelection,
	validatePdfExportChoice,
} from '../render/pdf-export-range';
import type { PdfExportDialogDetail, PptxUiPdfExportDialogElement } from './pdf-export-dialog';
import { createPdfExportDialogBody } from './pdf-export-dialog-body';

/** The view reads its inputs from the element; the element says when they changed. */
export interface PdfExportDialogView {
	/** Follow the element's `open`. */
	show(): void;
	/** The translator changed. */
	label(): void;
	/** An input changed: it still decides the opening choice until the user changes a control. */
	reseed(): void;
}

const FALLBACK: Record<string, string> = {
	'pptx.pdfExport.dialog.title': 'PDF Options',
	'pptx.pdfExport.dialog.range': 'Range',
	'pptx.pdfExport.dialog.all': 'All',
	'pptx.pdfExport.dialog.current': 'Current slide',
	'pptx.pdfExport.dialog.customShow': 'Custom show',
	'pptx.pdfExport.dialog.selection': 'Selection',
	'pptx.pdfExport.dialog.publish': 'Publish what',
	'pptx.pdfExport.dialog.notes': 'Notes pages',
	'pptx.pdfExport.dialog.handouts': 'Handouts',
	'pptx.pdfExport.dialog.outline': 'Outline',
	'pptx.pdfExport.dialog.properties': 'Document properties',
	'pptx.pdfExport.dialog.tagged': 'Document structure tags for accessibility',
	'pptx.pdfExport.dialog.minimumSize': 'Minimum size (publishing online)',
	'pptx.pdfExport.dialog.tooMany': 'Choose up to 2,000 slides per PDF.',
	'pptx.pdfExport.dialog.slides': 'Slides',
	'pptx.pdfExport.dialog.from': 'From:',
	'pptx.pdfExport.dialog.to': 'To:',
	'pptx.pdfExport.dialog.includeHidden': 'Include hidden slides',
	'pptx.pdfExport.dialog.export': 'Export',
	'pptx.pdfExport.dialog.rangeInvalid': 'Enter slide numbers from 1 to {{count}}.',
	'pptx.pdfExport.dialog.rangeEmpty': 'There are no slides to export in this range.',
	'pptx.pdfExport.dialog.customShowEmpty': 'This custom show has no visible slides to export.',
	'pptx.common.cancel': 'Cancel',
	'pptx.smartart.close': 'Close',
};

export function createPdfExportDialogView(
	host: PptxUiPdfExportDialogElement,
	closed: () => void,
): PdfExportDialogView {
	/** The user changed a control since the dialog opened; until then new inputs re-seed it. */
	let touched = false;
	let seeding = false;

	const text = (key: string, params?: Record<string, string | number>): string => {
		const value = host.translateLabel?.(key, params);
		if (value && value !== key) {
			return value;
		}
		const fallback = FALLBACK[key] ?? key;
		return fallback.replace(/\{\{(\w+)\}\}/gu, (_, name: string) => String(params?.[name] ?? ''));
	};
	const submit = (): void => {
		if (validate() !== undefined) {
			return;
		}
		const choice = body.read();
		host.dispatchEvent(
			new CustomEvent<PdfExportDialogDetail>('pdf-export-confirm', {
				detail: {
					choice,
					selection: resolvePdfExportSelection(choice, host.currentSlide, host.customShows),
				},
				bubbles: true,
				composed: true,
			}),
		);
		frame.dialog.open = false;
		closed();
	};
	const body = createPdfExportDialogBody(
		host.ownerDocument,
		() => {
			if (seeding) return;
			touched = true;
			validate();
		},
		submit,
	);
	const frame = createInsertDialogFrame(host, body.element, submit, closed);
	frame.dialog.style.setProperty('--office-dialog-width', 'min(420px, calc(100vw - 32px))');
	frame.dialog.dataset.testid = 'pptx-pdf-export-dialog';

	/** Show the error of the shown choice (Export is disabled while there is one) and return it. */
	function validate(): string | undefined {
		const error = validatePdfExportChoice(
			body.read(),
			host.slides,
			host.currentSlide,
			host.customShows,
		);
		const message = error
			? text(`pptx.pdfExport.dialog.${error}`, { count: host.slides.length })
			: undefined;
		body.error(message ?? '');
		frame.sync(
			text('pptx.pdfExport.dialog.title'),
			text('pptx.smartart.close'),
			text('pptx.common.cancel'),
			text('pptx.pdfExport.dialog.export'),
			!error,
		);
		return message;
	}

	function label(): void {
		body.label({
			range: text('pptx.pdfExport.dialog.range'),
			all: text('pptx.pdfExport.dialog.all'),
			current: text('pptx.pdfExport.dialog.current'),
			customShow: text('pptx.pdfExport.dialog.customShow'),
			selection: text('pptx.pdfExport.dialog.selection'),
			publish: text('pptx.pdfExport.dialog.publish'),
			notes: text('pptx.pdfExport.dialog.notes'),
			handouts: text('pptx.pdfExport.dialog.handouts'),
			outline: text('pptx.pdfExport.dialog.outline'),
			properties: text('pptx.pdfExport.dialog.properties'),
			tagged: text('pptx.pdfExport.dialog.tagged'),
			minimumSize: text('pptx.pdfExport.dialog.minimumSize'),
			slides: text('pptx.pdfExport.dialog.slides'),
			from: text('pptx.pdfExport.dialog.from'),
			to: text('pptx.pdfExport.dialog.to'),
			includeHidden: text('pptx.pdfExport.dialog.includeHidden'),
		});
		validate();
	}

	/** Show the opening choice for the current inputs. */
	function seed(): void {
		seeding = true;
		try {
			body.setCustomShows(host.customShows);
			body.set(
				initialPdfExportChoice(host.slides.length, host.includeHiddenSlides),
				host.slides.length,
				host.sources,
			);
		} finally {
			seeding = false;
		}
		label();
	}

	return {
		label,
		reseed() {
			if (host.open && frame.dialog.open && !touched) {
				seed();
				return;
			}
			seeding = true;
			body.setCustomShows(host.customShows);
			seeding = false;
			validate();
		},
		show() {
			if (frame.dialog.open === host.open) {
				return;
			}
			if (host.open) {
				touched = false;
				seed();
			}
			frame.dialog.open = host.open;
		},
	};
}
