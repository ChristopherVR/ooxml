/**
 * The body of `pptx-ui-pdf-export-dialog`: the Range radios (All, Current slide, Slides from-to),
 * "Include hidden slides" and the range error, in the dialog's light DOM so its focus trap sees
 * the controls. Built from the shared `pptx-ui-radio` and `pptx-ui-checkbox`.
 */
import type {
	PdfExportChoice,
	PdfExportRange,
	PdfExportCustomShow,
	PdfExportSources,
} from '../render/pdf-export-range';
import { parsePdfSlideNumber } from '../render/pdf-export-range';

type Checkable = HTMLElement & { checked: boolean; disabled: boolean; value: string; name: string };

const STYLE = `
.pptx-pdf-export { display: grid; gap: var(--office-space-3, 12px); min-width: 280px; font: var(--office-font-size, 14px)/1.4 var(--office-font, inherit); color: var(--office-foreground, inherit); }
.pptx-pdf-export fieldset { margin: 0; padding: 0; border: 0; display: grid; gap: var(--office-space-2, 8px); }
.pptx-pdf-export legend { padding: 0; margin-bottom: var(--office-space-2, 8px); font-weight: 600; }
.pptx-pdf-export label { display: inline-flex; align-items: center; gap: var(--office-space-2, 8px); cursor: pointer; }
.pptx-pdf-export .pptx-pdf-export-slides { display: flex; flex-wrap: wrap; align-items: center; gap: var(--office-space-2, 8px); }
.pptx-pdf-export input { box-sizing: border-box; width: 5em; min-height: 28px; padding: 2px 6px; border: var(--office-border-width, 1px) solid var(--office-border, #8a8886); border-radius: var(--office-radius, 4px); background: var(--office-background, Field); color: var(--office-foreground, FieldText); font: inherit; }
.pptx-pdf-export input:focus-visible { outline: var(--office-focus-width, 2px) solid var(--office-ring, Highlight); outline-offset: 1px; }
.pptx-pdf-export input:disabled { opacity: .5; }
.pptx-pdf-export pptx-ui-select { max-width: 16em; }
.pptx-pdf-export .pptx-pdf-export-selection { display: flex; flex-wrap: wrap; gap: var(--office-space-1, 4px) var(--office-space-3, 12px); max-height: 8em; overflow: auto; padding-inline-start: var(--office-space-4, 24px); }
.pptx-pdf-export .pptx-pdf-export-selection[hidden] { display: none; }
.pptx-pdf-export .pptx-pdf-export-error { margin: 0; color: var(--office-destructive, #a4262c); }
.pptx-pdf-export .pptx-pdf-export-error:empty { display: none; }
`;

export interface PdfExportDialogText {
	range: string;
	all: string;
	current: string;
	customShow: string;
	selection: string;
	publish: string;
	handouts: string;
	notes: string;
	outline: string;
	properties: string;
	tagged: string;
	minimumSize: string;
	slides: string;
	from: string;
	to: string;
	includeHidden: string;
}

export interface PdfExportDialogBody {
	element: HTMLElement;
	/** Show `choice` in the controls. */
	set(choice: PdfExportChoice, slideCount: number, sources: PdfExportSources): void;
	/** The choice the controls show. */
	read(): PdfExportChoice;
	setCustomShows(shows: readonly PdfExportCustomShow[]): void;
	label(text: PdfExportDialogText): void;
	error(message: string): void;
}

/** Forward a click on the label text to its control (labels are not form-associated everywhere). */
function forwardLabel(label: HTMLElement, control: HTMLElement): void {
	label.addEventListener('click', (event) => {
		if (event.target === label || (event.target as Node).nodeType === 3) {
			event.preventDefault();
			control.click();
		}
	});
}

export function createPdfExportDialogBody(
	doc: Document,
	onChange: () => void,
	onSubmit: () => void,
): PdfExportDialogBody {
	const element = doc.createElement('div');
	element.className = 'pptx-pdf-export';
	element.dataset.testid = 'pptx-pdf-export-dialog-body';
	const style = doc.createElement('style');
	style.textContent = STYLE;
	const fieldset = doc.createElement('fieldset');
	const legend = doc.createElement('legend');
	fieldset.append(legend);
	const radios = new Map<PdfExportRange, { radio: Checkable; text: Text; row: HTMLElement }>();
	for (const range of ['all', 'current', 'selection', 'customShow', 'slides'] as const) {
		const row = doc.createElement('div');
		const label = doc.createElement('label');
		const radio = doc.createElement('pptx-ui-radio') as Checkable;
		radio.name = 'pptx-pdf-export-range';
		radio.value = range;
		radio.dataset.testid = `pptx-pdf-export-range-${range}`;
		const text = doc.createTextNode('');
		label.append(radio, text);
		forwardLabel(label, radio);
		row.append(label);
		radio.addEventListener('change', () => sync());
		fieldset.append(row);
		radios.set(range, { radio, text, row });
	}
	const number = (testId: string): HTMLInputElement => {
		const input = doc.createElement('input');
		input.type = 'text';
		input.inputMode = 'numeric';
		input.dataset.testid = testId;
		input.addEventListener('input', () => onChange());
		input.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') {
				event.preventDefault();
				onSubmit();
			}
		});
		return input;
	};
	const from = number('pptx-pdf-export-from');
	const to = number('pptx-pdf-export-to');
	const fromLabel = doc.createElement('label');
	const fromText = doc.createTextNode('');
	fromLabel.append(fromText, from);
	const toLabel = doc.createElement('label');
	const toText = doc.createTextNode('');
	toLabel.append(toText, to);
	const slidesRow = radios.get('slides')!.row;
	slidesRow.className = 'pptx-pdf-export-slides';
	slidesRow.append(fromLabel, toLabel);
	const showRow = radios.get('customShow')!.row;
	const showSelect = doc.createElement('pptx-ui-select');
	showSelect.dataset.testid = 'pptx-pdf-export-custom-show';
	showSelect.addEventListener('change', onChange);
	showRow.append(showSelect);
	// The selected slides, one shared checkbox per slide (a native multiple select is OS-drawn, #342).
	const selected = doc.createElement('div');
	selected.className = 'pptx-pdf-export-selection';
	selected.setAttribute('role', 'group');
	selected.dataset.testid = 'pptx-pdf-export-selection';
	let slideBoxes: Checkable[] = [];
	radios.get('selection')!.row.append(selected);

	const publish = doc.createElement('label');
	const publishLabel = doc.createTextNode('');
	const layout = doc.createElement('pptx-ui-select');
	layout.dataset.testid = 'pptx-pdf-export-publish';
	const layouts = ['slides', 'notes', 'outline', 1, 2, 3, 4, 6, 9] as const;
	const layoutOptions = layouts.map((kind) => {
		const option = doc.createElement('option');
		option.value = String(kind);
		layout.append(option);
		return option;
	});
	layout.addEventListener('change', onChange);
	publish.append(publishLabel, layout);
	function checkbox() {
		const label = doc.createElement('label');
		const box = doc.createElement('pptx-ui-checkbox') as Checkable;
		const caption = doc.createTextNode('');
		box.addEventListener('change', onChange);
		label.append(box, caption);
		forwardLabel(label, box);
		return {
			label,
			box,
			name(value: string) {
				caption.textContent = value;
				box.setAttribute('aria-label', value);
			},
		};
	}
	const archive = checkbox();
	archive.name('PDF/A-2u');
	const properties = checkbox();
	const tagged = checkbox();
	const minimum = checkbox();
	minimum.box.dataset.testid = 'pptx-pdf-export-minimum-size';
	const hiddenLabel = doc.createElement('label');
	const hidden = doc.createElement('pptx-ui-checkbox') as Checkable;
	hidden.dataset.testid = 'pptx-pdf-export-include-hidden';
	const hiddenText = doc.createTextNode('');
	hiddenLabel.append(hidden, hiddenText);
	forwardLabel(hiddenLabel, hidden);
	hidden.addEventListener('change', () => onChange());
	const errorLine = doc.createElement('p');
	errorLine.className = 'pptx-pdf-export-error';
	errorLine.setAttribute('role', 'alert');
	errorLine.dataset.testid = 'pptx-pdf-export-error';
	element.append(
		style,
		fieldset,
		hiddenLabel,
		publish,
		properties.label,
		tagged.label,
		archive.label,
		minimum.label,
		errorLine,
	);

	const range = (): PdfExportRange =>
		[...radios].find(([, entry]) => entry.radio.checked)?.[0] ?? 'all';
	function sync(): void {
		const slides = range() === 'slides';
		from.disabled = !slides;
		to.disabled = !slides;
		const custom = range() === 'customShow';
		showSelect.disabled = !custom;
		selected.hidden = range() !== 'selection';
		for (const box of slideBoxes) box.disabled = selected.hidden;
		hidden.disabled = custom || range() === 'current';
		onChange();
	}

	return {
		element,
		set(choice, slideCount, input) {
			const chosen = new Set(input.selected);
			slideBoxes = Array.from({ length: slideCount }, (_, i) => {
				const label = doc.createElement('label');
				const box = doc.createElement('pptx-ui-checkbox') as Checkable;
				box.checked = chosen.has(i);
				box.setAttribute('aria-label', String(i + 1));
				box.addEventListener('change', onChange);
				label.append(box, doc.createTextNode(String(i + 1)));
				forwardLabel(label, box);
				return box;
			});
			selected.replaceChildren(...slideBoxes.map((box) => box.parentElement!));
			radios.get('selection')!.radio.disabled = !slideCount;
			layout.selectedIndex = 0;
			for (const item of [archive, properties, tagged, minimum]) item.box.checked = false;
			for (const [id, entry] of radios) entry.radio.checked = id === choice.range;
			from.value = String(choice.from);
			to.value = String(choice.to);
			from.title = to.title = `1-${slideCount}`;
			hidden.checked = choice.includeHiddenSlides;
			sync();
		},
		read() {
			const kind = layouts[layout.selectedIndex] ?? 'slides';
			const selectedRange = range();
			return {
				range: selectedRange,
				...(selectedRange === 'selection' && {
					indexes: slideBoxes.flatMap((box, index) => (box.checked ? [index] : [])),
				}),
				...((kind !== 'slides' ||
					archive.box.checked ||
					properties.box.checked ||
					tagged.box.checked) && {
					publication: {
						...(kind === 'outline'
							? { outline: true }
							: { layout: typeof kind === 'number' ? { handouts: kind } : kind }),
						...(archive.box.checked && { pdfA: true }),
						...(properties.box.checked && { includeProperties: true }),
						...(tagged.box.checked && { tagged: true }),
					},
				}),
				...(minimum.box.checked && { optimizeFor: 'minimumSize' as const }),
				from: parsePdfSlideNumber(from.value),
				to: parsePdfSlideNumber(to.value),
				includeHiddenSlides: hidden.checked,
				...(range() === 'customShow' ? { customShowId: showSelect.value } : {}),
			};
		},
		setCustomShows(shows) {
			const previous = showSelect.value;
			const options = doc.createDocumentFragment();
			for (const { id, name } of shows) {
				const option = doc.createElement('option');
				option.value = id;
				option.textContent = name;
				options.append(option);
			}
			showSelect.replaceChildren(options);
			showSelect.value = shows.some((show) => show.id === previous)
				? previous
				: (shows[0]?.id ?? '');
			showRow.hidden = shows.length === 0;
			if (showRow.hidden && range() === 'customShow') radios.get('all')!.radio.checked = true;
			sync();
		},
		label(text) {
			legend.textContent = text.range;
			radios.get('all')!.text.textContent = text.all;
			radios.get('current')!.text.textContent = text.current;
			radios.get('customShow')!.text.textContent = text.customShow;
			showSelect.setAttribute('aria-label', text.customShow);
			radios.get('selection')!.text.textContent = text.selection;
			selected.setAttribute('aria-label', text.selection);
			publishLabel.textContent = text.publish;
			properties.name(text.properties);
			tagged.name(text.tagged);
			minimum.name(text.minimumSize);
			for (const [i, kind] of layouts.entries())
				layoutOptions.at(i)!.textContent =
					typeof kind === 'number' ? `${text.handouts} (${kind})` : text[kind];
			radios.get('slides')!.text.textContent = text.slides;
			for (const [id, entry] of radios)
				entry.radio.setAttribute('aria-label', text[id === 'slides' ? 'slides' : id]);
			fromText.textContent = text.from;
			toText.textContent = text.to;
			from.setAttribute('aria-label', `${text.slides} ${text.from}`);
			to.setAttribute('aria-label', `${text.slides} ${text.to}`);
			hiddenText.textContent = text.includeHidden;
			hidden.setAttribute('aria-label', text.includeHidden);
		},
		error(message) {
			errorLine.textContent = message;
		},
	};
}
