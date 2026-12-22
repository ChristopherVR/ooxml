import {
	WORD_ART_STYLES,
	wordArtTransforms,
	renderWordArtSvg,
	wordArtCssShadow,
	wordArtPaintEquals,
	type DrawingColorTheme,
	type DrawingTextWarp,
	type WordArtStyle,
	type WordArtText,
} from 'ooxml-core/drawingml';
import { resolveWordArtTheme, wordArtGradientPaint } from 'ooxml-core/drawingml/word-art-edit';
import { defineDialog, type OfficeUiDialog } from '../dialog/dialog';
import { defineDialogFooter, type OfficeDialogFooterState } from '../dialog/dialog-footer';
import { bendWordArt } from '../word-art-envelope';
import { createWordArtGradientEditor } from './word-art-gradient-editor';
import { createWordArtHandles } from './word-art-handles';
import css from './word-art-picker.css?raw';
import { wordArtTransformLabel } from './word-art-translations';

let previewId = 0;
const PREVIEW_WIDTH = 344;
const PREVIEW_HEIGHT = 80;

export interface WordArtLabels {
	heading: string;
	text: string;
	placeholder: string;
	style: (index: number) => string;
	transform: string;
	preview: string;
	locale: string;
	confirm: string;
	cancel: string;
	close: string;
}

export function pickWordArt(
	host: HTMLElement | ShadowRoot,
	labels: WordArtLabels,
	initial?: WordArtText,
	/** The document's theme, for theme colours. */
	theme?: DrawingColorTheme,
): Promise<WordArtText | undefined> {
	const doc = host.ownerDocument;
	const registry = doc.defaultView?.customElements;
	defineDialog(registry);
	defineDialogFooter(registry);
	const dialog = doc.createElement('office-ui-dialog') as OfficeUiDialog;
	dialog.heading = labels.heading;
	dialog.closeLabel = labels.close;
	const style = doc.createElement('style');
	style.textContent = css;
	const body = doc.createElement('div');
	body.className = 'office-word-art';
	const lines = initial?.text.split('\n').length ?? 1;
	// Told apart by what they have, not their class: the document can be another window's.
	const input = doc.createElement(lines > 1 ? 'textarea' : 'input');
	if ('rows' in input) input.rows = Math.min(lines, 6);
	else input.type = 'text';
	input.setAttribute('aria-label', labels.text);
	input.value = initial?.text ?? labels.placeholder;
	/** As the field holds it, which can differ from the text given. */
	const shown = input.value;
	input.addEventListener('focus', () => input.select(), { once: true });
	const choices = doc.createElement('div');
	choices.className = 'office-word-art-choices';
	const transformLabel = doc.createElement('label');
	transformLabel.textContent = labels.transform;
	const transform = doc.createElement('select');
	const initialPreset = initial?.style.warp?.preset ?? 'textNoShape';
	for (const preset of new Set([...wordArtTransforms(), initialPreset])) {
		const option = doc.createElement('option');
		option.value = preset;
		option.textContent = wordArtTransformLabel(preset, labels.locale);
		transform.append(option);
	}
	transform.value = initialPreset;
	transformLabel.append(transform);
	const preview = doc.createElement('div');
	preview.className = 'office-word-art-preview';
	const id = `office-word-art-preview-${++previewId}`;
	const footer = doc.createElement('office-ui-dialog-footer') as HTMLElement & {
		state: OfficeDialogFooterState;
	};
	footer.slot = 'footer';
	// The drawing is replaced on every change; the handles over it stay, and keep the focus.
	const drawing = doc.createElement('div');
	drawing.className = 'office-word-art-preview-box';
	const art = doc.createElement('div');
	art.setAttribute('role', 'img');
	art.setAttribute('aria-label', labels.preview);
	drawing.append(art);
	preview.append(drawing);
	dialog.append(style, body, footer);

	return new Promise((resolve) => {
		const variants = [...WORD_ART_STYLES];
		let warp: DrawingTextWarp | undefined = initial?.style.warp;
		let edited: Pick<WordArtStyle, 'fill' | 'fillColor' | 'gradient'> | undefined;
		const gradient = createWordArtGradientEditor(doc, {
			locale: labels.locale,
			theme,
			onChange: (paint) => {
				edited = paint;
				sync();
			},
		});
		const handles = createWordArtHandles(doc, {
			locale: labels.locale,
			onPreview: (next) => {
				const current = value();
				if (current) paint({ ...current, style: { ...current.style, warp: next } });
			},
			onCommit: (next) => {
				warp = next;
				sync();
			},
		});
		drawing.append(handles.element);
		body.append(input, choices, gradient.element, transformLabel, preview);
		let selected = initial
			? variants.findIndex((item) => wordArtPaintEquals(item, initial.style))
			: 0;
		if (initial && selected < 0) selected = variants.push(initial.style) - 1;
		const value = (): WordArtText | undefined => {
			const typed = lines > 1 ? input.value : input.value.trim();
			const text = initial && input.value === shown ? initial.text : typed;
			const chosen = variants[selected];
			if (!chosen || !text.trim()) return undefined;
			const { warp: _previousWarp, ...rest } = chosen;
			const { fill: _fill, fillColor: _color, gradient: _gradient, ...effects } = rest;
			const paint = edited ? { ...effects, ...edited } : rest;
			const preset = transform.value;
			if (preset === 'textNoShape') return { text, style: paint };
			// Going back to the first transform brings back the adjustments it came with.
			if (warp?.preset !== preset)
				warp = initial?.style.warp?.preset === preset ? initial.style.warp : { preset, guides: [] };
			return { text, style: { ...paint, warp } };
		};
		const submit = () => {
			const current = value();
			if (!current) return;
			resolve(current);
			dialog.close();
		};
		const paint = (current: WordArtText | undefined) => {
			art.innerHTML = current
				? renderWordArtSvg({
						id,
						style: resolveWordArtTheme(current.style, theme),
						lines: current.text.split('\n'),
						width: PREVIEW_WIDTH,
						height: PREVIEW_HEIGHT,
						fontPx: 32,
						wrap: false,
					})
				: '';
			void bendWordArt(art);
		};
		const sync = () => {
			const current = value();
			paint(current);
			handles.update(current?.style.warp);
			for (const [index, choice] of Array.from(choices.querySelectorAll('button')).entries()) {
				choice.setAttribute('aria-pressed', String(index === selected));
				choice.tabIndex = index === selected ? 0 : -1;
			}
			footer.state = {
				actions: [
					{ id: 'cancel', label: labels.cancel },
					{
						id: 'confirm',
						label: labels.confirm,
						variant: 'primary',
						disabled: !input.value.trim(),
					},
				],
			};
		};
		/** A gallery style replaces the edited fill. */
		const restyle = () => {
			edited = undefined;
			const chosen = variants[selected];
			if (chosen) gradient.update(chosen);
			sync();
		};
		variants.forEach((variant, index) => {
			const button = doc.createElement('button');
			button.type = 'button';
			button.setAttribute('aria-label', labels.style(index + 1));
			button.textContent = 'Aa';
			const themed = resolveWordArtTheme(variant, theme);
			button.style.color = `#${themed.fill}`;
			const shown = wordArtGradientPaint(themed);
			if (shown) {
				button.style.backgroundImage = `linear-gradient(${shown.angle / 60000 + 90}deg, ${shown.stops.map((stop) => `#${stop.color} ${stop.offset * 100}%`).join(', ')})`;
				button.style.backgroundClip = 'text';
				button.style.webkitTextFillColor = 'transparent';
			}
			if (variant.outline) button.style.webkitTextStroke = `1px #${variant.outline}`;
			button.style.textShadow = wordArtCssShadow(variant, 0.7) ?? '';
			button.addEventListener('click', () => {
				selected = index;
				restyle();
			});
			choices.append(button);
		});
		input.addEventListener('input', sync);
		transform.addEventListener('change', sync);
		choices.addEventListener('keydown', (event) => {
			const columns =
				doc.defaultView?.getComputedStyle(choices).gridTemplateColumns.split(' ').length ?? 1;
			const delta = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns };
			const offset = Object.entries(delta).find(([key]) => key === event.key)?.[1];
			if (offset === undefined && event.key !== 'Home' && event.key !== 'End') return;
			event.preventDefault();
			selected =
				event.key === 'Home'
					? 0
					: event.key === 'End'
						? variants.length - 1
						: Math.max(0, Math.min(variants.length - 1, selected + (offset ?? 0)));
			restyle();
			choices.querySelectorAll('button')[selected]?.focus();
		});
		(input as HTMLElement).addEventListener('keydown', (event) => {
			if (event.key !== 'Enter' || event.isComposing) return;
			// Enter starts a line in the field of several.
			if (lines === 1 || event.ctrlKey || event.metaKey) {
				event.preventDefault();
				submit();
			}
		});
		footer.addEventListener('office-dialog-footer-request', (event) => {
			if ((event as CustomEvent<{ id: string }>).detail.id === 'confirm') submit();
			else dialog.close();
		});
		dialog.addEventListener('office-dialog-close', () => {
			resolve(undefined);
			queueMicrotask(() => dialog.remove());
		});
		restyle();
		host.append(dialog);
		dialog.show();
	});
}
