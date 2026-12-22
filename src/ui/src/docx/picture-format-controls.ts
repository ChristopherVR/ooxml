import type { PictureFormatEdit } from 'ooxml-core/docx';
import { PICTURE_STYLES } from 'ooxml-core/drawingml';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { menuGallery } from './ribbon-gallery-menu';
import { colorSplit, group, menuSelect, spinner, stack, tool } from './ribbon-parts';
import { translate, type EditorLocale } from './localization';
import { VML_EDIT_REASON } from './picture-format-commands';
import { lineWeights, transparencies } from './locales/picture';

const action = (edit: PictureFormatEdit) => ({ type: 'picture', key: 'format', edit }) as const;
const menu = { inline: true, momentary: true };
const gallery = { ...menu, preview: true };
const levels = [-40, -20, 0, 20, 40];
const corrections = levels.flatMap((b) =>
	levels.map((c) => ({ brightness: b / 100, contrast: c / 100 })),
);
const percent = (value: number) => `${value > 0 ? '+' : ''}${Math.round(value * 100)}%`;

function drawingML(control: HTMLElement): HTMLElement {
	control.dataset.pictureFormat = '';
	return control;
}

export function pictureFormatGroups(): HTMLElement[] {
	const correct = menuGallery(
		'Corrections',
		'corrections',
		'list',
		corrections.map((_, i) => [String(i), '']),
		(value) => action({ key: 'corrections', ...corrections[Number(value)]! }),
		gallery,
	);
	correct.querySelector('select')!.dataset.corrections = '';
	const adjust = group(
		'Adjust',
		tool(
			'Remove Background',
			'picture',
			{ type: 'picture', key: 'removeBackground' },
			{ large: true },
		),
		stack(
			correct,
			menuGallery(
				'Color',
				'shading',
				'list',
				[
					['original', 'Original Color'],
					['grayscale', 'Grayscale'],
					['blackWhite', 'Black and White'],
					['sepia', 'Sepia'],
					['washout', 'Washout'],
				],
				(value) =>
					action({
						key: 'color',
						value: value as Extract<PictureFormatEdit, { key: 'color' }>['value'],
					}),
				gallery,
			),
			menuGallery(
				'Transparency',
				'transparency',
				'list',
				transparencies.map((n) => [String(n), `${n}%`]),
				(value) => action({ key: 'transparency', value: Number(value) / 100 }),
				gallery,
			),
		),
		stack(
			menuSelect(
				'Change Picture',
				'picture',
				[
					['file', 'From a File…'],
					['clipboard', 'From Clipboard'],
				],
				(value) => ({
					type: 'picture',
					key: 'changePicture',
					value: value as 'file' | 'clipboard',
				}),
				menu,
			),
			tool(
				'Compress Pictures',
				'picture',
				{ type: 'picture', key: 'compress' },
				{
					inline: true,
				},
			),
			tool('Picture Look…', 'formatPicture', { type: 'picture', key: 'look' }, { inline: true }),
		),
		stack(
			tool('Reset Picture', 'resetPicture', action({ key: 'reset' }), { inline: true }),
			tool(
				'Reset Picture & Size',
				'resetPicture',
				{ type: 'picture', key: 'resetSize' },
				{ inline: true },
			),
		),
	);
	const styles = group(
		'Picture Styles',
		menuGallery(
			'Picture Styles',
			'picture',
			'pictureStyle',
			PICTURE_STYLES.map((spec) => [spec.key, spec.label]),
			(value) => action({ key: 'style', value }),
			{ momentary: true, preview: true },
		),
		stack(
			colorSplit(
				'Picture Border',
				'borders',
				[],
				(value) => action({ key: 'border', value: value === 'none' ? '' : value }),
				'#2f528f',
				{ noneLabel: 'No Outline' },
			),
			menuSelect(
				'Picture border weight',
				'lineSpacing',
				lineWeights.map((n) => [String(n), `${n} pt`]),
				(value) => action({ key: 'weight', value: Number(value) }),
				{ ...menu, caption: 'Weight' },
			),
			menuGallery(
				'Picture Effects',
				'shapes',
				'list',
				[
					['none', 'No Effects'],
					['shadow', 'Drop Shadow'],
					['inner', 'Inner Shadow'],
					['glow', 'Glow'],
					['softEdge', 'Soft Edges'],
					['reflection', 'Reflection'],
				],
				(value) =>
					action({
						key: 'effect',
						value: value as Extract<PictureFormatEdit, { key: 'effect' }>['value'],
					}),
				gallery,
			),
		),
	);
	const label = document.createElement('span');
	label.textContent = 'Picture Border';
	styles.querySelector('button.ribbon-color')!.append(label);
	return [drawingML(adjust), drawingML(styles)];
}

export function pictureSizeControls(): HTMLElement {
	const size = (key: 'height' | 'width', label: string, caption: string) => {
		const wrapper = spinner(label, (value) => action({ key, value }), {
			min: 0.01,
			max: 22,
			step: 0.01,
			caption,
		});
		wrapper.querySelector('input')!.dataset.pictureSize = key;
		return wrapper;
	};
	return drawingML(
		stack(
			size('height', 'Picture height (inches)', 'Height'),
			size('width', 'Picture width (inches)', 'Width'),
		),
	);
}

export function syncPictureControls(
	panel: HTMLElement,
	node: ProseMirrorNode | null,
	locale: EditorLocale,
): void {
	const legacy = node?.attrs.vmlFloat || node?.attrs.vmlPicture || node?.attrs.signatureLine;
	for (const group of panel.querySelectorAll<HTMLElement>('[data-picture-format]')) {
		for (const control of group.querySelectorAll<
			HTMLInputElement | HTMLSelectElement | HTMLButtonElement
		>('button,select,input')) {
			if (legacy) {
				const reason = translate(locale, VML_EDIT_REASON);
				control.disabled = true;
				control.setAttribute('aria-description', reason);
				control.title = reason;
			} else if (control.hasAttribute('aria-description')) {
				control.removeAttribute('aria-description');
				control.title = control.getAttribute('aria-label') ?? '';
			}
		}
	}
	if (!node) return;
	for (const input of panel.querySelectorAll<HTMLInputElement>('input[data-picture-size]')) {
		if (input.matches(':focus')) continue;
		const px = Number(node.attrs[input.dataset.pictureSize === 'height' ? 'heightPx' : 'widthPx']);
		input.value = String(+(px / 96).toFixed(2));
	}
	const select = panel.querySelector<HTMLSelectElement>('[data-corrections]');
	if (select && select.dataset.corrections !== locale) {
		select.dataset.corrections = locale;
		const b = translate(locale, 'Brightness'),
			c = translate(locale, 'Contrast');
		corrections.forEach(({ brightness, contrast }, index) => {
			select.options[index]!.textContent = `${b} ${percent(brightness)}, ${c} ${percent(contrast)}`;
		});
	}
}
