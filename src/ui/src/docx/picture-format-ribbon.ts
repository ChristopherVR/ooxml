// The Picture Format tab: Word's contextual tab for a selected picture (Arrange > Wrap Text and
// Size > Crop). It appears while a picture is selected and reads the wrapping back from it.
import type { EditorState } from 'prosemirror-state';
import { group, menuSelect, stack, tool } from './ribbon-parts';
import { isTabHidden, panelOf, selectTab, setTabHidden } from './ribbon-tab-api';
import {
	pictureWrapOf,
	selectedPicturePos,
	VML_CROP_REASON,
	VML_EDIT_REASON,
} from './picture-format-commands';
import { translate, type EditorLocale } from './localization';
import { buildArrangeGroup } from './arrange-ribbon';
import { aspectRatioLabels } from './locales/picture';
import {
	pictureFormatGroups,
	pictureSizeControls,
	syncPictureControls,
} from './picture-format-controls';

/** Word's Crop > Aspect Ratio choices, square, portrait then landscape. */
const ASPECT_RATIOS = Object.keys(aspectRatioLabels);

export function buildPictureFormatPanel(panel: HTMLElement): void {
	const graphicsFill = tool(
		'Graphics Fill',
		'formatPicture',
		{ type: 'picture', key: 'graphicsFill' },
		{ large: true },
	);
	graphicsFill.dataset.graphicsFill = '';
	const crop = tool('Crop', 'crop', { type: 'picture', key: 'crop' }, { large: true });
	crop.dataset.pictureCrop = '';
	const cropToShape = tool(
		'Crop to Shape',
		'cropShape',
		{ type: 'picture', key: 'cropToShape' },
		{ inline: true },
	);
	cropToShape.dataset.pictureCrop = 'shape';
	const aspect = menuSelect(
		'Aspect Ratio',
		'aspectRatio',
		ASPECT_RATIOS.map((ratio) => [ratio, ratio]),
		(value) => ({ type: 'picture', key: 'aspectRatio', value }),
		{ inline: true, momentary: true },
	);
	aspect.querySelector('select')!.dataset.pictureCrop = '';
	panel.append(
		...pictureFormatGroups(),
		group('Graphics Styles', graphicsFill),
		buildArrangeGroup('picture'),
		group(
			'Size',
			crop,
			stack(
				cropToShape,
				aspect,
				tool(
					'Format picture',
					'formatPicture',
					{ type: 'formatPicture' },
					{ inline: true, caption: 'Format', name: 'ribbon.name.formatPicture' },
				),
			),
			pictureSizeControls(),
		),
	);
}

/** Shows the tab while a picture is selected (switching to it on entry) and fills its controls. */
export function syncPictureFormat(
	toolbar: HTMLElement,
	state: EditorState,
	editable: boolean,
	locale: EditorLocale = 'en',
): void {
	const panel = panelOf(toolbar, 'picture-format');
	if (!panel) return;
	const pos = selectedPicturePos(state);
	const entering = isTabHidden(panel) && pos !== undefined;
	setTabHidden(toolbar, 'picture-format', 'contextual', pos === undefined);
	if (entering) selectTab(toolbar, 'picture-format');
	for (const control of panel.querySelectorAll<
		HTMLButtonElement | HTMLSelectElement | HTMLInputElement
	>('button, select, input'))
		control.disabled = !editable || pos === undefined;
	const node = pos === undefined ? null : state.doc.nodeAt(pos);
	syncPictureControls(panel, node, locale);
	for (const crop of panel.querySelectorAll<HTMLButtonElement | HTMLSelectElement>(
		'[data-picture-crop]',
	)) {
		if (node?.attrs.vmlPicture ? crop.dataset.pictureCrop === 'shape' : node?.attrs.vmlFloat) {
			const reason = translate(locale, node?.attrs.vmlPicture ? VML_EDIT_REASON : VML_CROP_REASON);
			crop.disabled = true;
			crop.title = reason;
			crop.setAttribute('aria-description', reason);
		} else {
			crop.title = crop.getAttribute('aria-label') ?? '';
			crop.removeAttribute('aria-description');
		}
	}
	const wrap = panel.querySelector<HTMLSelectElement>(
		'[data-localearialabel="Wrap text"], [aria-label="Wrap text"]',
	);
	if (node && wrap) wrap.value = pictureWrapOf(node);
	const graphics = panel.querySelector<HTMLButtonElement>('[data-graphics-fill]');
	if (graphics) {
		graphics.hidden = !node?.attrs.svgPartName;
		if (graphics.parentElement) graphics.parentElement.hidden = graphics.hidden;
		graphics.disabled = !editable || !node?.attrs.svgPartName;
	}
}
