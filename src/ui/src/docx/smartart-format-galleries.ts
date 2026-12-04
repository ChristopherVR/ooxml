// The SmartArt Styles and Change Colors galleries of the SmartArt Design tab: their items (Office's
// built-in catalogue, drawn as tiles) and what a pick applies. Part of the SmartArt UI
// (`smartart-kit.ts`); the tab makes the empty galleries (`smartart-design-ribbon.ts`) and fills
// them through this module once a diagram is selected.
import { findDiagramNativeColor, findDiagramNativeStyle } from 'ooxml-core/diagram/ui';
import { smartArtColorsGalleryState, smartArtStylesGalleryState } from '../smartart/galleries';
import type { OfficeUiGallery } from '../ribbon/gallery';
import { emit } from './events';
import { normalizeEditorLocale, translate, type LocalizationKey } from './localization';

// The built-in definitions are in the separate `diagram/builtin` entry, loaded once the galleries
// are enabled (a SmartArt is selected), so a pick normally applies at once (a pick during the
// load waits for it). Building the ribbon never loads them.
type Builtin = typeof import('ooxml-core/diagram/builtin');
let loaded: Builtin | undefined;
let loading: Promise<Builtin> | undefined;
const builtin = (): Promise<Builtin> =>
	(loading ??= import('ooxml-core/diagram/builtin').then((module) => (loaded = module)));

/** Applies the colour or style `itemId` picked in `gallery` to the selected diagram. */
export function pickSmartArtFormat(
	gallery: HTMLElement,
	kind: 'colors' | 'style',
	itemId: string,
): void {
	const entry = kind === 'colors' ? findDiagramNativeColor(itemId) : findDiagramNativeStyle(itemId);
	if (!entry) return;
	const apply = ({ builtinSmartArtFormatChange }: Builtin) =>
		emit(gallery, 'ribbon-action', {
			type: 'smartArtFormat',
			change: builtinSmartArtFormatChange(kind, entry.uniqueId),
		});
	if (loaded) apply(loaded);
	else void builtin().then(apply);
}

export function syncSmartArtFormatGalleries(
	root: HTMLElement,
	disabled?: boolean,
	colorsId?: string,
	styleId?: string,
): void {
	if (disabled === false && !loaded) void builtin().catch(() => undefined);
	const locale = normalizeEditorLocale(root.dataset.editorLocale);
	const t = (key: string) => translate(locale, key as LocalizationKey);
	for (const gallery of root.querySelectorAll<OfficeUiGallery>('[data-smartart-format]')) {
		const state =
			gallery.dataset.smartartFormat === 'colors'
				? smartArtColorsGalleryState({}, colorsId, t)
				: smartArtStylesGalleryState(undefined, styleId, t);
		gallery.state = {
			...state,
			moreLabel: state.label,
			disabled: disabled ?? gallery.state?.disabled ?? false,
		};
	}
}
