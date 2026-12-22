// Picture Format > Picture Look: the full Corrections, Color, Artistic Effects and Picture Effects
// menus in one dialog, each showing what the selected picture has now. Loaded on first use
// (lazy-dialog.ts) with its strings, which name every preset.
import {
	PICTURE_EFFECT_PRESETS,
	pictureEffectPresetOf,
	type PictureEffectSlot,
	type PictureLookEdit,
} from 'ooxml-core/docx/picture-look-edit';
import {
	NEUTRAL_SATURATION_PERCENT,
	NEUTRAL_TEMPERATURE_K,
	pictureRecolorOf,
	RECOLOR_KEYS,
	SATURATION_PERCENTS,
	SHARPEN_SOFTEN_PERCENTS,
	TEMPERATURES_K,
	type PictureLayerSettings,
} from 'ooxml-core/drawingml/picture-look';
import { dialogButton, fieldset, labelled } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { FormatDialog } from './font-dialog';
import {
	applyPictureLook,
	chosenPicture,
	hasForeignLayer,
	settingsOf,
	untouchedImage,
	type ChosenPicture,
	type PictureLookHost,
} from './picture-look';
import { createPicturePreview } from './picture-preview';
import { lookString, lookStrings, type LookStringKey } from './picture-look-strings';

export interface PictureLookDialogHost extends PictureLookHost {
	restoreFocus(): void;
}

type Text = (key: LookStringKey, values?: Readonly<Record<string, string | number>>) => string;
const isKey = (key: string): key is LookStringKey => Object.hasOwn(lookStrings, key);
const name = (t: Text, key: string): string => (isKey(key) ? t(key) : key);

const ARTISTIC = Object.keys(lookStrings).filter(
	(key) => key.startsWith('artistic') && key !== 'artistic',
);

/** The look settings drawn into the image, each as a list of values and the settings they make. */
const DRAWN = {
	sharpen: {
		title: 'sharpenSoften',
		values: SHARPEN_SOFTEN_PERCENTS.map(String),
		text: (t: Text, value: string) =>
			Number(value) === 0
				? t('sharpenNormal')
				: t(Number(value) < 0 ? 'soften' : 'sharpen', { amount: Math.abs(Number(value)) }),
		read: ({ sharpen = 0 }: PictureLayerSettings) => String(Math.round(sharpen * 100)),
		write: (value: string): PictureLayerSettings =>
			Number(value) ? { sharpen: Number(value) / 100 } : {},
	},
	saturation: {
		title: 'saturationTitle',
		values: SATURATION_PERCENTS.map(String),
		text: (t: Text, value: string) =>
			Number(value) === NEUTRAL_SATURATION_PERCENT
				? t('saturationNormal')
				: t('saturation', { amount: value }),
		read: ({ saturation = 1 }: PictureLayerSettings) => String(Math.round(saturation * 100)),
		write: (value: string): PictureLayerSettings =>
			Number(value) === NEUTRAL_SATURATION_PERCENT ? {} : { saturation: Number(value) / 100 },
	},
	temperature: {
		title: 'toneTitle',
		values: TEMPERATURES_K.map(String),
		text: (t: Text, value: string) =>
			Number(value) === NEUTRAL_TEMPERATURE_K ? t('toneNormal') : t('tone', { kelvin: value }),
		read: ({ temperature = NEUTRAL_TEMPERATURE_K }: PictureLayerSettings) => String(temperature),
		write: (value: string): PictureLayerSettings =>
			Number(value) === NEUTRAL_TEMPERATURE_K ? {} : { temperature: Number(value) },
	},
	artistic: {
		title: 'artistic',
		values: ['none', ...ARTISTIC],
		text: name,
		read: ({ artistic }: PictureLayerSettings) => artistic?.name ?? 'none',
		write: (value: string): PictureLayerSettings =>
			value === 'none' ? {} : { artistic: { name: value } },
	},
} as const;
type DrawnKey = keyof typeof DRAWN;
const DRAWN_KEYS = Object.keys(DRAWN) as DrawnKey[];
const SLOTS = Object.keys(PICTURE_EFFECT_PRESETS) as PictureEffectSlot[];

function recolorText(t: Text, key: string): string {
	const accent = /^accent(\d)(Dark|Light)$/.exec(key);
	if (accent)
		return t(accent[2] === 'Dark' ? 'recolorAccentDark' : 'recolorAccentLight', { n: accent[1]! });
	const tone = /^blackWhite(\d*)$/.exec(key);
	return tone ? t('recolorBlackWhite', { amount: tone[1] || 50 }) : name(t, key);
}

function presetText(t: Text, slot: PictureEffectSlot, key: string): string {
	if (key === 'none') return t('none');
	if (slot === 'glow') {
		const [size = '', accent = ''] = key.split(' ');
		return t('glowVariation', { size, accent: accent.replace('accent', '') });
	}
	if (slot === 'softEdge') return t('softEdgePoints', { size: key });
	return name(t, slot === 'bevel' ? `bevel_${key}` : slot === 'rotation' ? `camera_${key}` : key);
}

export function createPictureLookDialog(host: PictureLookDialogHost): FormatDialog {
	const element = createDialogShell(
		lookStrings.title[0],
		'dve-format-dialog dve-picture-look-dialog',
	);
	const t: Text = (key, values) => lookString(host.locale(), key, values);
	const preview = createPicturePreview(host);
	let chosen: ChosenPicture | undefined;
	let settings: PictureLayerSettings = {};
	let busy = false;
	let selects = new Map<string, HTMLSelectElement>();
	/** The value each menu had when the dialog opened; '' is a look that is in no menu. */
	let opened = new Map<string, string>();
	const status = document.createElement('p');
	status.className = 'dve-dialog-note';
	status.setAttribute('role', 'status');
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);

	const menu = (
		key: string,
		title: string,
		values: readonly string[],
		text: (value: string) => string,
		current: string | undefined,
	) => {
		const select = document.createElement('select');
		const known = current !== undefined && values.includes(current);
		if (!known) select.append(new Option(t('custom'), ''));
		for (const value of values) select.append(new Option(text(value), value));
		select.value = known ? current : '';
		select.dataset.pictureLook = key;
		selects.set(key, select);
		opened.set(key, select.value);
		return labelled(title, select);
	};
	const build = (picture: ChosenPicture) => {
		selects = new Map();
		opened = new Map();
		const { image } = picture;
		settings = settingsOf(image);
		const drawable = Boolean(untouchedImage(host, picture));
		const drawn = DRAWN_KEYS.map((key) => {
			const { title, values, text, read } = DRAWN[key];
			const field = menu(key, t(title), values, (value) => text(t, value), read(settings));
			selects.get(key)!.disabled = !drawable;
			return field;
		});
		const recolor = menu(
			'recolor',
			t('recolorTitle'),
			RECOLOR_KEYS,
			(value) => recolorText(t, value),
			pictureRecolorOf(image.pictureFill?.effects ?? []),
		);
		const effects = SLOTS.map((slot) =>
			menu(
				slot,
				t(slot),
				['none', ...PICTURE_EFFECT_PRESETS[slot]],
				(value) => presetText(t, slot, value),
				pictureEffectPresetOf(image, slot),
			),
		);
		status.textContent = t(
			drawable ? 'drawnIn' : hasForeignLayer(image) ? 'wordLayer' : 'rasterOnly',
		);
		return [
			fieldset(t('adjust'), ...drawn, recolor),
			fieldset(t('effects'), ...effects),
			status,
			dialogActions(cancel, ok),
		];
	};
	/** What the user picked: the menus whose value is not the one they opened with. */
	const change = () => {
		const picked = (key: string) => {
			const value = selects.get(key)?.value ?? '';
			return value && value !== opened.get(key) ? value : undefined;
		};
		const edits: PictureLookEdit[] = [];
		const recolor = picked('recolor');
		if (recolor) edits.push({ key: 'recolor', value: recolor as (typeof RECOLOR_KEYS)[number] });
		for (const slot of SLOTS) {
			const value = picked(slot);
			if (value) edits.push({ key: 'effectPreset', slot, value });
		}
		const looks = DRAWN_KEYS.filter((key) => picked(key));
		if (!looks.length) return { edits };
		const next = { ...settings };
		for (const key of looks) {
			delete next[key];
			Object.assign(next, DRAWN[key].write(picked(key)!));
		}
		return { edits, settings: next };
	};
	const hide = () => {
		preview.end();
		chosen = undefined;
		busy = false;
		setDialogOpen(element, false);
		element.replaceChildren();
		host.restoreFocus();
	};
	const submit = async () => {
		if (!chosen || busy) return;
		const picture = chosen;
		const next = change();
		if (!next.edits.length && !next.settings) return hide();
		preview.clear();
		busy = true;
		ok.disabled = true;
		if (next.settings) status.textContent = t('processing');
		let message: string | undefined;
		try {
			const outcome = await applyPictureLook(host, picture, next);
			if (outcome === 'changed') message = t('changed');
		} catch {
			message = t('failed');
		}
		// Closed meanwhile, and perhaps opened again for another picture.
		if (chosen !== picture) return;
		if (message === undefined) return hide();
		busy = false;
		status.textContent = message;
		ok.disabled = message === t('changed');
	};
	element.addEventListener('change', () => {
		if (!chosen || busy) return;
		const next = change();
		if (next.edits.length || next.settings) preview.show(next, chosen);
		else preview.clear();
	});
	cancel.addEventListener('click', hide);
	ok.addEventListener('click', () => void submit());
	onDialogDismiss(element, hide);
	return {
		element,
		close() {
			if (isDialogOpen(element)) hide();
		},
		setLocale() {},
		get isOpen() {
			return isDialogOpen(element);
		},
		open() {
			chosen = chosenPicture(host);
			if (!chosen || !chosen.view.editable) return;
			element.replaceChildren(...build(chosen));
			localizeDialog(element, host.locale());
			(element as unknown as { heading: string }).heading = t('title');
			ok.disabled = false;
			setDialogOpen(element, true);
			element.querySelector<HTMLSelectElement>('select:not(:disabled)')?.focus();
		},
	};
}
