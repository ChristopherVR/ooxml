/**
 * The colour picker the ribbon's colour galleries share (Table Design > Shading and Pen Color):
 * the deck's Theme Colors (each base colour over its five lighter and darker steps), Office's
 * Standard Colors, the viewer's Recent Colors, and the More Colors and Eyedropper commands under
 * them. A gallery builds its sections and footer here and resolves a pick with
 * {@link resolveColourGalleryPick}, so the two galleries cannot drift apart.
 *
 * @module render/ribbon-galleries/gallery-colour-sections
 */
import type { PptxThemeColorRef } from 'ooxml-core/pptx';

import { OFFICE_COLOR_SWATCHES } from '../color-swatches';
import {
	buildThemeColorSwatchGrid,
	THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS,
	THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS,
	type ThemeColorSwatch,
	type ThemeColorSwatchColumn,
} from '../theme-color-swatches';
import type {
	RibbonGalleryAction,
	RibbonGalleryContext,
	RibbonGalleryItem,
	RibbonGallerySection,
} from './gallery-types';

const TILE = 16;
const HEX = /^#[0-9a-f]{6}$/iu;

/** Footer ids of the commands that ask for a colour (the pick's `action` carries it). */
export const MORE_COLORS_ID = 'moreColors';
export const EYEDROPPER_ID = 'eyedropper';

/** What the selection carries now, for the applied mark. */
export interface ColourGalleryCurrent {
	hex?: string | undefined;
	ref?: PptxThemeColorRef | undefined;
}

/** A resolved pick: the colour and, for a Theme Colors swatch, its scheme reference. */
export interface ColourGalleryPick {
	hex: string;
	ref?: PptxThemeColorRef;
}

interface ThemeEntry {
	id: string;
	swatch: ThemeColorSwatch;
}

/** A filled square; the colour is checked against `#rrggbb`, never user text. */
function colourTile(hex: string): string {
	const fill = HEX.test(hex) ? hex : '#000000';
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${TILE}" height="${TILE}" viewBox="0 0 16 16" role="img" aria-hidden="true"><rect x="0.5" y="0.5" width="15" height="15" fill="${fill}" stroke="currentColor" stroke-opacity="0.35"/></svg>`;
}

/** The columns the grid can draw whole (a base colour and its five steps). */
function themeColumns(ctx: RibbonGalleryContext): ThemeColorSwatchColumn[] {
	return buildThemeColorSwatchGrid(ctx.themeColorMap).filter(
		(column) =>
			column.variants.length === 5 &&
			column.variants.every((swatch: ThemeColorSwatch) => swatch.variant),
	);
}

/** Row by row, as PowerPoint lays the grid out: the base colours, then each step. */
function themeEntries(columns: readonly ThemeColorSwatchColumn[]): ThemeEntry[] {
	const entries: ThemeEntry[] = columns.map((column) => ({
		id: `theme-${column.scheme}`,
		swatch: column.base,
	}));
	for (let step = 0; step < 5; step++) {
		for (const column of columns) {
			const swatch = column.variants[step];
			if (swatch?.variant) {
				entries.push({
					id: `theme-${column.scheme}-${swatch.variant.kind}-${swatch.variant.percent}`,
					swatch,
				});
			}
		}
	}
	return entries;
}

function themeItem(entry: ThemeEntry, applied: boolean): RibbonGalleryItem {
	const { ref, variant, hex, label } = entry.swatch;
	const columnKey = THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS[ref.scheme] ?? '';
	const columnLabel = label.split(',')[0] ?? label;
	if (!variant) {
		return { id: entry.id, labelKey: columnKey, label, previewSvg: colourTile(hex), applied };
	}
	return {
		id: entry.id,
		labelKey: THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS[variant.kind],
		labelParams: { percent: variant.percent },
		labelParamKeys: { color: { key: columnKey, fallback: columnLabel } },
		label,
		previewSvg: colourTile(hex),
		applied,
	};
}

function sameRef(a: PptxThemeColorRef | undefined, b: PptxThemeColorRef): boolean {
	return (
		a !== undefined &&
		a.scheme === b.scheme &&
		a.lumMod === b.lumMod &&
		a.lumOff === b.lumOff &&
		a.tint === undefined &&
		a.shade === undefined
	);
}

/**
 * The base theme colours over the Standard Colors in one block, with `prefix` on every id, for a
 * second target in a gallery that already has the full picker. Drop the prefix to resolve a pick
 * with {@link resolveColourGalleryPick}.
 */
export function compactColourSection(
	ctx: RibbonGalleryContext,
	prefix: string,
	title: Pick<RibbonGallerySection, 'titleKey' | 'title'>,
	current: { hex?: string | undefined; scheme?: string | undefined } | undefined,
): RibbonGallerySection {
	const base = themeColumns(ctx).map((column) =>
		themeItem(
			{ id: `theme-${column.scheme}`, swatch: column.base },
			current?.scheme === column.scheme,
		),
	);
	const items = [...base, ...standardItems(current?.hex?.toLowerCase())];
	return {
		id: `${prefix}colours`,
		...title,
		columns: OFFICE_COLOR_SWATCHES.length,
		tileWidth: TILE,
		tileHeight: TILE,
		items: items.map((item) => ({ ...item, id: `${prefix}${item.id}` })),
	};
}

function standardItems(hex: string | undefined): RibbonGalleryItem[] {
	return OFFICE_COLOR_SWATCHES.map((swatch) => ({
		id: `standard-${swatch.id}`,
		labelKey: swatch.labelKey,
		label: swatch.label,
		previewSvg: colourTile(swatch.hex),
		applied: hex === swatch.hex,
	}));
}

/** The viewer's Recent Colors as `#rrggbb`, valid and unique, most recent first. */
function recentColours(ctx: RibbonGalleryContext): string[] {
	const seen = new Set<string>();
	for (const color of ctx.recentColors ?? []) {
		const hex = color.trim().toLowerCase();
		if (HEX.test(hex)) seen.add(hex);
	}
	return [...seen];
}

/** Theme Colors, Standard Colors and, when the viewer has any, Recent Colors. */
export function colourGallerySections(
	ctx: RibbonGalleryContext,
	current: ColourGalleryCurrent | undefined,
): RibbonGallerySection[] {
	const hex = current?.hex?.toLowerCase();
	const plain = current !== undefined && current.ref === undefined;
	const sections: RibbonGallerySection[] = [];
	const columns = themeColumns(ctx);
	if (columns.length > 0) {
		sections.push({
			id: 'theme',
			titleKey: 'pptx.colorPicker.themeColors',
			title: 'Theme Colors',
			columns: columns.length,
			tileWidth: TILE,
			tileHeight: TILE,
			items: themeEntries(columns).map((entry) =>
				themeItem(entry, current !== undefined && sameRef(current.ref, entry.swatch.ref)),
			),
		});
	}
	const standardHit = plain && OFFICE_COLOR_SWATCHES.some((swatch) => swatch.hex === hex);
	sections.push({
		id: 'standard',
		titleKey: 'pptx.colorPicker.standardColors',
		title: 'Standard Colors',
		columns: OFFICE_COLOR_SWATCHES.length,
		tileWidth: TILE,
		tileHeight: TILE,
		items: standardItems(plain ? hex : undefined),
	});
	const recent = recentColourSection(ctx, plain && !standardHit ? hex : undefined);
	if (recent) sections.push(recent);
	return sections;
}

/** Recent colours, with an applied mark unless another swatch is already marked. */
export function recentColourSection(
	ctx: RibbonGalleryContext,
	active: string | undefined,
): RibbonGallerySection | undefined {
	const recent = recentColours(ctx);
	if (recent.length === 0) return undefined;
	return {
		id: 'recent',
		titleKey: 'pptx.colorPicker.recentColors',
		title: 'Recent Colors',
		columns: OFFICE_COLOR_SWATCHES.length,
		tileWidth: TILE,
		tileHeight: TILE,
		items: recent.map((color) => ({
			id: `recent-${color.slice(1)}`,
			labelKey: 'pptx.colorPicker.recentColor',
			labelParams: { hex: color.toUpperCase() },
			label: `Recent ${color.toUpperCase()}`,
			previewSvg: colourTile(color),
			applied: active === color,
		})),
	};
}

/** More Colors (the browser's colour dialog, starting at `value`) and Eyedropper. */
export function colourGalleryFooter(
	moreLabelKey: string,
	moreLabel: string,
	value: string | undefined,
): RibbonGalleryAction[] {
	const start = value && HEX.test(value) ? value.toLowerCase() : undefined;
	return [
		{
			id: MORE_COLORS_ID,
			labelKey: moreLabelKey,
			label: moreLabel,
			input: 'color',
			...(start && { value: start }),
		},
		{
			id: EYEDROPPER_ID,
			labelKey: 'pptx.ribbon.eyedropper',
			label: 'Eyedropper',
			input: 'eyedropper',
		},
	];
}

/**
 * The colour tile or command `itemId` stands for. More Colors and Eyedropper bring theirs as
 * `action`, and the colour joins the viewer's Recent Colors (`ctx.rememberColor`), as in
 * PowerPoint. Undefined for an id that is not a colour of this picker.
 */
export function resolveColourGalleryPick(
	itemId: string,
	ctx: RibbonGalleryContext,
	action?: string,
): ColourGalleryPick | undefined {
	if (itemId === MORE_COLORS_ID || itemId === EYEDROPPER_ID) {
		const hex = action?.trim().toLowerCase();
		if (!hex || !HEX.test(hex)) return undefined;
		ctx.rememberColor?.(hex);
		return { hex };
	}
	const standard = OFFICE_COLOR_SWATCHES.find((swatch) => `standard-${swatch.id}` === itemId);
	if (standard) return { hex: standard.hex };
	if (itemId.startsWith('recent-')) {
		const hex = `#${itemId.slice('recent-'.length)}`.toLowerCase();
		return recentColours(ctx).includes(hex) ? { hex } : undefined;
	}
	const theme = themeEntries(themeColumns(ctx)).find((entry) => entry.id === itemId);
	return theme ? { hex: theme.swatch.hex, ref: { ...theme.swatch.ref } } : undefined;
}
