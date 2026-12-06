// The Chart Styles, Change Colors and Quick Layout galleries of Word's Chart Design tab. Their tiles
// and labels are the shared Chart Design gallery data (`../chart/design-galleries`, which Excel and
// PowerPoint show too), translated here; what a gallery marks as applied, and what a pick does, is
// the core's (`ooxml-core/docx` `docxChartDesign`, `applyDocxChartDesign`). The tab builds the empty
// galleries (`chart-design-ribbon.ts`) and loads this module, with its tile drawing, once a chart
// is selected.
import {
	docxChartColorScheme,
	docxChartDesign,
	type DocumentModel,
	type DocxChart,
	type DocxChartDesignPick,
} from 'ooxml-core/docx';
import {
	chartColorGallerySections,
	chartQuickLayoutGallerySection,
	chartQuickLayoutItemNumber,
	chartStyleGallerySection,
	type ChartGallerySection,
} from '../chart/design-galleries';
import type { OfficeGallerySection, OfficeUiGallery } from '../ribbon/gallery';
import {
	normalizeEditorLocale,
	translate,
	translateTemplate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';

type ThemeCatalog = DocumentModel['theme'];

export type ChartDesignGalleryKind = 'styles' | 'colors' | 'layouts';

const LABELS: Record<ChartDesignGalleryKind, LocalizationKey> = {
	styles: 'Chart Styles',
	colors: 'Change Colors',
	layouts: 'Quick Layout',
};

/** The core pick a gallery item names, or undefined for an unknown item. */
export function chartDesignPick(
	kind: ChartDesignGalleryKind,
	item: string,
): DocxChartDesignPick | undefined {
	if (kind === 'styles') return { kind: 'stylePreset', preset: item };
	if (kind === 'colors') {
		const palette = Number(item);
		return Number.isInteger(palette) ? { kind: 'colorPalette', palette } : undefined;
	}
	const layout = chartQuickLayoutItemNumber(item);
	return layout === undefined ? undefined : { kind: 'quickLayout', layout };
}

function translated(locale: EditorLocale, section: ChartGallerySection): OfficeGallerySection {
	return {
		...(section.title ? { title: translate(locale, section.title as LocalizationKey) } : {}),
		columns: section.columns,
		tileWidth: section.tileWidth,
		tileHeight: section.tileHeight,
		items: section.items.map((item) => ({
			id: item.id,
			label: translateTemplate(
				locale,
				item.labelTemplate as LocalizationKey,
				item.labelParams ?? {},
			),
			preview: item.previewSvg,
			applied: item.applied,
		})),
	};
}

function sectionsOf(
	kind: ChartDesignGalleryKind,
	chart: DocxChart | undefined,
	theme: ThemeCatalog | undefined,
): { sections: ChartGallerySection[]; available: boolean } {
	const design = docxChartDesign(chart);
	if (kind === 'styles')
		return { sections: [chartStyleGallerySection(design?.stylePreset)], available: !!design };
	if (kind === 'colors')
		return {
			sections: chartColorGallerySections(docxChartColorScheme(theme), design?.colorPalette),
			available: !!design,
		};
	return {
		sections: [chartQuickLayoutGallerySection(design?.quickLayout)],
		available: !!design?.takesQuickLayout,
	};
}

/** The tiles are drawn again only when what they show changes, not on every transaction. */
const drawn = new WeakMap<HTMLElement, string>();

/** Fills the galleries for the selected chart; `active` is false when it cannot be edited. */
export function syncChartDesignGalleries(
	panel: HTMLElement,
	chart: DocxChart | undefined,
	active: boolean,
	theme: ThemeCatalog | undefined,
): void {
	const locale = normalizeEditorLocale(
		panel.closest<HTMLElement>('[data-editor-locale]')?.dataset.editorLocale,
	);
	for (const gallery of panel.querySelectorAll<OfficeUiGallery>('[data-chart-gallery]')) {
		const kind = gallery.dataset.chartGallery as ChartDesignGalleryKind;
		const { sections, available } = sectionsOf(kind, chart, theme);
		const disabled = !active || !available;
		const key = JSON.stringify([
			locale,
			disabled,
			sections.map((s) => s.items.map((i) => [i.id, i.applied, i.previewSvg.length])),
		]);
		if (drawn.get(gallery) === key) continue;
		drawn.set(gallery, key);
		const label = translate(locale, LABELS[kind]);
		gallery.state = {
			id: `chart-${kind}`,
			label,
			moreLabel: label,
			disabled,
			sections: sections.map((section) => translated(locale, section)),
		};
	}
}
