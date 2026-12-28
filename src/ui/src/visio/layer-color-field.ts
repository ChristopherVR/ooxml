import type { VisioLayer, VisioPage } from 'ooxml-core/visio';
import type { OfficeColorPick, OfficeUiColorGrid } from '../controls';
import type { LayerTranslate } from './locales/layers';
import { MORE_COLORS, THEME_COLUMN_NAMES, pageThemeGrid } from './ribbon-color-menu';
import type { ViewerMoreColors } from './viewer-more-colors';

/** What one row of Layer Properties changes in the color of its layer. */
export interface LayerColorChange {
	color?: string | null;
	colorTransparency?: number;
}
const percent = (layer: VisioLayer): number => Math.round((1 - (layer.colorOpacity ?? 1)) * 100);

/**
 * The Color and Transparency cells of a layer in Layer Properties: a swatch with Office's color menu
 * and No Color, and a percentage.
 */
export class LayerColorField {
	readonly #swatch: HTMLElement;
	readonly #menu: HTMLElement;
	readonly #transparency: HTMLInputElement;
	#color: string | null;
	/** The two cells of the row: the color and its transparency. */
	readonly cells: readonly HTMLTableCellElement[];
	constructor(
		doc: Document,
		private readonly layer: VisioLayer,
		name: string,
		editable: boolean,
		page: VisioPage | undefined,
		private readonly t: LayerTranslate,
		moreColors: () => ViewerMoreColors,
	) {
		this.#color = layer.color?.toLowerCase() ?? null;
		this.#swatch = doc.createElement('span');
		this.#swatch.className = 'layer-colour';
		this.#menu = doc.createElement('office-ui-menu-button') as HTMLElement;
		this.#menu.className = 'layer-colour-menu';
		this.#menu.setAttribute('icon', 'fill');
		this.#menu.toggleAttribute('icon-only', true);
		this.#menu.toggleAttribute('disabled', !editable);
		this.#transparency = doc.createElement('input');
		Object.assign(this.#transparency, { type: 'number', min: '0', max: '100', step: '1' });
		this.#transparency.className = 'layer-transparency';
		this.#transparency.value = String(percent(layer));
		this.#transparency.setAttribute('aria-label', t('{layer}: Transparency (%)', { layer: name }));
		if (!editable) {
			this.#transparency.disabled = true;
			this.#transparency.dataset.unavailable = '';
		}
		this.#show(name);
		// Two hundred layers make two hundred menus: each builds its colors when it opens.
		this.#menu.addEventListener('office-menu-open', () => {
			let grid = this.#menu.querySelector<OfficeUiColorGrid>('office-ui-color-grid');
			if (!grid) {
				grid = doc.createElement('office-ui-color-grid') as OfficeUiColorGrid;
				grid.dataset.menuItem = '';
				grid.setAttribute('label', t('Color'));
				grid.setAttribute('none-label', t('No Color'));
				grid.setAttribute('more-label', t(MORE_COLORS));
				grid.themeColors = pageThemeGrid(page).colors;
				grid.themeNames = THEME_COLUMN_NAMES;
				this.#menu.append(grid);
			}
			grid.value = this.#color ?? 'none';
		});
		const set = (color: string | null) => {
			this.#color = color;
			this.#show(name);
		};
		const close = () =>
			this.#menu.firstElementChild?.dispatchEvent(
				new CustomEvent('office-command', { detail: { command: '' }, bubbles: true }),
			);
		this.#menu.addEventListener('office-color-pick', (event) => {
			event.stopPropagation();
			const { color } = (event as CustomEvent<OfficeColorPick>).detail;
			set(color === 'none' ? null : color.toLowerCase());
			close();
		});
		this.#menu.addEventListener('office-color-more', (event) => {
			event.stopPropagation();
			close();
			moreColors().open(this.#color ?? undefined, (color) => {
				set(color.toLowerCase());
				this.#menu.focus();
			});
		});
		// The ribbon would take the commands of a menu for its own.
		this.#menu.addEventListener('office-command', (event) => event.stopPropagation());
		this.cells = [[this.#swatch, this.#menu], [this.#transparency]].map((controls) => {
			const cell = doc.createElement('td');
			cell.append(...controls);
			return cell;
		});
	}
	#show(name: string): void {
		this.#swatch.hidden = this.#color === null;
		this.#swatch.style.background = this.#color ?? '';
		this.#menu.setAttribute(
			'label',
			this.t('{layer}: Color, {color}', { layer: name, color: this.#color ?? this.t('No Color') }),
		);
	}
	/** False while the transparency is not a number from 0 to 100. */
	get valid(): boolean {
		const { value, validity } = this.#transparency;
		return value.trim() !== '' && !validity.badInput && Number(value) >= 0 && Number(value) <= 100;
	}
	focusTransparency(): void {
		this.#transparency.focus();
	}
	/** Only what differs from the drawing. */
	changes(): LayerColorChange {
		const color = this.#color !== (this.layer.color?.toLowerCase() ?? null);
		const transparency = Number(this.#transparency.value);
		return {
			...(color ? { color: this.#color } : {}),
			// The transparency saved for a layer without a color is not known here, so a first color sets it.
			...(transparency === percent(this.layer) && !(this.#color && !this.layer.color)
				? {}
				: { colorTransparency: transparency / 100 }),
		};
	}
}
