import {
	OFFICE_STANDARD_COLORS,
	themePaletteVariantLuminance,
	type ThemePaletteVariant,
} from 'ooxml-core/color';
import {
	removeGradientStop,
	type DrawingColor,
	type DrawingColorTheme,
	type WordArtGradientStop,
	type WordArtStyle,
} from 'ooxml-core/drawingml';
import {
	mixHex,
	wordArtColorRgb,
	wordArtGradientFrom,
	wordArtGradientStops,
	wordArtSrgb,
	wordArtTheme,
} from 'ooxml-core/drawingml/word-art-edit';
import { defineColorGrid, type OfficeColorPickEvent, type OfficeUiColorGrid } from '../controls';
import { createGradientStopTrack } from './gradient-stop-track';
import { wordArtEditText, type WordArtEditString } from './word-art-edit-strings';

type Paint = Pick<WordArtStyle, 'fill' | 'gradient'>;

export interface WordArtGradientEditorOptions {
	locale: string;
	/** The document's theme, so theme swatches and stops show their real colours. */
	theme?: DrawingColorTheme | undefined;
	onChange(paint: Paint): void;
}

/** Office's gradient editor stops at ten; a file with more keeps them until one is added. */
const MAX_STOPS = 10;
const DEFAULT_ANGLE = 5400000;
/** The grid's ten columns as DrawingML scheme names. */
const COLUMNS = [
	'bg1',
	'tx1',
	'bg2',
	'tx2',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
] as const;
const STANDARD: readonly WordArtEditString[] = [
	'darkRed',
	'red',
	'orange',
	'yellow',
	'lightGreen',
	'green',
	'lightBlue',
	'blue',
	'darkBlue',
	'purple',
];

function themeColor(column: number, variant: ThemePaletteVariant | undefined): DrawingColor {
	const transforms: DrawingColor['transforms'] = [];
	if (variant) {
		const { lumMod, lumOff } = themePaletteVariantLuminance(variant);
		transforms.push({ name: 'lumMod', value: String(Math.round(lumMod * 100000)) });
		if (lumOff !== undefined)
			transforms.push({ name: 'lumOff', value: String(Math.round(lumOff * 100000)) });
	}
	return { kind: 'scheme', value: COLUMNS[column] ?? 'tx1', transforms };
}

/** The stops, angle and colours of a WordArt gradient, for the WordArt dialog of Word and Excel. */
export function createWordArtGradientEditor(doc: Document, options: WordArtGradientEditorOptions) {
	const t = (key: WordArtEditString, values?: Record<string, string | number>) =>
		wordArtEditText(options.locale, key, values);
	const theme = wordArtTheme(options.theme);
	const hexOf = (color: DrawingColor) => `#${wordArtColorRgb(color, theme).toLowerCase()}`;
	let stops: WordArtGradientStop[] = [];
	let angle = DEFAULT_ANGLE;
	let selected = 0;

	const element = doc.createElement('div');
	element.className = 'office-word-art-gradient';
	const toggleLabel = doc.createElement('label');
	toggleLabel.className = 'office-word-art-check';
	const toggle = doc.createElement('input');
	toggle.type = 'checkbox';
	toggleLabel.append(toggle, t('gradient'));
	const panel = doc.createElement('div');
	panel.className = 'office-word-art-gradient-panel';
	const track = createGradientStopTrack(doc);
	const row = doc.createElement('div');
	row.className = 'office-word-art-gradient-row';
	const field = (key: 'position' | 'angle', max: number) => {
		const label = doc.createElement('label');
		label.textContent = t(key);
		const input = doc.createElement('input');
		input.type = 'number';
		input.min = '0';
		input.max = String(max);
		label.append(input);
		row.append(label);
		return input;
	};
	const position = field('position', 100);
	const turn = field('angle', 359);
	turn.step = 'any';
	const button = (key: 'add' | 'remove') => {
		const node = doc.createElement('button');
		node.type = 'button';
		node.textContent = t(key);
		row.append(node);
		return node;
	};
	const add = button('add');
	const remove = button('remove');
	defineColorGrid(doc.defaultView?.customElements);
	const grid = doc.createElement('office-ui-color-grid') as OfficeUiColorGrid;
	grid.label = t('color');
	grid.themeColors = COLUMNS.map((name) => hexOf({ kind: 'scheme', value: name, transforms: [] }));
	grid.themeNames = COLUMNS.map((name, index) =>
		name.startsWith('accent')
			? t('accent', { n: index - 3 })
			: t(name.startsWith('bg') ? 'background' : 'text', { n: name.slice(2) }),
	);
	grid.variantLabel = (column, variant) => t(variant.kind, { c: column, p: variant.percent });
	grid.standardColors = OFFICE_STANDARD_COLORS.map((swatch, index) => ({
		...swatch,
		label: STANDARD[index] ? t(STANDARD[index]) : swatch.label,
	}));
	grid.themeHeading = t('theme');
	grid.standardHeading = t('standard');
	grid.moreLabel = t('more');
	const custom = doc.createElement('input');
	custom.type = 'color';
	custom.hidden = true;
	custom.setAttribute('aria-label', t('color'));
	panel.append(track.element, row, grid, custom);
	element.append(toggleLabel, panel);

	const render = () => {
		const active = toggle.checked && stops.length > 1;
		panel.hidden = !active;
		if (!active) return;
		selected = Math.max(0, Math.min(stops.length - 1, selected));
		const current = stops[selected]!;
		track.update({
			stops: stops.map((stop) => ({
				position: stop.position / 1000,
				color: hexOf(stop.color),
			})),
			selected,
			disabled: false,
			label: t('stops'),
			stopLabel: (index) =>
				t('stop', { n: index + 1, p: Math.round((stops[index]?.position ?? 0) / 1000) }),
			onSelect: (index) => {
				selected = index;
				render();
			},
			onMove: (index, value) => move(index, value),
		});
		position.value = String(Math.round(current.position / 10) / 100);
		position.step = 'any';
		turn.value = String(Math.round(angle / 600) / 100);
		add.disabled = stops.length >= MAX_STOPS;
		remove.disabled = stops.length <= 2;
		const theme =
			current.color.kind === 'scheme'
				? COLUMNS.indexOf(current.color.value as (typeof COLUMNS)[number])
				: -1;
		grid.selectedTheme = theme >= 0 && !current.color.transforms.length ? { column: theme } : null;
		grid.value = hexOf(current.color);
	};
	const changed = () => {
		render();
		const paint = wordArtGradientFrom(stops, angle, theme);
		if (paint) options.onChange(paint);
	};
	/** Puts `stop` in place of the selected one, keeping it selected when the order changes. */
	const replace = (index: number, stop: WordArtGradientStop) => {
		const next = stops.map((item, i) => (i === index ? stop : item));
		stops = next
			.map((item, order) => ({ item, order }))
			.sort((a, b) => a.item.position - b.item.position || a.order - b.order)
			.map(({ item }) => item);
		selected = stops.indexOf(stop);
		changed();
	};
	const move = (index: number, percent: number) => {
		const stop = stops[index];
		if (stop && Number.isFinite(percent))
			replace(index, {
				...stop,
				position: Math.round(Math.max(0, Math.min(100, percent)) * 1000),
			});
	};
	const recolor = (color: DrawingColor) => {
		const stop = stops[selected];
		if (stop) replace(selected, { ...stop, color });
	};

	toggle.addEventListener('change', () => {
		if (!toggle.checked) {
			const fill = wordArtColorRgb(stops[0]?.color ?? wordArtSrgb('26374A'), theme);
			stops = [{ position: 0, color: wordArtSrgb(fill) }];
			render();
			options.onChange({ fill });
			return;
		}
		const from = stops[0]?.color ?? wordArtSrgb('26374A');
		stops = [
			{ position: 0, color: from },
			{ position: 100000, color: wordArtSrgb('FFFFFF') },
		];
		selected = 0;
		changed();
	});
	position.addEventListener('change', () => {
		if (position.value !== '') move(selected, Number(position.value));
		else render();
	});
	turn.addEventListener('change', () => {
		const degrees = Number(turn.value);
		if (turn.value !== '' && Number.isFinite(degrees))
			angle = Math.round((((degrees % 360) + 360) % 360) * 60000) % 21600000;
		changed();
	});
	add.addEventListener('click', () => {
		if (stops.length >= MAX_STOPS) return;
		// Between the selected stop and its neighbour, in the colour the gradient has there.
		const at = Math.min(selected, stops.length - 2);
		const from = stops[at]!;
		const to = stops[at + 1]!;
		const stop: WordArtGradientStop = {
			position: Math.round((from.position + to.position) / 2),
			color: wordArtSrgb(mixHex(hexOf(from.color), hexOf(to.color), 0.5).replace(/^#/, '')),
		};
		stops = [...stops.slice(0, at + 1), stop, ...stops.slice(at + 1)];
		selected = at + 1;
		changed();
	});
	remove.addEventListener('click', () => {
		const next = removeGradientStop(stops, selected);
		if (!next) return;
		stops = next;
		changed();
		if (remove.disabled) position.focus();
	});
	grid.addEventListener('office-color-pick', (event) => {
		const { color, theme } = (event as OfficeColorPickEvent).detail;
		if (theme) recolor(themeColor(theme.column, theme.variant));
		else if (/^#[0-9a-f]{6}$/i.test(color)) recolor(wordArtSrgb(color.slice(1).toUpperCase()));
	});
	grid.addEventListener('office-color-more', () => {
		custom.value = hexOf(stops[selected]?.color ?? wordArtSrgb('000000'));
		custom.click();
	});
	custom.addEventListener('change', () =>
		recolor(wordArtSrgb(custom.value.slice(1).toUpperCase())),
	);

	return {
		element,
		/** Shows a style's fill, such as a gallery style just chosen. */
		update(style: Paint): void {
			stops = wordArtGradientStops(style);
			angle = style.gradient?.angle ?? DEFAULT_ANGLE;
			toggle.checked = !!style.gradient;
			selected = 0;
			render();
		},
	};
}
