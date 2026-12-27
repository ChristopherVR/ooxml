import {
	removeGradientStop,
	type DrawingColor,
	type DrawingColorTheme,
	type WordArtGradientStop,
	type WordArtStyle,
} from 'ooxml-core/drawingml';
import {
	mixHex,
	wordArtGradientFrom,
	wordArtGradientStops,
	wordArtOpacity,
	wordArtSolidFill,
	wordArtSrgb,
	type WordArtGradientPath,
} from 'ooxml-core/drawingml/word-art-edit';
import { createGradientStopTrack } from './gradient-stop-track';
import { createWordArtColorGrid } from './word-art-color-grid';
import { wordArtEditText, type WordArtEditString } from './word-art-edit-strings';

type Paint = Pick<WordArtStyle, 'fill' | 'fillColor' | 'gradient'>;

export interface WordArtGradientEditorOptions {
	locale: string;
	/** The document's theme, so theme swatches and stops show their real colours. */
	theme?: DrawingColorTheme | undefined;
	onChange(paint: Paint): void;
}

/** Office's gradient editor stops at ten; a file with more keeps them until one is added. */
const MAX_STOPS = 10;
const DEFAULT_ANGLE = 5400000;
/** A colour picked for one that is partly transparent stays so, as in Office. */
const withOpacity = (color: DrawingColor, opacity: number): DrawingColor => ({
	...color,
	transforms: [
		...color.transforms,
		...(opacity < 1 ? [{ name: 'alpha', value: String(Math.round(opacity * 100000)) }] : []),
	],
});
/**
 * The colour of a WordArt fill, or the stops, angle and colours of its gradient, for the WordArt
 * dialog of Word and Excel.
 */
export function createWordArtGradientEditor(doc: Document, options: WordArtGradientEditorOptions) {
	const t = (key: WordArtEditString, values?: Record<string, string | number>) =>
		wordArtEditText(options.locale, key, values);
	const grid = createWordArtColorGrid(doc, {
		locale: options.locale,
		theme: options.theme,
		onPick: (color) => recolor(color),
	});
	const { rgb, hexOf } = grid;
	let stops: WordArtGradientStop[] = [];
	let angle = DEFAULT_ANGLE;
	/** The path of a gradient of the file, which is kept; there is no field for it. */
	let along: WordArtGradientPath = {};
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
	panel.append(track.element, row);
	element.append(toggleLabel, panel, grid.element);

	const render = () => {
		const active = toggle.checked && stops.length > 1;
		panel.hidden = !active;
		if (!active) {
			grid.update(stops[0]?.color ?? wordArtSrgb('000000'), 'fill');
			return;
		}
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
		// A gradient along a path has no angle.
		turn.parentElement!.hidden = along.path !== undefined;
		add.disabled = stops.length >= MAX_STOPS;
		remove.disabled = stops.length <= 2;
		grid.update(current.color, 'color');
	};
	const changed = () => {
		render();
		const [first] = stops;
		const paint = toggle.checked
			? wordArtGradientFrom(stops, angle, rgb, along)
			: first && wordArtSolidFill(first.color, rgb);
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
		if (stop) replace(selected, { ...stop, color: withOpacity(color, wordArtOpacity(stop.color)) });
	};

	toggle.addEventListener('change', () => {
		if (!toggle.checked) {
			along = {};
			stops = [{ position: 0, color: stops[0]?.color ?? wordArtSrgb('26374A') }];
			selected = 0;
			changed();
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
			color: withOpacity(
				wordArtSrgb(mixHex(hexOf(from.color), hexOf(to.color), 0.5).replace(/^#/, '')),
				(wordArtOpacity(from.color) + wordArtOpacity(to.color)) / 2,
			),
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
	return {
		element,
		/** Shows a style's fill, such as a gallery style just chosen. */
		update(style: Paint): void {
			const shown = wordArtGradientStops(style);
			({ stops } = shown);
			along = shown;
			angle = style.gradient?.angle ?? DEFAULT_ANGLE;
			toggle.checked = !!style.gradient;
			selected = 0;
			render();
		},
	};
}
