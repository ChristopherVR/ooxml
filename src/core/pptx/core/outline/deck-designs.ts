/**
 * The six designs an outline deck can use. Every accent keeps 4.5:1 against the slide and its soft
 * panels, so it can carry text, and the slide's background colour can be read on it. Neighbouring
 * accents stay apart for colour-blind readers. `deck-designs.test.ts` holds both.
 *
 * Fonts are only named, in the theme part. All are Office or system faces with a stand-in in
 * `text/font-substitution-map.ts` (`docs/shared/font-loading.md`).
 *
 * @module outline/deck-designs
 */
import { block, dot, hill, ink, quarter, ring } from './deck-decor';
import type { DeckDesign, Stage } from './deck-design-types';

const paper = ink('bg1');
const text = ink('tx1');
const brand = ink('tx2');
const accent = ink('accent1');
const onColor = ink('bg1', { lumMod: 0.85 });
const muted = ink('tx1', { lumMod: 0.65, lumOff: 0.35 });
const quiet = ink('tx1', { lumMod: 0.5, lumOff: 0.5 });
const rule = ink('bg2', { lumMod: 0.9 });

/** Title and the lines under it in one column, `top` px down. */
const column = (top: number, width: number, height = 176) => ({
	title: { x: 80, y: top, width, height },
	detail: { x: 80, y: top + height + 24, width, height: 104 },
});

const arcs = (tone: 'tx2' | 'accent1', scale = 1) => {
	const at = (size: number, fill: ReturnType<typeof ink>) =>
		quarter(1280 - size * scale, 720 - size * scale, size * scale, 'br', fill);
	return [
		at(560, ink(tone, { lumMod: 0.9, lumOff: 0.1 })),
		at(420, ink(tone, { lumMod: 0.8, lumOff: 0.2 })),
		at(280, tone === 'tx2' ? accent : ink('tx2')),
		at(140, ink('accent2')),
	];
};

const business: DeckDesign = {
	name: 'Business',
	colors: {
		dk1: '#1E252C',
		lt1: '#FFFFFF',
		dk2: '#12344D',
		lt2: '#EEF3F6',
		accent1: '#0B7285',
		accent2: '#B94A00',
		accent3: '#5B48C0',
		accent4: '#006129',
		accent5: '#B53989',
		accent6: '#765D00',
		hlink: '#0B7285',
		folHlink: '#5B48C0',
	},
	fonts: { majorFont: 'Calibri', minorFont: 'Calibri' },
	muted,
	rule,
	quiet,
	panel: 'card',
	titleSize: 32,
	titleBold: true,
	content: [block(0, 0, 16, 720, brand), block(0, 48, 16, 72, accent)],
	cover: {
		background: brand,
		text: paper,
		muted: onColor,
		...column(208, 720),
		// Short of the arcs, which are widest at the foot of the slide.
		detail: { x: 80, y: 408, width: 600, height: 104 },
		decor: arcs('tx2'),
	},
	section: {
		background: accent,
		text: paper,
		muted: paper,
		...column(232, 760),
		decor: arcs('accent1', 0.6),
	},
	closing: {
		background: brand,
		text: paper,
		muted: onColor,
		...column(80, 720, 128),
		decor: arcs('tx2', 0.7),
	},
};

const editorial: DeckDesign = {
	name: 'Editorial',
	colors: {
		dk1: '#2A2023',
		lt1: '#FFFFFF',
		dk2: '#5C1430',
		lt2: '#F5F1F2',
		accent1: '#9B2242',
		accent2: '#196EA9',
		accent3: '#297D0F',
		accent4: '#773E22',
		accent5: '#6A34AB',
		accent6: '#7A5B01',
		hlink: '#196EA9',
		folHlink: '#6A34AB',
	},
	fonts: { majorFont: 'Georgia', minorFont: 'Calibri' },
	muted,
	rule,
	quiet,
	panel: 'rule',
	titleSize: 28,
	titleBold: false,
	content: [block(80, 0, 96, 12, accent)],
	cover: {
		background: paper,
		text,
		muted,
		...column(208, 720),
		decor: [
			block(880, 0, 400, 720, brand),
			quarter(880, 320, 400, 'br', accent),
			quarter(880, 120, 200, 'tl', ink('tx2', { lumMod: 0.85, lumOff: 0.15 })),
		],
	},
	section: {
		background: brand,
		text: paper,
		muted: onColor,
		...column(232, 880),
		decor: [block(80, 0, 96, 176, accent)],
	},
	closing: {
		background: paper,
		text,
		muted,
		...column(80, 720, 128),
		decor: [block(880, 0, 400, 720, brand), quarter(880, 320, 400, 'br', accent)],
	},
};

const midnight: DeckDesign = {
	name: 'Midnight',
	dark: true,
	colors: {
		dk1: '#0E1626',
		lt1: '#FFFFFF',
		dk2: '#1B263B',
		lt2: '#C9D6E8',
		accent1: '#2FA4D8',
		accent2: '#CC7D1B',
		accent3: '#F06397',
		accent4: '#989912',
		accent5: '#9B7BE9',
		accent6: '#23AC74',
		hlink: '#2FA4D8',
		folHlink: '#9B7BE9',
	},
	fonts: { majorFont: 'Arial', minorFont: 'Arial' },
	muted: ink('tx1', { lumMod: 0.75 }),
	rule: ink('bg2', { lumMod: 0.75, lumOff: 0.25 }),
	quiet: ink('tx1', { lumMod: 0.5 }),
	panel: 'card',
	titleSize: 28,
	titleBold: true,
	content: [block(0, 0, 1280, 6, [accent, paper])],
	cover: {
		background: paper,
		text,
		muted: ink('tx2'),
		...column(208, 640),
		decor: [
			ring(1000, 360, 248, ink('accent1', { alpha: 0.35 }), 2),
			ring(1000, 360, 176, ink('accent1', { alpha: 0.65 }), 3),
			ring(1000, 360, 104, accent, 6),
			dot(1000, 112, 12, ink('accent2')),
			dot(1176, 360, 8, text),
			dot(1000, 360, 32, accent),
		],
	},
	section: {
		background: ink('bg2'),
		text,
		muted: ink('tx2'),
		...column(232, 760),
		decor: [
			ring(1080, 360, 120, ink('accent1', { alpha: 0.65 }), 3),
			ring(1080, 360, 64, accent, 6),
			dot(1080, 240, 8, ink('accent2')),
		],
	},
	closing: {
		background: paper,
		text,
		muted: ink('tx2'),
		...column(80, 720, 128),
		decor: [
			ring(1040, 360, 160, ink('accent1', { alpha: 0.65 }), 3),
			ring(1040, 360, 88, accent, 6),
			dot(1040, 200, 10, ink('accent2')),
			dot(1040, 360, 24, accent),
		],
	},
};

const forest: DeckDesign = {
	name: 'Forest',
	colors: {
		dk1: '#1F2A23',
		lt1: '#FFFFFF',
		dk2: '#173D2A',
		lt2: '#EFF4EC',
		accent1: '#2B7042',
		accent2: '#673BA2',
		accent3: '#A74A04',
		accent4: '#0062AC',
		accent5: '#7B6813',
		accent6: '#A33391',
		hlink: '#0062AC',
		folHlink: '#673BA2',
	},
	fonts: { majorFont: 'Cambria', minorFont: 'Calibri' },
	// A coloured ink fades faster than a grey one, so it steps back less.
	muted: ink('tx1', { lumMod: 0.7, lumOff: 0.3 }),
	rule,
	quiet: ink('tx1', { lumMod: 0.55, lumOff: 0.45 }),
	panel: 'card',
	titleSize: 32,
	titleBold: true,
	content: [hill(72, 0.72, ink('bg2'))],
	cover: {
		background: brand,
		text: paper,
		muted: ink('bg1', { lumMod: 0.95 }),
		...column(120, 960),
		decor: [
			hill(288, 0.72, ink('accent1', { lumMod: 0.75, lumOff: 0.25 })),
			hill(208, 0.3, accent),
			hill(136, 0.8, ink('tx2', { lumMod: 0.75 })),
		],
	},
	section: {
		background: accent,
		text: paper,
		muted: paper,
		...column(200, 960),
		decor: [hill(136, 0.75, brand)],
	},
	closing: {
		background: brand,
		text: paper,
		muted: ink('bg1', { lumMod: 0.95 }),
		...column(80, 960, 128),
		decor: [hill(152, 0.75, accent), hill(96, 0.3, ink('tx2', { lumMod: 0.75 }))],
	},
};

const tile = 180;
const tiles = (tone: 'accent1' | 'tx2'): Stage['decor'] => {
	const soft = ink(tone, { lumMod: 0.8, lumOff: 0.2 });
	const other = ink(tone === 'accent1' ? 'tx2' : 'accent1');
	return [
		block(1280 - tile, 0, tile, tile, soft),
		quarter(1280 - tile * 2, 0, tile, 'tl', other),
		quarter(1280 - tile, tile, tile, 'br', ink('accent2')),
		quarter(1280 - tile * 2, tile * 2, tile, 'br', soft),
		block(1280 - tile, tile * 2, tile, tile, other),
		quarter(1280 - tile, tile * 2, tile, 'bl', paper),
		quarter(1280 - tile, tile * 3, tile, 'tl', soft),
		block(1280 - tile * 2, tile * 3, tile, tile, ink('accent2')),
		quarter(1280 - tile * 2, tile * 3, tile, 'tr', other),
	];
};

const vivid: DeckDesign = {
	name: 'Vivid',
	colors: {
		dk1: '#211F2B',
		lt1: '#FFFFFF',
		dk2: '#2A1A8A',
		lt2: '#F2F0FD',
		accent1: '#4A2FD0',
		accent2: '#CC2F3C',
		accent3: '#84138C',
		accent4: '#A64B00',
		accent5: '#116BB5',
		accent6: '#036819',
		hlink: '#116BB5',
		folHlink: '#84138C',
	},
	fonts: { majorFont: 'Trebuchet MS', minorFont: 'Trebuchet MS' },
	muted,
	rule,
	quiet,
	panel: 'card',
	titleSize: 28,
	titleBold: true,
	content: [quarter(1224, 0, 56, 'tr', accent), quarter(1224, 56, 56, 'br', ink('accent2'))],
	cover: {
		background: accent,
		text: paper,
		muted: paper,
		...column(208, 760),
		decor: tiles('accent1'),
	},
	section: {
		background: brand,
		text: paper,
		muted: onColor,
		...column(232, 760),
		decor: tiles('tx2').slice(2, 6),
	},
	closing: {
		background: accent,
		text: paper,
		muted: paper,
		...column(80, 760, 128),
		decor: tiles('accent1').slice(3),
	},
};

const minimal: DeckDesign = {
	name: 'Minimal',
	colors: {
		dk1: '#202020',
		lt1: '#FFFFFF',
		dk2: '#23272B',
		lt2: '#F3F3F1',
		accent1: '#C03C12',
		accent2: '#116BB5',
		accent3: '#5B5009',
		accent4: '#B73F6E',
		accent5: '#6E2397',
		accent6: '#0F7062',
		hlink: '#116BB5',
		folHlink: '#6E2397',
	},
	fonts: { majorFont: 'Calibri Light', minorFont: 'Calibri' },
	muted,
	rule,
	quiet,
	panel: 'rule',
	titleSize: 34,
	titleBold: false,
	content: [],
	cover: {
		background: paper,
		text,
		muted,
		...column(336, 1008, 160),
		decor: [block(80, 80, 48, 48, accent)],
	},
	section: {
		background: ink('bg2'),
		text,
		muted,
		...column(336, 1008, 160),
		decor: [block(80, 80, 48, 48, text)],
	},
	closing: {
		background: paper,
		text,
		muted,
		...column(176, 1008, 96),
		decor: [block(80, 80, 48, 48, accent)],
	},
};

export const DECK_DESIGNS = { business, editorial, midnight, forest, vivid, minimal } as const;
export type DeckDesignName = keyof typeof DECK_DESIGNS;
