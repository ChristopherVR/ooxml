/**
 * Running heads and feet: lines near the top or bottom of the page that repeat on most pages
 * (numbers aside) become the header or footer, and the page number in them a PAGE field.
 */
import type { Line } from './lines';
import type { PictureBlock } from './package';

export interface RepeatedStory {
	kind: 'header' | 'footer';
	lines: Line[];
	/** Pictures repeated in this header/footer (logos, full-page letterheads). */
	pictures?: PictureBlock[];
	/** Distance from the page edge to the story, in points. */
	distance: number;
	/** Shown from page 2 on: page 1 has an empty story of this kind (`w:titlePg`, #736). */
	laterPages?: true;
}

/** The share of the page height, at its top and at its foot, where running heads and feet sit. */
export const BAND = 0.12;
/** Points by which the baselines of one running line may differ from page to page. */
const BASELINE_REACH = 3;
const key = (line: Line) => line.text.replace(/\d+/g, '#').replace(/\s+/g, ' ').trim();
const picKey = (pic: PictureBlock & { x: number }) =>
	`${Math.round(pic.x / 4)}:${Math.round(pic.top / 4)}:${Math.round(pic.width / 4)}:${Math.round(pic.height / 4)}:${pic.data.byteLength}`;

/**
 * Whether the numbers of a line without letters, seen on several pages, read as a running line:
 * each of them stays the same or goes up with the page. Lines with letters always do.
 */
function runningNumbers(seen: { page: number; values: number[] }[] | undefined): boolean {
	if (!seen?.length) return true;
	const count = seen[0]!.values.length;
	if (seen.some(({ values }) => values.length !== count)) return false;
	for (let at = 0; at < count; at++) {
		const fixed = new Set(seen.map(({ values }) => values[at]));
		const paged = new Set(seen.map(({ page, values }) => values[at]! - page));
		if (fixed.size > 1 && paged.size > 1) return false;
	}
	return true;
}

/**
 * Removes repeated top and bottom lines (and repeated header/footer/background pictures) from
 * `pages` (in place) and returns the header and footer taken from the first page that has them.
 */
export function extractStories(
	pages: {
		lines: Line[];
		pictures?: (PictureBlock & { x: number })[];
		width?: number;
		height: number;
		scanned?: true;
	}[],
): RepeatedStory[] {
	if (pages.length < 2) return [];
	const needed = Math.max(2, Math.ceil(pages.length * 0.5));
	const stories: RepeatedStory[] = [];

	// Repeated header/footer logos and repeated full-page background letterheads (#568, #569).
	const picCounts = new Map<
		string,
		{
			pages: Set<number>;
			sample: PictureBlock & { x: number };
			kind: 'header' | 'footer';
			behindDoc: boolean;
		}
	>();
	pages.forEach((page, index) => {
		if (!page.pictures?.length || page.scanned) return;
		const pageW = page.width ?? 612;
		const pageH = page.height;
		for (const pic of page.pictures) {
			const isBg =
				pic.width * pic.height > pageW * pageH * 0.5 &&
				(page.lines.length > 0 || pic.width >= pageW * 0.7);
			const inHeader = pic.top < pageH * BAND && pic.top + pic.height < pageH * 0.3;
			const inFooter = pic.top + pic.height > pageH * (1 - BAND) && pic.top > pageH * 0.7;
			if (!isBg && !inHeader && !inFooter) continue;
			const id = picKey(pic);
			const entry = picCounts.get(id) ?? {
				pages: new Set<number>(),
				sample: pic,
				kind: inFooter && !isBg ? 'footer' : 'header',
				behindDoc: isBg,
			};
			entry.pages.add(index);
			picCounts.set(id, entry);
		}
	});
	const repeatedPics = new Map<
		string,
		{ kind: 'header' | 'footer'; sample: PictureBlock & { x: number }; behindDoc: boolean }
	>();
	for (const [id, entry] of picCounts) {
		if (entry.pages.size >= needed) {
			repeatedPics.set(id, { kind: entry.kind, sample: entry.sample, behindDoc: entry.behindDoc });
		}
	}
	if (repeatedPics.size) {
		for (const page of pages) {
			if (!page.pictures?.length) continue;
			page.pictures = page.pictures.filter((pic) => !repeatedPics.has(picKey(pic)));
		}
		for (const { kind, sample, behindDoc } of repeatedPics.values()) {
			const anchored: PictureBlock = {
				...sample,
				anchor: { x: sample.x, y: sample.top, behindDoc },
			};
			let story = stories.find((s) => s.kind === kind);
			if (!story) {
				story = {
					kind,
					lines: [],
					pictures: [],
					distance:
						kind === 'header'
							? Math.max(12, behindDoc ? 36 : sample.top)
							: Math.max(12, (pages[0]?.height ?? 792) - (sample.top + sample.height)),
				};
				stories.push(story);
			}
			(story.pictures ??= []).push(anchored);
		}
	}
	// A repeated header image can push its PAGE line past the nominal top band.
	const headerBottoms = [...repeatedPics.values()].flatMap(({ kind, sample, behindDoc }) =>
		kind === 'header' && !behindDoc ? [sample.top + sample.height] : [],
	);
	const picturePageNumber = (line: Line, page: (typeof pages)[number]) =>
		line === page.lines[0] &&
		line.text.trim() === String(line.page + 1) &&
		headerBottoms.some(
			(bottom) => line.top >= bottom - 2 && line.baseline <= bottom + 2 * line.size,
		);
	// A running line repeats at the same baseline give or take a point: Word moves it a little on
	// a different first page, or with the width of its page number. Each line joins the first
	// baseline seen with its text within BASELINE_REACH, instead of a fixed 6 pt bucket that splits
	// two baselines a point apart across its edge.
	const baselines = new Map<string, number[]>();
	const lineKeys = new WeakMap<Line, string>();
	const lineKey = (line: Line) => {
		const known = lineKeys.get(line);
		if (known) return known;
		const text = key(line);
		const seen = baselines.get(text) ?? [];
		let at = seen.findIndex((baseline) => Math.abs(baseline - line.baseline) <= BASELINE_REACH);
		if (at < 0) at = seen.push(line.baseline) - 1;
		baselines.set(text, seen);
		const id = `${text}@${at}`;
		lineKeys.set(line, id);
		return id;
	};
	for (const kind of ['header', 'footer'] as const) {
		const inBand = (line: Line, page: (typeof pages)[number]) =>
			kind === 'header'
				? line.bottom < page.height * BAND || picturePageNumber(line, page)
				: line.top > page.height * (1 - BAND);
		const counts = new Map<string, Set<number>>();
		// The numbers of lines without letters, per page: a page number or a fixed number repeats
		// as a running line, a list label ("12/", "13/") at the top of most pages does not.
		const numbers = new Map<string, { page: number; values: number[] }[]>();
		pages.forEach((page, index) => {
			for (const line of page.lines) {
				if (!inBand(line, page)) continue;
				const id = lineKey(line);
				const entry = counts.get(id) ?? new Set<number>();
				entry.add(index);
				counts.set(id, entry);
				if (/\p{L}/u.test(line.text)) continue;
				const values = (line.text.match(/\d+/g) ?? []).map(Number);
				numbers.set(id, [...(numbers.get(id) ?? []), { page: index, values }]);
			}
		});
		const repeated = new Set(
			[...counts]
				.filter(([id, entry]) => entry.size >= needed && runningNumbers(numbers.get(id)))
				.map(([id]) => id),
		);
		if (!repeated.size) continue;
		// The story's lines on each page; a repeated line just outside the band that touches them
		// (a page number set right above a footer block) belongs to the story too.
		const members = pages.map(
			(page) =>
				new Set(page.lines.filter((line) => inBand(line, page) && repeated.has(lineKey(line)))),
		);
		for (let round = 0; round < 3; round++) {
			const near = new Map<string, Set<number>>();
			pages.forEach((page, index) => {
				const story = [...members[index]!];
				if (!story.length) return;
				for (const line of page.lines) {
					if (members[index]!.has(line)) continue;
					const reach = 2.5 * line.size;
					const touches =
						kind === 'header'
							? line.bottom < page.height * 0.25 &&
								story.some(
									(other) => line.top >= other.bottom - 1 && line.top - other.bottom < reach,
								)
							: line.top > page.height * 0.75 &&
								story.some(
									(other) => other.top >= line.bottom - 1 && other.top - line.bottom < reach,
								);
					if (!touches) continue;
					const entry = near.get(lineKey(line)) ?? new Set<number>();
					entry.add(index);
					near.set(lineKey(line), entry);
				}
			});
			const grown = new Set(
				[...near].filter(([, entry]) => entry.size >= needed).map(([id]) => id),
			);
			if (!grown.size) break;
			pages.forEach((page, index) => {
				for (const line of page.lines)
					if (grown.has(lineKey(line)) && near.get(lineKey(line))!.has(index))
						members[index]!.add(line);
			});
		}
		let story: Line[] | undefined;
		let height = 0;
		pages.forEach((page, index) => {
			const taken = page.lines.filter((line) => members[index]!.has(line));
			if (!taken.length) return;
			if (!story) {
				story = taken;
				height = page.height;
			}
			page.lines = page.lines.filter((line) => !taken.includes(line));
		});
		if (!story) continue;
		const lines: Line[] = story;
		const distance =
			kind === 'header'
				? Math.max(0, Math.min(...lines.map((line) => line.top)))
				: Math.max(0, height - Math.max(...lines.map((line) => line.bottom)));
		const pictureStory = stories.find((entry) => entry.kind === kind);
		if (pictureStory) {
			pictureStory.lines = lines;
			pictureStory.distance = distance;
		} else stories.push({ kind, lines, distance });
	}

	return stories;
}

/** At most this many lines make a one-page footer; more is body text that runs to the bottom. */
const SINGLE_PAGE_FOOTER_LINES = 10;

/**
 * A one-page PDF has no second page to show what repeats, yet its foot (an address, a registration
 * line, a page number, a small logo) still sits in the bottom band, well apart from the text above it.
 * Left in the body, it ends the flow right at the bottom margin, and the slightest drift above
 * pushes it to a second page. Takes those lines and pictures off `page` and returns the footer.
 */
export function singlePageFooter(page: {
	lines: Line[];
	height: number;
	tables?: { top: number; bottom: number }[];
	pictures?: (PictureBlock & { x: number })[];
	notesBottom?: number;
	scanned?: true;
}): RepeatedStory | undefined {
	if (page.scanned) return undefined;
	const bandTop = page.height * (1 - BAND);
	const foot = page.lines.filter((line) => line.top > bandTop);
	if (!foot.length || foot.length > SINGLE_PAGE_FOOTER_LINES) return undefined;
	const footPictures = (page.pictures ?? []).filter((pic) => pic.top > bandTop);
	const footTop = Math.min(...foot.map((line) => line.top), ...footPictures.map((pic) => pic.top));
	const above = [
		...page.lines.filter((line) => !foot.includes(line)).map((line) => line.bottom),
		...(page.tables ?? []).map((table) => table.bottom),
		...(page.pictures ?? [])
			.filter((pic) => !footPictures.includes(pic))
			.map((pic) => pic.top + pic.height),
		...(page.notesBottom ? [page.notesBottom] : []),
	];
	if (!above.length) return undefined;
	const aboveBottom = Math.max(...above);
	const size = Math.max(...foot.map((line) => line.size));
	// Text, a table or a picture reaching into the band, or an ordinary paragraph gap: still body.
	if (footTop - aboveBottom < Math.max(10, 1.5 * size)) return undefined;
	// Paragraphs spaced as far apart as the foot (a page of evenly spaced items) run on into it.
	const body = page.lines.filter((line) => !foot.includes(line)).sort((a, b) => a.top - b.top);
	const last = body.at(-1);
	const before = body.at(-2);
	if (last && before && footTop - aboveBottom < 1.5 * (last.top - before.bottom)) return undefined;
	page.lines = page.lines.filter((line) => !foot.includes(line));
	if (page.pictures && footPictures.length)
		page.pictures = page.pictures.filter((pic) => !footPictures.includes(pic));
	const bottom = Math.max(
		...foot.map((line) => line.bottom),
		...footPictures.map((pic) => pic.top + pic.height),
	);
	return {
		kind: 'footer',
		lines: foot,
		...(footPictures.length
			? {
					pictures: footPictures.map((pic): PictureBlock => ({
						...pic,
						anchor: { x: pic.x, y: pic.top, behindDoc: false },
					})),
				}
			: {}),
		distance: Math.max(0, page.height - bottom),
	};
}

/**
 * `singlePageFooter` for the only page of an import. Pictures already anchored on the page (a logo
 * beside the text of the foot) are weighed with its others; those the footer takes leave `anchors`.
 */
export function footOfOnlyPage(
	page: Parameters<typeof singlePageFooter>[0] & {
		index: number;
		pictures: (PictureBlock & { x: number })[];
	},
	anchors: Map<number, PictureBlock[]>,
): RepeatedStory | undefined {
	const anchored = anchors.get(page.index) ?? [];
	const floating = new Set<PictureBlock>(
		anchored.filter(
			(pic): pic is PictureBlock & { x: number } => !pic.anchor?.behindDoc && 'x' in pic,
		),
	);
	page.pictures = [...page.pictures, ...(floating as Set<PictureBlock & { x: number }>)];
	const footer = singlePageFooter(page);
	const left = new Set<PictureBlock>(page.pictures);
	page.pictures = page.pictures.filter((pic) => !floating.has(pic));
	const kept = anchored.filter((pic) => !floating.has(pic) || left.has(pic));
	if (kept.length) anchors.set(page.index, kept);
	else anchors.delete(page.index);
	return footer;
}
