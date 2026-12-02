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
}

const BAND = 0.12;
const key = (line: Line) => line.text.replace(/\d+/g, '#').replace(/\s+/g, ' ').trim();
const picKey = (pic: PictureBlock & { x: number }) =>
	`${Math.round(pic.x / 4)}:${Math.round(pic.top / 4)}:${Math.round(pic.width / 4)}:${Math.round(pic.height / 4)}:${pic.data.byteLength}`;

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
	const lineKey = (line: Line) => `${key(line)}@${Math.round(line.baseline / 6)}`;
	for (const kind of ['header', 'footer'] as const) {
		const inBand = (line: Line, page: (typeof pages)[number]) =>
			kind === 'header'
				? line.bottom < page.height * BAND || picturePageNumber(line, page)
				: line.top > page.height * (1 - BAND);
		const counts = new Map<string, Set<number>>();
		pages.forEach((page, index) => {
			for (const line of page.lines) {
				if (!inBand(line, page)) continue;
				const id = lineKey(line);
				const entry = counts.get(id) ?? new Set<number>();
				entry.add(index);
				counts.set(id, entry);
			}
		});
		const repeated = new Set(
			[...counts].filter(([, entry]) => entry.size >= needed).map(([id]) => id),
		);
		if (!repeated.size) continue;
		let story: Line[] | undefined;
		let height = 0;
		pages.forEach((page) => {
			const taken = page.lines.filter((line) => inBand(line, page) && repeated.has(lineKey(line)));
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
