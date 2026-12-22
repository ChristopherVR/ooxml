/**
 * A random session of three people editing one deck, with changes that arrive late and edits made
 * while nothing can be published. Reports what went missing, came back or is there twice. With
 * `serial`, everyone has the room's latest state when they publish, so nothing may be lost at all.
 * Without it, what one Yjs value holds (a table, a moved shape) goes to its last writer: `ordered`
 * delivers late but in order, as a server does, and neither flag delivers in any order, where Yjs
 * shows a deletion before the write that replaces what it deleted.
 */
import { isDeepStrictEqual } from 'node:util';

import type { PptxSlide } from 'ooxml-core/pptx';
import { REMOTE_EDIT_DROPPED } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import * as Y from 'yjs';

import type { RoomBaseline } from '../collaboration-reconcile';
import {
	createRoomBaseline,
	LOCAL_SYNC_ORIGIN,
	reconcileSlidesInYDoc,
} from '../collaboration-reconcile';
import { observeYDocSlides, readSlidesFromYDoc } from '../collaboration-sync';
import type { CollaborationHistory } from './collaboration-history';
import { createCollaborationHistory } from './collaboration-history';

export const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};

/** What a binding puts together, so another version of it can run the same sessions. */
export interface Engine {
	baseline: () => Pick<RoomBaseline, 'adopt' | 'publish'>;
	reconcile: typeof reconcileSlidesInYDoc;
	history: (doc: Y.Doc) => CollaborationHistory;
}
export const current: Engine = {
	baseline: createRoomBaseline,
	reconcile: reconcileSlidesInYDoc,
	history: (doc) => createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN, factories),
};

export interface Mix {
	serial?: boolean;
	ordered?: boolean;
	moves?: boolean;
	group?: boolean;
	/** Columns and categories come and go. */
	columns?: boolean;
	undo?: boolean;
	steps?: number;
}
export interface Outcome {
	lost: string[];
	bad: string[];
}

interface Shape {
	id: string;
	type: string;
	x: number;
	text?: string;
	textSegments?: { text: string; style: object; isParagraphBreak?: boolean }[];
	altText?: string;
	children?: Shape[];
	tableData?: { columnWidths: number[]; rows: { cells: { text: string }[] }[] };
	chartData?: { title: string; categories: string[]; series: { name: string; values: number[] }[] };
}
interface Page {
	id: string;
	elements: Shape[];
	notes?: string;
	name?: string;
	sectionName?: string;
	comments?: { id: string; text: string }[];
	warnings?: { code: string; message: string; elementId?: string }[];
}

/** As the room holds it: a notice about this person's own change is not shared. */
const withoutNotices = (slides: readonly Page[]): Page[] =>
	slides.map(({ warnings: _warnings, ...slide }) => slide);

/** As the room holds it, with every other warning: only its author reads that a change was not kept. */
const asShared = (slides: readonly Page[]): Page[] =>
	slides.map(({ warnings, ...slide }) => {
		const others = warnings?.filter(({ code }) => code !== REMOTE_EDIT_DROPPED) ?? [];
		return others.length > 0 ? { ...slide, warnings: others } : slide;
	});

/** Equal as written to a file: without empty fields, in any field order. */
const deepEqual = (a: unknown, b: unknown): boolean =>
	isDeepStrictEqual(JSON.parse(JSON.stringify(a)), JSON.parse(JSON.stringify(b)));

const pages = (slides: readonly PptxSlide[]): Page[] => slides as unknown as Page[];
const models = (slides: readonly Page[]): PptxSlide[] => slides as unknown as PptxSlide[];

const setText = (shape: Shape, text: string): void => {
	shape.text = text;
	shape.textSegments = text
		.split('\n')
		.flatMap((line, index) => [
			...(index > 0 ? [{ text: '', style: {}, isParagraphBreak: true }] : []),
			{ text: line, style: {} },
		]);
};
const textBox = (id: string): Shape => {
	const shape: Shape = { id, type: 'text', x: 0 };
	setText(shape, id);
	return shape;
};
const ROWS = ['r1', 'r2', 'r3'];
const page = (id: string): Page => ({
	id,
	elements: [
		...['a', 'b', 'c', 'd'].map((name) => textBox(id + name)),
		{
			id: `${id}table`,
			type: 'table',
			x: 0,
			tableData: {
				columnWidths: [0.25, 0.25, 0.25, 0.25],
				// The headings and names say which column a cell belongs to, whatever comes beside it.
				rows: [
					{ cells: ['', '0', '1', '2'].map((text) => ({ text })) },
					...ROWS.map((name) => ({ cells: [name, '', '', ''].map((text) => ({ text })) })),
				],
			},
		},
		{
			id: `${id}chart`,
			type: 'chart',
			x: 0,
			chartData: {
				title: '',
				categories: ['0', '1', '2'],
				series: [{ name: 'S', values: [0, 0, 0] }],
			},
		},
	],
});

/** Puts a new item in a random place, takes out one that was put in before, or does both. */
function changeItems(
	names: readonly string[],
	value: number,
	below: (count: number) => number,
	splice: (at: number, remove: number, added: string[]) => void,
): void {
	const extra = names.findIndex((name) => name.startsWith('new'));
	const kind = extra >= 0 ? below(3) : 2;
	if (kind < 2) {
		splice(extra, 1, []);
	}
	if (kind > 0) {
		splice(below(names.length + (kind === 2 ? 1 : 0)), 0, [`new${value}`]);
	}
}

/** Every shape of a slide by id, in and out of groups. */
const shapesOf = (items: readonly Shape[]): Shape[] =>
	items.flatMap((item) => [item, ...shapesOf(item.children ?? [])]);

function randomOf(seed: number): () => number {
	let state = seed | 0;
	return () => {
		state = (state + 0x6d2b79f5) | 0;
		let mixed = Math.imul(state ^ (state >>> 15), 1 | state);
		mixed = (mixed + Math.imul(mixed ^ (mixed >>> 7), 61 | mixed)) ^ mixed;
		return ((mixed ^ (mixed >>> 14)) >>> 0) / 4294967296;
	};
}

class Person {
	readonly doc = new Y.Doc();
	readonly inbox: Uint8Array[] = [];
	shown: Page[];
	canWrite = true;
	/** What was edited and not published yet, and what of it a notice said was not kept. */
	readonly open = new Set<string>();
	readonly excused = new Set<string>();
	private readonly told = new Set<string>();
	readonly history: CollaborationHistory;
	private readonly baseline;

	constructor(
		readonly index: number,
		seed: Uint8Array,
		private readonly engine: Engine,
		private readonly serial: boolean,
		private readonly ordered: boolean,
	) {
		this.doc.clientID = 100 + index;
		Y.applyUpdate(this.doc, seed, 'remote');
		this.baseline = engine.baseline();
		const room = readSlidesFromYDoc(this.doc);
		this.baseline.adopt(room);
		this.shown = pages(room);
		this.history = engine.history(this.doc);
		observeYDocSlides(this.doc, (_events, transaction) => {
			if (transaction?.origin !== LOCAL_SYNC_ORIGIN) {
				const now = readSlidesFromYDoc(this.doc);
				this.shown = pages(this.baseline.adopt(now)(models(this.shown)));
				this.readNotices();
			}
		});
	}

	private readNotices(): void {
		for (const slide of this.shown) {
			for (const { code, message, elementId } of slide.warnings ?? []) {
				if (code === REMOTE_EDIT_DROPPED && !this.told.has(message)) {
					this.told.add(message);
					const start = `${slide.id}/${elementId} `;
					[...this.open]
						.filter((key) => key.startsWith(start))
						.forEach((key) => this.excused.add(key));
				}
			}
		}
	}

	receive(random: () => number, count: number): void {
		for (let i = 0; i < count && this.inbox.length > 0; i++) {
			const [update] = this.inbox.splice(
				this.ordered ? 0 : Math.floor(random() * this.inbox.length),
				1,
			);
			Y.applyUpdate(this.doc, update!, 'remote');
		}
	}

	publish(): boolean {
		if (!this.canWrite) {
			return false;
		}
		if (this.serial) {
			this.receive(() => 0, Number.POSITIVE_INFINITY);
		}
		const slides = models(this.shown);
		const written = this.baseline.publish(slides, () =>
			this.engine.reconcile(slides, this.doc, factories),
		);
		if (written) {
			this.open.clear();
		}
		return written;
	}
}

/** One seeded session; the same seed gives the same one. */
export function runSession(seed: number, mix: Mix, engine: Engine = current): Outcome {
	const random = randomOf(seed);
	const below = (count: number): number => Math.floor(random() * count);
	const first = new Y.Doc();
	first.clientID = 1;
	reconcileSlidesInYDoc(models(['s1', 's2', 's3'].map(page)), first, factories);
	const update = Y.encodeStateAsUpdate(first);
	const people = [0, 1, 2].map(
		(index) => new Person(index, update, engine, !!mix.serial, !!(mix.serial || mix.ordered)),
	);
	for (const person of people) {
		person.doc.on('update', (change: Uint8Array, origin: unknown) => {
			if (origin !== 'remote') {
				people.filter((other) => other !== person).forEach((other) => other.inbox.push(change));
			}
		});
	}

	/** What must be there at the end: a check on the last deck, by a name that the next edit reuses. */
	const wanted = new Map<
		string,
		(deck: Map<string, Map<string, Shape>>, byId: Map<string, Page>) => boolean
	>();
	const deleted = new Set<string>();
	const tokens: string[] = [];
	const want = (key: string, page: string, id: string, holds: (shape: Shape) => boolean): void => {
		wanted.set(key, (deck) => {
			const shape = deck.get(page)?.get(id);
			return shape === undefined || holds(shape);
		});
	};

	const edit = (person: Person, value: number): void => {
		const wantOwn: typeof want = (key, ...rest) => {
			want(key, ...rest);
			people.forEach((other) => {
				other.open.delete(key);
				other.excused.delete(key);
			});
			person.open.add(key);
		};
		const deck = structuredClone(person.shown);
		const slide = deck[below(deck.length)];
		const all = slide && shapesOf(slide.elements);
		const shape = all?.[below(all.length)];
		person.shown = deck;
		if (!slide || !shape) {
			return;
		}
		const key = `${slide.id}/${shape.id}`;
		const pick = random();
		const spot = slide.elements.indexOf(shape);
		if (pick < 0.3) {
			const { tableData, chartData } = shape;
			if (tableData) {
				const heads = tableData.rows[0]!.cells.map((cell) => cell.text);
				const kind = random();
				if (kind < 0.3 && !mix.columns) {
					const names = tableData.rows.slice(1).map((row) => row.cells[0]!.text);
					changeItems(names, value, below, (at, remove, added) => {
						// Half of them say the same as another row but for the name.
						const like = below(2) === 0 ? tableData.rows[1 + below(names.length)] : undefined;
						const rows = added.map((name) => ({
							cells: heads.map((_head, column) => ({
								text: column === 0 ? name : (like?.cells[column]?.text ?? ''),
							})),
						}));
						const gone = tableData.rows.splice(at + 1, remove, ...rows);
						gone.forEach((row) => deleted.add(`${key} ${row.cells[0]!.text}`));
						added.forEach((name) =>
							wantOwn(
								`${key} ${name}`,
								slide.id,
								shape.id,
								({ tableData: now }) =>
									deleted.has(`${key} ${name}`) ||
									now!.rows.some((row) => row.cells.some((cell) => cell.text === name)),
							),
						);
					});
				} else if (kind < 0.3) {
					// Only one person changes the columns: two who do keep one of the tables.
					if (person.index === 0) {
						changeItems(heads, value, below, (at, remove, added) => {
							tableData.columnWidths.splice(at, remove, ...added.map(() => 0.25));
							tableData.rows.forEach((row, index) =>
								row.cells.splice(
									at,
									remove,
									...added.map((text) => ({ text: index === 0 ? text : '' })),
								),
							);
						});
					}
				} else {
					const name = ROWS[below(3)]!;
					const rowOf = (table: NonNullable<Shape['tableData']>) =>
						table.rows.find((row) => row.cells.some((cell) => cell.text === name));
					// Three columns, one for each person.
					const column = heads.indexOf(String(person.index));
					rowOf(tableData)!.cells[column]!.text = `c${value}`;
					wantOwn(
						`${key} cell ${name}.${person.index}`,
						slide.id,
						shape.id,
						({ tableData: now }) => {
							const place = now!.rows[0]!.cells.findIndex(
								(cell) => cell.text === String(person.index),
							);
							return rowOf(now!)?.cells[place]!.text === `c${value}`;
						},
					);
				}
			} else if (chartData) {
				const { categories, series } = chartData;
				if (mix.columns && person.index === 0 && random() < 0.4) {
					changeItems(categories, value, below, (at, remove, added) => {
						categories.splice(at, remove, ...added);
						series[0]!.values.splice(at, remove, ...added.map(() => 0));
					});
				} else {
					series[0]!.values[categories.indexOf(String(person.index))] = value;
					wantOwn(
						`${key} value ${person.index}`,
						slide.id,
						shape.id,
						({ chartData: now }) =>
							now!.series[0]!.values[now!.categories.indexOf(String(person.index))] === value,
					);
				}
			} else if (shape.text !== undefined) {
				if (random() < 0.3) {
					// Paragraphs come and go: one somebody typed in is not taken out here.
					const lines = shape.text.split('\n');
					changeItems(
						lines.slice(1).map((line) => (line.includes('<') ? '' : line)),
						value,
						below,
						(at, remove, added) => lines.splice(at + 1, remove, ...added),
					);
					setText(shape, lines.join('\n'));
					return;
				}
				const token = `<${person.index}:${value}>`;
				const at = [0, /^[^<]*/u.exec(shape.text)![0].length, shape.text.length][person.index]!;
				setText(shape, shape.text.slice(0, at) + token + shape.text.slice(at));
				tokens.push(token);
				wantOwn(`${key} ${token}`, slide.id, shape.id, (now) => now.text!.includes(token));
			}
		} else if (pick < 0.38) {
			shape.altText = `alt${value}`;
			// Everyone writes this one, so only the last writer could be checked.
		} else if (pick < 0.46) {
			const comment = { id: `c${person.index}.${value}`, text: 'comment' };
			slide.comments = [...(slide.comments ?? []), comment];
			wanted.set(`${slide.id} comment ${comment.id}`, (_shapes, byId) =>
				(byId.get(slide.id)?.comments ?? [comment]).some((item) => item.id === comment.id),
			);
		} else if (pick < 0.54) {
			const field = (['notes', 'name', 'sectionName'] as const)[person.index]!;
			slide[field] = `v${value}`;
			wanted.set(`${slide.id} ${field}`, (_shapes, byId) => {
				const now = byId.get(slide.id);
				return now === undefined || now[field] === `v${value}`;
			});
		} else if (pick < 0.64) {
			const id = `n${person.index}.${value}`;
			slide.elements.splice(below(slide.elements.length + 1), 0, textBox(id));
			wanted.set(`${slide.id}/${id} added`, (shapes) => {
				const now = shapes.get(slide.id);
				return now === undefined || deleted.has(`${slide.id}/${id}`) || now.has(id);
			});
		} else if (pick < 0.7 && spot >= 0) {
			slide.elements.splice(spot, 1);
			shapesOf([shape]).forEach((item) => deleted.add(`${slide.id}/${item.id}`));
		} else if (pick < 0.74) {
			const id = `copy${person.index}.${value}`;
			deck.splice(deck.indexOf(slide) + 1, 0, { ...structuredClone(slide), id });
			wanted.set(`${id} copied`, (_shapes, byId) => byId.has(id) || deleted.has(id));
		} else if (pick < 0.76 && deck.length > 2) {
			deck.splice(deck.indexOf(slide), 1);
			deleted.add(slide.id);
		} else if (mix.moves && pick < 0.88) {
			if (random() < 0.5) {
				deck.splice(deck.indexOf(slide), 1);
				deck.splice(below(deck.length + 1), 0, slide);
			} else if (spot >= 0) {
				slide.elements.splice(spot, 1);
				slide.elements.splice(below(slide.elements.length + 1), 0, shape);
			}
		} else if (mix.group) {
			const group = slide.elements.find((item) => item.children);
			if (group) {
				// Two people grouping at once can leave a shape here and beside the group. Taking the group
				// apart would put the same id in the list twice, of which the room keeps one.
				const beside = new Set(slide.elements.map((item) => item.id));
				const inner = group
					.children!.filter((item) => !beside.has(item.id))
					.map((item) => ({ ...item, x: item.x + group.x }));
				slide.elements.splice(slide.elements.indexOf(group), 1, ...inner);
			} else if (slide.elements.length > 1) {
				const at = below(slide.elements.length - 1);
				const pair = slide.elements.slice(at, at + 2);
				const x = Math.min(...pair.map((item) => item.x)) + 5;
				const children = pair.map((item) => ({ ...item, x: item.x - x }));
				slide.elements.splice(at, 2, {
					id: `g${person.index}.${value}`,
					type: 'group',
					x,
					children,
				});
			}
		}
	};

	const steps = mix.steps ?? 60;
	for (let step = 1; step <= steps; step++) {
		const person = people[below(3)]!;
		const pick = random();
		if (pick < 0.12) {
			person.receive(random, 1 + below(4));
		} else if (pick < 0.16) {
			person.canWrite = !person.canWrite;
		} else if (pick < 0.26) {
			person.publish();
		} else if (mix.undo && pick < 0.4) {
			if (person.canWrite) {
				person.publish();
				if (random() < 0.65) {
					person.history.undo();
				} else {
					person.history.redo();
				}
			}
		} else {
			if (random() < 0.7) {
				person.history.stopCapturing();
			}
			edit(person, step);
			if (random() < 0.6) {
				person.publish();
			}
		}
	}

	const bad: string[] = [];
	let rounds = 0;
	for (let busy = true; busy; rounds++) {
		busy = false;
		for (const person of people) {
			person.canWrite = true;
			busy = person.inbox.length > 0 || busy;
			person.receive(random, Number.POSITIVE_INFINITY);
			busy = person.publish() || busy;
		}
		if (rounds > 40) {
			bad.push('endless');
			break;
		}
	}

	const result = asShared(pages(readSlidesFromYDoc(people[0]!.doc)));
	const told = new Set<string>();
	for (const person of people) {
		const read = pages(readSlidesFromYDoc(person.doc));
		if (!deepEqual(asShared(read), result)) {
			bad.push('diverged');
		}
		for (const { code, message } of read.flatMap((slide) => slide.warnings ?? [])) {
			if (code === REMOTE_EDIT_DROPPED) {
				if (told.has(message)) {
					bad.push(`two people told: ${message}`);
				}
				told.add(message);
			}
		}
		if (!deepEqual(withoutNotices(person.shown), result)) {
			bad.push(`screen of ${person.index}`);
		}
		person.history.destroy();
	}
	const byId = new Map(result.map((item) => [item.id, item]));
	const shapes = new Map<string, Map<string, Shape>>();
	for (const item of result) {
		const inner = shapesOf(item.elements);
		shapes.set(item.id, new Map(inner.map((shape) => [shape.id, shape])));
		if (shapes.get(item.id)!.size !== inner.length) {
			bad.push(`twice in ${item.id}`);
		}
		for (const shape of inner) {
			if (shape.type === 'table' ? !shape.tableData : shape.type === 'chart' && !shape.chartData) {
				bad.push(`emptied ${item.id}/${shape.id}`);
			}
		}
		for (const token of tokens) {
			if (inner.some((shape) => (shape.text ?? '').split(token).length > 2)) {
				bad.push(`doubled ${token}`);
			}
		}
		if (!mix.undo) {
			for (const { id } of inner) {
				if (deleted.has(`${item.id}/${id}`)) {
					bad.push(`returned ${item.id}/${id}`);
				}
			}
		}
	}
	if (byId.size !== result.length) {
		bad.push('slide twice');
	}
	if (mix.undo) {
		return { lost: [], bad };
	}
	const lost = [...wanted].flatMap(([name, holds]) =>
		holds(shapes, byId) || people.some((person) => person.excused.has(name)) ? [] : [name],
	);
	return { lost, bad };
}
