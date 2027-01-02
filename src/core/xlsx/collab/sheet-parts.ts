// The list-shaped parts of a shared sheet (comments, conditional formats, validations, links,
// tables, charts, ink, PivotTables, pictures, shapes, controls, SmartArt) between the model and their shared maps. See
// part-specs.ts and picture-spec.ts for the mapping.
import { formatAddress } from '../address';
import type {
	ChartObject,
	Comment,
	ConditionalFormat,
	DrawingObject,
	ImageObject,
	InkObject,
	Worksheet,
} from '../model';
import {
	type PartIds,
	type PartSpec,
	type KeyedStore,
	type PrefixStore,
	type WriteOptions,
	readKeyed,
	unreadEntries,
	writeKeyed,
} from './keyed';
import {
	chartSpec,
	commentSpec,
	conditionalSpec,
	inkSpec,
	isLateFormat,
	linkSpec,
	replySpec,
	tableSpec,
	validationSpec,
} from './part-specs';
import { pivotShareable } from '../pivot/share-limit';
import { pivotSpec } from './pivot-spec';
import { type PictureMedia, pictureShareable, pictureSpec } from './picture-spec';
import { FormatStore } from './format-store';
import type { ListPart } from './schema';
import { drawingShareState } from '../share/state';
import type { ObjectMedia, SheetFiles } from '../share/asset-share';
import { KIT_LISTS, type KitList } from '../share/drawn';
import { writeViews } from './view-spec';

/** What the sheet's keyed parts need from the binding: item identity and how to write. */
export interface PartHost extends WriteOptions {
	/** Drawings that the kit carries have two values per item (`share/placed-store.ts`). */
	store: <P extends ListPart>(part: P) => P extends KitList ? KeyedStore : PrefixStore;
	ids: (part: ListPart) => PartIds;
	/** The workbook's picture and embedded package bytes by content hash. */
	media: ObjectMedia;
	/** Told about each value a peer wrote that reading left out. */
	refuse?: (part: ListPart, field: string) => void;
	/** Items of this peer that the room was not told of yet: reading leaves them. */
	unsent?: ReadonlySet<unknown>;
	/** Whether the room says nothing about a list: an older release left it. */
	silent?: (part: ListPart) => boolean;
}

/** Whether to write or read a list. */
type Wants = (part: ListPart) => boolean;

type Reply = NonNullable<Comment['replies']>[number];

const repliesOwners = (comments: readonly Comment[]): Map<object, string> => {
	const owner = new Map<object, string>();
	for (const comment of comments)
		for (const reply of comment.replies ?? []) owner.set(reply, formatAddress(comment.address));
	return owner;
};

const allReplies = (comments: readonly Comment[]): Reply[] =>
	comments.flatMap((comment) => comment.replies ?? []);

const inksOf = (sheet: Worksheet): InkObject[] =>
	sheet.drawings.filter((d): d is InkObject => d.kind === 'ink');

/** The floating pictures a room can carry; any other picture stays with its peer. */
const picturesOf = (sheet: Worksheet, media: PictureMedia): ImageObject[] =>
	sheet.drawings.filter((d): d is ImageObject => d.kind === 'image' && pictureShareable(media, d));

const chartsOf = (sheet: Worksheet): ChartObject[] =>
	sheet.drawings.filter((d): d is ChartObject => d.kind === 'chart');

/** The list a format that has no entry yet goes in. */
const formatList = (sheet: Worksheet, format: ConditionalFormat): ListPart =>
	isLateFormat(format, sheet.name) ? 'rules' : 'cf';

/** The one list that both maps of conditional formats are; its items have their keys under `cf`. */
const formatStore = (sheet: Worksheet, { store }: PartHost): FormatStore =>
	new FormatStore(store('cf'), store('rules'), sheet.name);

/** Whether `sheet` has icon rules for `xlsx:rules` that the room has in neither map. */
export const ownsLateFormats = (sheet: Worksheet, { ids }: PartHost): boolean =>
	sheet.conditionalFormats.some(
		(format) =>
			formatList(sheet, format) === 'rules' &&
			!ids('cf').byItem.has(format) &&
			conditionalSpec.encode(format) !== undefined,
	);

/** Reads the conditional formats into `sheet`; returns whether any changed. */
function applyFormats(sheet: Worksheet, host: PartHost): boolean {
	const ids = host.ids('cf');
	const formats = sheet.conditionalFormats;
	// Its own are those the room was not told of, and those of a kind it says nothing about.
	const own = formats.filter(
		(format) =>
			!ids.byItem.has(format) &&
			(host.unsent?.has(format) || host.silent?.(formatList(sheet, format))),
	);
	const next = readKeyed(
		formatStore(sheet, host),
		formats,
		ids,
		conditionalSpec,
		(field) => host.refuse?.('cf', field),
		new Set(own),
	);
	if (next) formats.splice(0, formats.length, ...next);
	return next !== undefined;
}

/** The drawings of a list of the workbook entry that a room can carry, with how it carries them. */
function kitList(part: KitList, host: PartHost, files: SheetFiles) {
	const list = drawingShareState.kit?.lists[part];
	if (!list) return undefined;
	const { media } = host;
	const { sheet } = files;
	const ids = host.ids(part);
	const spec = list.spec({ ...media, files, image: pictureSpec(media), chart: chartSpec });
	const items = sheet.drawings.filter(
		(d) => list.is(d) && (ids.pendingKey(d) !== undefined || spec.encode(d) !== undefined),
	);
	return { items, spec };
}

/** Writes the object lists of `sheet` that `wants` names. */
export function writeSheetParts(sheet: Worksheet, host: PartHost, wants: Wants): void {
	const put = <T extends object>(
		part: ListPart,
		items: () => readonly T[],
		spec: PartSpec<T>,
	): void => {
		if (wants(part)) writeKeyed(host.store(part), items(), host.ids(part), spec, host);
	};
	put('comments', () => sheet.comments, commentSpec);
	put(
		'replies',
		() => allReplies(sheet.comments),
		replySpec(repliesOwners(sheet.comments), new Map()),
	);
	if (wants('cf') || wants('rules')) {
		const formats = host.own
			? sheet.conditionalFormats.filter((format) => wants(formatList(sheet, format)))
			: sheet.conditionalFormats;
		writeKeyed(formatStore(sheet, host), formats, host.ids('cf'), conditionalSpec, host);
	}
	put('dv', () => sheet.dataValidations, validationSpec);
	put('links', () => sheet.hyperlinks, linkSpec);
	put('tables', () => sheet.tables, tableSpec);
	if (wants('views')) writeViews(sheet, host.store('views'), host.ids('tables'), host);
	put('charts', () => chartsOf(sheet), chartSpec);
	put('ink', () => inksOf(sheet), inkSpec);
	put('pivots', () => sheet.pivotTables ?? [], pivotSpec);
	put('pictures', () => picturesOf(sheet, host.media), pictureSpec(host.media));
	const files: SheetFiles = { sheet };
	for (const part of KIT_LISTS) {
		const list = wants(part) ? kitList(part, host, files) : undefined;
		if (!list) continue;
		const store = host.store(part);
		const ids = host.ids(part);
		writeKeyed(store, list.items, ids, list.spec, { ...host, keep: unreadEntries(store, ids) });
	}
}

/**
 * Reads the object lists that `wants` names into `sheet`, in place. Returns whether anything in the
 * sheet changed.
 */
export function applySheetParts(sheet: Worksheet, host: PartHost, wants: Wants): boolean {
	let changed = false;
	const read = <T extends object>(
		part: ListPart,
		list: readonly T[],
		spec: PartSpec<T>,
	): T[] | undefined =>
		wants(part)
			? readKeyed(
					host.store(part),
					list,
					host.ids(part),
					spec,
					// One whose engine or definitions are loading is not left out: the room is read again.
					(field) => drawingShareState.kit?.pending(part) || host.refuse?.(part, field),
					host.unsent,
				)
			: undefined;
	const swap = <T extends object>(
		part: ListPart,
		list: T[],
		spec: PartSpec<T>,
		rebuild: (next: T[]) => void,
	): void => {
		const next = read(part, list, spec);
		if (!next) return;
		rebuild(next);
		changed = true;
	};
	const inPlace =
		<T extends object>(list: T[]) =>
		(next: T[]) =>
			void list.splice(0, list.length, ...next);

	if (wants('comments') || wants('replies')) {
		const owners = repliesOwners(sheet.comments);
		const local = allReplies(sheet.comments);
		const commentsNext = read('comments', sheet.comments, commentSpec);
		if (commentsNext) sheet.comments.splice(0, sheet.comments.length, ...commentsNext);
		const decoded = new Map<object, string>();
		const repliesNext = read('replies', local, replySpec(owners, decoded));
		if (commentsNext || repliesNext) {
			const grouped = new Map<string, Reply[]>();
			for (const reply of repliesNext ?? local) {
				const at = decoded.get(reply) ?? owners.get(reply);
				if (at === undefined) continue;
				const list = grouped.get(at);
				if (list) list.push(reply);
				else grouped.set(at, [reply]);
			}
			const same = (x: Reply[] | undefined, y: Reply[] | undefined): boolean =>
				(x?.length ?? 0) === (y?.length ?? 0) && (x ?? []).every((r, n) => r === y?.[n]);
			sheet.comments.forEach((comment) => {
				const replies = grouped.get(formatAddress(comment.address));
				if (same(replies, comment.replies)) return;
				if (replies) comment.replies = replies;
				else delete comment.replies;
			});
			changed = true;
		}
	}
	if ((wants('cf') || wants('rules')) && applyFormats(sheet, host)) changed = true;
	swap('dv', sheet.dataValidations, validationSpec, inPlace(sheet.dataValidations));
	swap('links', sheet.hyperlinks, linkSpec, inPlace(sheet.hyperlinks));
	// Two added at once can have one id or name: `separateTables` tells them apart after this.
	swap('tables', sheet.tables, tableSpec, inPlace(sheet.tables));
	// Shared drawings keep their slots among the other drawings, in the shared order; extras go last.
	const slots =
		(owned: readonly DrawingObject[]) =>
		(next: DrawingObject[]): void => {
			// One that was only this peer's can be the room's from now on (`PartSpec.twin`).
			const mine = new Set([...owned, ...next]);
			let k = 0;
			const merged: DrawingObject[] = [];
			for (const drawing of sheet.drawings) {
				if (!mine.has(drawing)) merged.push(drawing);
				else if (k < next.length) merged.push(next[k++] as DrawingObject);
			}
			while (k < next.length) merged.push(next[k++] as DrawingObject);
			sheet.drawings.splice(0, sheet.drawings.length, ...merged);
		};
	const charts = chartsOf(sheet);
	swap('charts', charts, chartSpec, slots(charts));
	const inks = inksOf(sheet);
	swap('ink', inks, inkSpec, slots(inks));
	const pictures = picturesOf(sheet, host.media);
	swap('pictures', pictures, pictureSpec(host.media), slots(pictures));
	const files: SheetFiles = { sheet };
	for (const part of KIT_LISTS) {
		const list = wants(part) ? kitList(part, host, files) : undefined;
		if (!list) continue;
		swap(part, list.items, list.spec, slots(list.items));
		host.ids(part).read = true;
	}
	// A PivotTable that cannot be shared stays on this peer; only the shared ones are reconciled.
	const pivots = sheet.pivotTables ?? [];
	const unshared = pivots.filter((pivot) => !pivotShareable(pivot));
	swap(
		'pivots',
		pivots.filter((pivot) => pivotShareable(pivot)),
		pivotSpec,
		(next) => {
			// The room's report replaces an unshared one of the same name; its cells are cells of the
			// sheet and are left as they are.
			const names = new Map(next.map((pivot) => [pivot.name.toLowerCase(), pivot]));
			const kept = unshared.filter((pivot) => {
				const shared = names.get(pivot.name.toLowerCase());
				if (shared && shared.partName === undefined) pivotSpec.adopt?.(shared, pivot);
				return !shared;
			});
			sheet.pivotTables = [...next, ...kept];
		},
	);
	return changed;
}
