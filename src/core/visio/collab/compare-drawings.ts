// What an editor needs to know to show a newer version of the drawing it has open: where its pages
// and shapes are in it, and which pages it has to read and draw again.
import { isSignaturePart } from '../../opc/signature/detection';
import type { DrawingLink } from './drawing-link';
import { DrawingKeys } from './keys';
import { snapshotBranch } from './merge-identity';
import { linkBetween } from './merge-links';
import {
	type DrawingSnapshot,
	type MasterSnapshot,
	type PageSnapshot,
	type ShapeSnapshot,
	snapshotDrawing,
} from './snapshot';

export interface DrawingChanges {
	/** Where what the open drawing has is in the newer version. */
	link: DrawingLink | undefined;
	/**
	 * The ids of the pages to read again, when nothing but the content of pages differs: the rest
	 * of the open drawing still stands. Missing when the whole package has to be read.
	 */
	pages?: string[];
	/** One of them is signed. Such drawings are not combined, so no undo step goes on in it. */
	isSigned?: boolean;
}

/** Compares the open drawing with a newer version; `known` is the link if a merge told it. */
export async function compareDrawings(
	open: Uint8Array,
	newer: Uint8Array,
	known?: DrawingLink | 'same',
): Promise<DrawingChanges> {
	const seed = new DrawingKeys('base');
	seed.seeding = true;
	const before = await snapshotDrawing(open, seed);
	const after = (await snapshotBranch(newer, before, known)).snapshot;
	const pages = isSameAround(before, after) ? changedPages(before, after) : undefined;
	const isSigned = [before, after].some(({ parts }) => [...parts.keys()].some(isSignaturePart));
	return {
		link: linkBetween(before, after),
		...(pages ? { pages } : {}),
		...(isSigned ? { isSigned } : {}),
	};
}

const isSameData = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
	a === b || (!!a && !!b && a.length === b.length && a.every((value, i) => value === b[i]));

/** Properties of the file, which no page shows. */
const isUnseen = (path: string): boolean => path.startsWith('docProps/');

/** Whether everything but the content of the pages is the same. */
function isSameAround(a: DrawingSnapshot, b: DrawingSnapshot): boolean {
	const seen = ({ parts }: DrawingSnapshot) => [...parts.keys()].filter((path) => !isUnseen(path));
	return (
		a.pagesPath === b.pagesPath &&
		a.pagesOpen === b.pagesOpen &&
		a.pages.length === b.pages.length &&
		a.pages.every((page, i) => {
			const now = b.pages[i]!;
			return page.id === now.id && page.key === now.key && page.xml === now.xml;
		}) &&
		a.mastersOpen === b.mastersOpen &&
		a.masters.length === b.masters.length &&
		a.masters.every((master, i) => {
			const now = b.masters[i]!;
			return (
				master.id === now.id &&
				master.xml === now.xml &&
				isSameData(master.part, now.part) &&
				isSameContent(master, now)
			);
		}) &&
		a.media.length === b.media.length &&
		a.media.every((item, i) => item.path === b.media[i]!.path && item.hash === b.media[i]!.hash) &&
		seen(a).length === seen(b).length &&
		seen(a).every((path) => isSameData(a.parts.get(path), b.parts.get(path)))
	);
}

const changedPages = (a: DrawingSnapshot, b: DrawingSnapshot): string[] =>
	a.pages
		.filter((page, i) => page.shell !== b.pages[i]!.shell || !isSameContent(page, b.pages[i]!))
		.map(({ id }) => id);

function isSameContent(
	a: PageSnapshot | MasterSnapshot,
	b: PageSnapshot | MasterSnapshot,
): boolean {
	return (
		(a.rels ?? '') === (b.rels ?? '') &&
		a.shapes.length === b.shapes.length &&
		a.connects.length === b.connects.length &&
		a.shapes.every((shape, i) => isSameShape(shape, b.shapes[i]!)) &&
		JSON.stringify(a.connects) === JSON.stringify(b.connects)
	);
}

const isSameShape = (a: ShapeSnapshot, b: ShapeSnapshot): boolean =>
	a.id === b.id &&
	a.key === b.key &&
	a.parent === b.parent &&
	a.open === b.open &&
	a.pieces.length === b.pieces.length &&
	a.pieces.every(({ path, text }, i) => path === b.pieces[i]!.path && text === b.pieces[i]!.text);
