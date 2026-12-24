// Layers are numbered anew when one is deleted, so a merge tells them apart by rows of its own.
import type { Side } from './merge-model';
import type { Piece } from './pieces';
import { setAttr } from './read-shapes';
import { attrOf, openOf } from './scan';

interface Layers {
	/** The pieces, with each layer under its row. */
	pieces: Piece[];
	/** Row by the number in the file. */
	rows: Map<string, string>;
	/** Rows of the layers that the opened file does not have, by name. */
	added: Map<string, string>;
}

/**
 * A layer is the one with its name in the opened file (`known`: names by row) or, when none was
 * deleted, the one with its number. One that both versions added under one name is one layer
 * (`others`: rows by name).
 */
export function stableLayers(
	side: Side,
	pieces: readonly Piece[],
	known: ReadonlyMap<string, string> | undefined,
	others: ReadonlyMap<string, string> | undefined,
): Layers {
	const layers = pieces.filter((piece) => /^s\/Layer\/r\/[^/]+$/.test(piece.path));
	const indexOf = (path: string): string => path.slice(path.lastIndexOf('/') + 1);
	const nameOf = (path: string): string => {
		const cell = pieces.find((piece) => piece.path === `${path}/c/Name`);
		return (cell && attrOf(openOf(cell.text), 'V')) ?? '';
	};
	const given = new Map<string, string>();
	const free = new Map(known);
	for (const { path } of layers) {
		const name = nameOf(path);
		const row = [...free].find(([, other]) => other === name)?.[0];
		if (row === undefined) continue;
		given.set(path, row);
		free.delete(row);
	}
	const added = new Map<string, string>();
	for (const { path } of layers) {
		if (given.has(path)) continue;
		const index = indexOf(path);
		const name = nameOf(path);
		let row = known ? undefined : index;
		if (known && layers.length >= known.size && free.has(index)) row = index;
		row ??= others?.get(name) ?? `${side}-${index}`;
		free.delete(row);
		given.set(path, row);
		if (known && !known.has(row)) added.set(name, row);
	}
	const moved = (path: string): string => {
		const layer = /^s\/Layer\/r\/[^/]+/.exec(path)?.[0];
		const row = layer === undefined ? undefined : given.get(layer);
		return row === undefined ? path : `s/Layer/r/${row}${path.slice(layer!.length)}`;
	};
	return {
		pieces: pieces.map((piece) => ({
			...piece,
			path: moved(piece.path),
			parent: moved(piece.parent),
			// The number is given anew when the layers are written.
			text: given.has(piece.path) ? setAttr(piece.text, 'IX', '') : piece.text,
		})),
		rows: new Map([...given].map(([path, row]) => [indexOf(path), row])),
		added,
	};
}
