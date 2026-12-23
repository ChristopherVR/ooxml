import { sharedWeakMap } from '../../../opc/shared-state';

// Snapshots can outlive a session. Identify the room without retaining its writer or Y.Doc.
const rooms = sharedWeakMap<object, object>('pptx.textMediaRooms.v1');

export function textMediaRoom(writer: object): object {
	let room = rooms.get(writer);
	if (!room) rooms.set(writer, (room = {}));
	return room;
}

/** Writer provenance of a hydrated text attribute, local to the collaboration room. */
interface TextMediaSource {
	readonly room: object;
	readonly display: string;
	readonly wire: string;
}

// A style (or another rich-text attribute) can survive even when its run is split,
// moved, or rebuilt with new text. Keep the source on the object that owns the URL.
// A symbol survives style spreads but stays out of JSON, OOXML, and the Y.Text schema.
const SOURCE: unique symbol = Symbol.for('ooxml-core.pptx.textMediaSource') as never;
type Marked = { [SOURCE]?: ReadonlyMap<string, TextMediaSource> };

export function markTextMediaSource(
	owner: object,
	key: string,
	room: object,
	display: string,
	wire: string,
): void {
	const marked = owner as Marked;
	let fields = marked[SOURCE] as Map<string, TextMediaSource> | undefined;
	if (!fields) marked[SOURCE] = fields = new Map();
	fields.set(key, { room, display, wire });
}

export function textMediaSource(
	owner: object,
	key: string,
	display: string,
	room?: object,
): string | undefined {
	const source = (owner as Marked)[SOURCE]?.get(key);
	return source && source.display === display && (room === undefined || source.room === room)
		? source.wire
		: undefined;
}

/** History deep-clones the model; the read-only provenance belongs to the clone too. */
export function copyTextMediaSources(from: object, to: object): void {
	const sources = (from as Marked)[SOURCE];
	if (sources) (to as Marked)[SOURCE] = sources;
}
