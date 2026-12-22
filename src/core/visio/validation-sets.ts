import { relatedSheets, type RulePage, type RuleShape } from './validation-scope';
import type { VisioConnection } from './model';
import { unproven } from './validation-values';

/**
 * The sets of shapes behind GLUEDSHAPES, CONNECTEDSHAPES, CONTAINERMEMBERS, LISTMEMBERS,
 * PARENTCONTAINERS and CALLOUTS. Directions are those of "Introduction to Validation Rules":
 * https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2010/ff847470(v=office.14)
 */

/** Role(): 0 element, 1 connector, 2 container or list, 4 callout. */
export function shapeRole(shape: RuleShape): number {
	const { structure } = shape;
	if (structure === 'Container' || structure === 'List') return 2;
	if (structure === 'Callout') return 4;
	// The parts of a container carry these.
	if (structure !== '' && structure !== '0' && structure !== 'Heading')
		return unproven('msvStructureType');
	// ObjType 2 is a shape Visio routes: a dynamic connector, or any line set to be routable.
	return shape.oneD && (shape.objType & 2) !== 0 ? 1 : 0;
}

interface LineGlue {
	line: RuleShape;
	begin?: RuleShape;
	end?: RuleShape;
}
/** The glue of a page, by shape. Shapes in `unclear` have glue that cannot be read for certain. */
interface PageGlue {
	lines: Map<RuleShape, LineGlue>;
	/** Lines glued to a 2-D shape, and connectors that begin at a point of a plain line. */
	at: Map<RuleShape, Set<LineGlue>>;
	/** 2-D shapes glued to 2-D shapes: from the one that moves to the one it follows. */
	outgoing: Map<RuleShape, Set<RuleShape>>;
	incoming: Map<RuleShape, Set<RuleShape>>;
	unclear: Set<RuleShape>;
}
const glueOfPage = new WeakMap<RulePage, PageGlue>();

/** The pin of a 2-D shape glued to a connection point of another, as Visio saves it. */
const PIN_GLUE =
	/^PNT[XY]\(LOCTOPAR\(PNT\(Sheet\.(\d{1,10})!Connections\.X\d{1,5},Sheet\.\1!Connections\.Y\d{1,5}\),Sheet\.\1!EventXFMod,EventXFMod\)\)(?:[+-][\d.]{1,32}DL)?$/;

function hasAncestor(shape: RuleShape, id: string): boolean {
	for (let parent = shape.parent; parent; parent = parent.parent) if (parent.id === id) return true;
	return false;
}

/**
 * A connector that begins at a connection point of a plain line. Visio counts it as coming in to
 * that line, although it begins there, and does not name the line among the connector's 2-D shapes
 * (`Rail` and `ConnTap` of `validation-rules-native.vsdx`); the line is one of the connector's
 * outgoing 1-D shapes. Other glue between lines was not seen.
 */
const tapsLine = (from: RuleShape, to: RuleShape, connection: VisioConnection): boolean =>
	from !== to &&
	/^Connections\.X\d+$/.test(connection.toCell ?? '') &&
	from.structure === '' &&
	to.structure === '' &&
	(from.objType & 2) !== 0 &&
	(to.objType & 2) === 0;

function readGlue(page: RulePage): PageGlue {
	const cached = glueOfPage.get(page);
	if (cached) return cached;
	const glue: PageGlue = {
		lines: new Map(),
		at: new Map(),
		outgoing: new Map(),
		incoming: new Map(),
		unclear: new Set(),
	};
	glueOfPage.set(page, glue);
	const put = <T>(map: Map<RuleShape, Set<T>>, key: RuleShape, value: T) => {
		const set = map.get(key);
		if (set) set.add(value);
		else map.set(key, new Set([value]));
	};
	for (const connection of page.connections) {
		const from = page.shapes.get(connection.fromShapeId),
			to = page.shapes.get(connection.toShapeId);
		const side =
			connection.fromCell === 'BeginX' ? 'begin' : connection.fromCell === 'EndX' ? 'end' : '';
		const line = from && (glue.lines.get(from) ?? { line: from });
		if (
			!from ||
			!to ||
			!line ||
			!from.oneD ||
			(to.oneD && !(side === 'begin' && tapsLine(from, to, connection))) ||
			!side ||
			line[side]
		) {
			if (from) glue.unclear.add(from);
			if (to) glue.unclear.add(to);
			continue;
		}
		line[side] = to;
		glue.lines.set(from, line);
		put(glue.at, to, line);
	}
	// A line that is glued itself and has a connector glued to it was not recorded.
	for (const line of glue.lines.keys()) {
		const taps = glue.at.get(line);
		if (!taps) continue;
		glue.unclear.add(line);
		for (const tap of taps) glue.unclear.add(tap.line);
	}
	for (const shape of page.shapes.values()) {
		if (shape.oneD) continue;
		for (const formula of shape.follows) {
			const target = PIN_GLUE.exec(formula)?.[1];
			const to = target === undefined ? undefined : page.shapes.get(target);
			if (to && !to.oneD && to !== shape && !shape.attributes.has('MasterShape')) {
				put(glue.outgoing, shape, to);
				put(glue.incoming, to, shape);
				continue;
			}
			// The parts of a group are placed by the group: `Sheet.17!Width*0.5`. Those of a master
			// keep the master's own sheet numbers, so only a point of another shape is glue there.
			const named = [...formula.matchAll(/Sheet\.(\d{1,10})!/gi)].map((match) => match[1]!);
			if (
				!/PNT/i.test(formula) &&
				(shape.attributes.has('MasterShape') || named.every((id) => hasAncestor(shape, id)))
			)
				continue;
			glue.unclear.add(shape);
			for (const id of named) {
				const other = page.shapes.get(id);
				if (other) glue.unclear.add(other);
			}
		}
	}
	return glue;
}

/** The glue of a shape, as work: how many lines and shapes its sets are picked from. */
export function glueCount(shape: RuleShape): number {
	const glue = readGlue(shape.page);
	return (
		(glue.at.get(shape)?.size ?? 0) +
		(glue.incoming.get(shape)?.size ?? 0) +
		(glue.outgoing.get(shape)?.size ?? 0)
	);
}

/** GluedShapes(): 0 all, 1 incoming and 2 outgoing lines; 3 all, 4 incoming and 5 outgoing 2-D shapes. */
export function gluedShapes(shape: RuleShape, direction: number): RuleShape[] {
	const glue = readGlue(shape.page);
	if (glue.unclear.has(shape)) return unproven('GLUEDSHAPES');
	const incoming = direction === 1 || direction === 4,
		outgoing = direction === 2 || direction === 5;
	if (direction < 3) {
		// A connector that begins at a plain line has that line as an outgoing one.
		const tapped = incoming ? undefined : glue.lines.get(shape)?.begin;
		const lines = [...(glue.at.get(shape) ?? [])]
			.filter(
				(line) =>
					(!incoming && !outgoing) ||
					(incoming && (shape.oneD || line.end === shape)) ||
					(outgoing && !shape.oneD && line.begin === shape),
			)
			.map((line) => line.line);
		return tapped?.oneD ? [...lines, tapped] : lines;
	}
	if (shape.oneD) {
		const line = glue.lines.get(shape);
		return [
			...new Set(
				[outgoing ? undefined : line?.begin, incoming ? undefined : line?.end].filter(
					(end): end is RuleShape => end !== undefined && !end.oneD,
				),
			),
		];
	}
	return [
		...new Set([
			...(outgoing ? [] : (glue.incoming.get(shape) ?? [])),
			...(incoming ? [] : (glue.outgoing.get(shape) ?? [])),
		]),
	];
}

/** ConnectedShapes(): 0 all, 1 incoming, 2 outgoing; the shapes at the far end of connectors. */
export function connectedShapes(shape: RuleShape, direction: number): RuleShape[] {
	const glue = readGlue(shape.page);
	if (glue.unclear.has(shape)) return unproven('CONNECTEDSHAPES');
	const found = new Set<RuleShape>();
	for (const { line, begin, end } of glue.at.get(shape) ?? []) {
		if (shapeRole(line) !== 1) continue;
		if (glue.unclear.has(line)) return unproven('CONNECTEDSHAPES');
		if (!begin || !end) continue;
		if (end === shape && direction !== 2) found.add(begin);
		if (begin === shape && direction !== (shape.oneD ? 2 : 1)) found.add(end);
	}
	return [...found];
}

const RELATED = {
	CONTAINERMEMBERS: { own: 'Container', kind: 1, other: undefined, back: 4 },
	LISTMEMBERS: { own: 'List', kind: 2, other: undefined, back: 5 },
	PARENTCONTAINERS: { own: undefined, kind: 4, other: 'Container', back: 1 },
	CALLOUTS: { own: undefined, kind: 3, other: 'Callout', back: 6 },
} as const;
export type RelatedShapesFunction = keyof typeof RELATED;
export const isRelatedShapesFunction = (name: string): name is RelatedShapesFunction =>
	Object.hasOwn(RELATED, name);

export const relatedCount = (shape: RuleShape, name: RelatedShapesFunction): number =>
	relatedSheets(shape, RELATED[name].kind)?.size ?? 0;

/**
 * Members, containers and callouts, from the Relationships cells. Both shapes must name each
 * other: files of other writers disagree about the numbers, so one side alone proves nothing.
 */
export function relatedShapes(shape: RuleShape, name: RelatedShapesFunction): RuleShape[] {
	const { own, kind, other, back } = RELATED[name];
	if (shape.structure === undefined) return unproven(name);
	const ids = relatedSheets(shape, kind);
	if (!ids) return unproven(name);
	if (own !== undefined && shape.structure !== own)
		// Only a container has members. Others that list some were written by another rule.
		return ids.size ? unproven(name) : [];
	return [...ids].map((id) => {
		const related = shape.page.shapes.get(id);
		if (
			!related ||
			(other !== undefined && related.structure !== other) ||
			!relatedSheets(related, back)?.has(shape.id)
		)
			return unproven(name);
		return related;
	});
}
