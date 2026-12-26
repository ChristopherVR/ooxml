// What the plain values of a table, a row and a cell may hold when they come from a co-author's
// editor. Values that a save checks itself (validate-structure.ts) are only listed here where they
// also need a size.
import { each, flag, integer, isObject, object, oneOf, when, type Reader } from '../data-readers';
import { isStTextDirection } from '../generated/wml-simple-types';
import { FLOAT_ANCHORS, FLOAT_X_ALIGN, FLOAT_Y_ALIGN } from '../parse-table-floating';
import { MAX_GRID_SPAN } from '../table-grid';
import { isWidthFraction } from '../table-width';
import { CELL_WRITTEN, ROW_WRITTEN, TABLE_WRITTEN } from '../table-written-properties';

type Readers = Readonly<Record<string, Reader>>;

/** Grid columns: as many as a file's cell may span, as saving walks them one by one. */
const columns: Reader = (value) =>
	integer(value) !== undefined && Number(value) >= 0 && Number(value) <= MAX_GRID_SPAN
		? value
		: undefined;
/** A length in twips that is not negative. */
const length: Reader = (value) => (Number(integer(value)) >= 0 ? value : undefined);
const fraction = when(isWidthFraction);
const structure = when(isObject);
const LAYOUT = oneOf('fixed', 'autofit');

const ATTRIBUTE = /^[A-Za-z_][\w.-]*$/;
/** The attributes of an element kept as written: a name that is none makes writing it fail. */
const attributes = when(
	(value) =>
		isObject(value) &&
		Object.entries(value).every(([name, text]) => ATTRIBUTE.test(name) && typeof text === 'string'),
);
/** The elements kept as written of tables, rows and cells: each writes only its own. */
export const writtenProperties = object(
	each([...TABLE_WRITTEN, ...ROW_WRITTEN, ...CELL_WRITTEN], attributes),
);

export const ROW_VALUES: Readers = {
	...each(['gridBefore', 'gridAfter'], columns),
	...each(['heightTwips', 'widthBeforeTwips', 'widthAfterTwips'], length),
	...each(['widthBeforePercent', 'widthAfterPercent'], fraction),
	...each(['cantSplit', 'header'], flag),
	conditionalEdges: structure,
	tableOverrides: object({
		layout: LAYOUT,
		indentTwips: integer,
		...each(['borders', 'cellMargins'], structure),
		cellSpacing: attributes,
	}),
	heightRule: oneOf('atLeast', 'exact'),
};

export const TABLE_VALUES: Readers = {
	...each(['look', 'cellMargins'], structure),
	widthTwips: length,
	widthPercent: fraction,
	layout: LAYOUT,
	floating: object({
		...each(['horizontalAnchor', 'verticalAnchor'], oneOf(...FLOAT_ANCHORS)),
		...each(['xTwips', 'yTwips'], integer),
		xAlign: oneOf(...FLOAT_X_ALIGN),
		yAlign: oneOf(...FLOAT_Y_ALIGN),
		...each(
			['leftFromTextTwips', 'rightFromTextTwips', 'topFromTextTwips', 'bottomFromTextTwips'],
			length,
		),
		allowOverlap: flag,
	}),
};

export const CELL_VALUES: Readers = {
	...each(['margins', 'conditionalEdges'], structure),
	...each(['hideMark', 'noWrap'], flag),
	gridSpan: columns,
	widthTwips: length,
	widthPercent: fraction,
	textDirection: when(isStTextDirection),
};
