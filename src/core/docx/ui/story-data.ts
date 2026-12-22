// The runs of notes, headers and footers as they come from an attribute that a co-author's editor
// can write anything into. A field that does not hold what it may is left out: it would make
// drawing the text, or every later save, fail.
import type { Block, TextRun } from '../model';
import { object, oneOf, text, when, xml, type Reader } from '../data-readers';
import { parseRuby } from '../ruby';
import { checkedTextEffects } from '../text-effect-data';
import { parseXml } from '../xml';
import { RUN_FIELDS } from './run-properties-data';

const MAX_KNOWN = 500;

/** `read`, remembering the texts it took: the same ones are read again after every edit. */
function remembered(read: Reader): Reader {
	const known = new Set<unknown>();
	return (value) => {
		if (known.has(value)) return value;
		if (read(value) === undefined) return undefined;
		if (known.size >= MAX_KNOWN) known.clear();
		known.add(value);
		return value;
	};
}

const propertiesXml = remembered(xml('rPr'));
const [math, displayMath] = [remembered(xml('oMath')), remembered(xml('oMathPara'))];

const isPicture = (value: unknown) => {
	const { relId, partName, contentType } = (value ?? {}) as Record<string, unknown>;
	return [relId, partName, contentType].every((item) => typeof item === 'string');
};

const FIELDS: Readonly<Record<string, Reader>> = {
	...RUN_FIELDS,
	sourceRunPropertiesXml: propertiesXml,
	restoredRunPropertiesXml: propertiesXml,
	image: when(isPicture),
	equation: when((value) => {
		const omml = (value as { omml?: unknown } | null)?.omml;
		return (math(omml) ?? displayMath(omml)) !== undefined;
	}),
	break: oneOf('page', 'column'),
	fieldChar: oneOf('begin', 'separate', 'end'),
	fieldCode: text(1024 * 1024),
	noteReference: object(
		{ kind: oneOf('footnote', 'endnote'), id: text(255), customMark: text(255) },
		['kind', 'id'],
	),
};

/** The guide its source XML describes: the writer refuses one that says something else. */
function guideOf(value: TextRun['ruby']): TextRun['ruby'] {
	try {
		return parseRuby(parseXml(value!.sourceXml).documentElement);
	} catch {
		return undefined;
	}
}

function checkedRun(run: TextRun): TextRun {
	const checked = checkedTextEffects(run, FIELDS);
	if ('ruby' in checked) {
		const ruby = guideOf(checked.ruby);
		if (ruby) checked.ruby = ruby;
		else delete checked.ruby;
	}
	if (checked.ruby || checked.equation) checked.text = '';
	return checked;
}

/** `blocks`, which hold paragraphs and tables, with only what each run may hold. */
export function checkedBlocks(blocks: readonly Block[]): Block[] {
	return blocks.map((block) =>
		block.type === 'paragraph'
			? { ...block, runs: block.runs.map(checkedRun) }
			: {
					...block,
					rows: block.rows.map((row) =>
						row.map((cell) => ({
							...cell,
							paragraphs: checkedBlocks(cell.paragraphs) as typeof cell.paragraphs,
							...(cell.sourceBlocks && { sourceBlocks: checkedBlocks(cell.sourceBlocks) }),
						})),
					),
				},
	);
}
