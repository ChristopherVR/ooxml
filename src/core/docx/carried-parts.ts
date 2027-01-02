// The parts that a copied drawing may bring into another document, and how they are taken out of a
// package: pictures, charts with their data, SmartArt. Each gets a name, a content type and
// relationships of its own; a link, a macro, a script or more than the limits is not taken.
import type JSZip from 'jszip';
import { CHART_COLOR_STYLE_CONTENT_TYPE } from '../chart/color-style';
import { CHART_EX_PART_CONTENT_TYPE } from '../chart/ex/part-types';
import { DIAGRAM_CONTENT_TYPES } from '../diagram/relationships';
import { plainPicture } from '../drawingml/plain-picture/index';
import { plainWorkbook } from '../drawingml/plain-picture/plain-workbook';
import { isStillSvg } from '../drawingml/plain-picture/still-svg';
import { namesPath } from '../drawingml/plain-picture/private-traces';
import { utf8Markup } from '../drawingml/plain-picture/utf8-markup';
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../opc/package-image';
import { RELATIONSHIP_TYPES } from '../opc/relationship-types';
import {
	parseRelationships,
	parseRelationshipsPart,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../opc/relationships';
import { Remover } from '../xml/remover';
import { MAX_PARTS, MAX_TOTAL, type Allowance } from './carried-limits';
import { cleanMarkup, type PartReference } from './carried-markup';
import type { CarriedPart } from './kept-drawing';
import { buildXml, parseXml, type XmlElement } from './xml';

const MAX_PICTURE = 16 * 1024 * 1024;
const MAX_WORKBOOK = 12 * 1024 * 1024;
/** Relationships of one drawing, also more than one to the same part. */
const MAX_LINKS = 1000;
export const OPEN_XML = 'application/vnd.openxmlformats-officedocument.';
const MICROSOFT = 'http://schemas.microsoft.com/office/';

interface PartKind {
	type: string;
	/** Folder and start of the name. */
	stem: string;
	contentType: string;
	/** The name of the root element. */
	root: string;
}
const kind = (type: string, stem: string, contentType: string, root: string): PartKind => ({
	...{ type, stem, contentType, root },
});
/** The XML parts that a drawing may bring. Names and content types come from here alone. */
const KINDS: Readonly<Record<string, PartKind>> = {
	chart: kind(
		RELATIONSHIP_TYPES.chart,
		'word/charts/chart',
		`${OPEN_XML}drawingml.chart+xml`,
		'chartSpace',
	),
	chartEx: kind(
		`${MICROSOFT}2014/relationships/chartEx`,
		'word/charts/chartEx',
		CHART_EX_PART_CONTENT_TYPE,
		'chartSpace',
	),
	chartStyle: kind(
		`${MICROSOFT}2011/relationships/chartStyle`,
		'word/charts/style',
		'application/vnd.ms-office.chartstyle+xml',
		'chartStyle',
	),
	chartColorStyle: kind(
		`${MICROSOFT}2011/relationships/chartColorStyle`,
		'word/charts/colors',
		CHART_COLOR_STYLE_CONTENT_TYPE,
		'colorStyle',
	),
	chartUserShapes: kind(
		`${RELATIONSHIP_TYPES.chart}UserShapes`,
		'word/drawings/drawing',
		`${OPEN_XML}drawingml.chartshapes+xml`,
		'userShapes',
	),
	themeOverride: kind(
		RELATIONSHIP_TYPES.themeOverride,
		'word/theme/themeOverride',
		`${OPEN_XML}themeOverride+xml`,
		'themeOverride',
	),
	diagramData: kind(
		RELATIONSHIP_TYPES.diagramData,
		'word/diagrams/data',
		DIAGRAM_CONTENT_TYPES.data,
		'dataModel',
	),
	diagramLayout: kind(
		RELATIONSHIP_TYPES.diagramLayout,
		'word/diagrams/layout',
		DIAGRAM_CONTENT_TYPES.layout,
		'layoutDef',
	),
	diagramQuickStyle: kind(
		RELATIONSHIP_TYPES.diagramQuickStyle,
		'word/diagrams/quickStyle',
		DIAGRAM_CONTENT_TYPES.quickStyle,
		'styleDef',
	),
	diagramColors: kind(
		RELATIONSHIP_TYPES.diagramColors,
		'word/diagrams/colors',
		DIAGRAM_CONTENT_TYPES.colors,
		'colorsDef',
	),
	diagramDrawing: kind(
		RELATIONSHIP_TYPES.diagramDrawing,
		'word/diagrams/drawing',
		DIAGRAM_CONTENT_TYPES.drawing,
		'drawing',
	),
};
/** Parts of a chart that only its relationships name. */
const UNNAMED: ReadonlySet<string> = new Set(['chartStyle', 'chartColorStyle', 'themeOverride']);

/** The part that markup is in, and where the parts that it names are noted. */
export interface Owner {
	part: string;
	relationships: ReadonlyMap<string, Relationship>;
	brought: CarriedPart['relationships'];
	prefix: string;
}

/** Takes one drawing out of a package. */
export class Carrier {
	readonly parts: CarriedPart[] = [];
	/** Whether nothing in it says where it comes from, so that other programs may read it. */
	plain = true;
	private readonly names = new Map<string, string>();
	/** Parts that cannot come along: any number of places can name one. */
	private readonly failed = new Set<string>();
	private total = 0;
	private ids = 0;

	constructor(
		private readonly zip: JSZip,
		private readonly host: Owner,
		private readonly token: string,
		private readonly allowance: Allowance,
	) {}

	private add(source: string, name: string, content: CarriedPart['content'], type: string) {
		this.total += content.length;
		if (this.total > MAX_TOTAL) throw new Error('A drawing with too much in it.');
		const part: CarriedPart = { name, content, contentType: type, relationships: {} };
		this.parts.push(part);
		this.names.set(source, name);
		return part;
	}

	private async picture(name: string): Promise<void> {
		const extension = /\.(\w+)$/.exec(name)?.[1]?.toLowerCase() ?? '';
		const contentType = Object.hasOwn(PACKAGE_IMAGE_CONTENT_TYPES, extension)
			? PACKAGE_IMAGE_CONTENT_TYPES[extension]!
			: undefined;
		if (!contentType) throw new Error(`No picture: ${name}`);
		const bytes = await this.allowance.read(this.zip, name, MAX_PICTURE);
		if (extension === 'svg') {
			const text = utf8Markup(bytes);
			if (text !== undefined) this.allowance.countMarks(text);
			if (text === undefined || !isStillSvg(text))
				throw new Error('A drawing that is more than a picture.');
		}
		const plain = plainPicture(contentType, bytes);
		if (!plain) this.plain = false;
		this.add(name, `word/media/${this.nextName()}.${extension}`, plain ?? bytes, contentType);
	}

	private async workbook(name: string): Promise<void> {
		if (!/\.xlsx$/i.test(name)) throw new Error(`No workbook: ${name}`);
		const packed = await this.allowance.read(this.zip, name, MAX_WORKBOOK);
		const bytes = await plainWorkbook(packed, this.allowance);
		if (!bytes) throw new Error('A workbook with more than its data.');
		const target = `word/embeddings/${this.nextName()}.xlsx`;
		this.add(name, target, bytes, `${OPEN_XML}spreadsheetml.sheet`);
	}

	private async xml(name: string, { stem, contentType, root: expected }: PartKind): Promise<void> {
		const root = parseXml(await this.allowance.readText(this.zip, name)).documentElement;
		if (root.localName !== expected) throw new Error(`Not a part of this kind: ${name}`);
		const references = cleanMarkup(root);
		const part = this.add(name, `${stem}-${this.nextName()}.xml`, '', contentType);
		const relationships = await relationshipsOf(this.zip, name, this.allowance);
		const owner: Owner = {
			...{ part: name, relationships, brought: part.relationships, prefix: 'rId' },
		};
		await this.resolve(references, owner);
		for (const relationship of relationships.values())
			if (UNNAMED.has(kindOf(relationship)))
				await this.bring(owner, relationship).catch(() => undefined);
		part.content = this.written(root);
	}

	private nextName = () => `${this.token}${this.parts.length + 1}`;

	/** The markup of `root`, which counts for what all the parts may hold. */
	written(root: XmlElement): string {
		const text = buildXml(root);
		this.total += text.length;
		if (this.total > MAX_TOTAL) throw new Error('A drawing with too much in it.');
		if (namesPath(text)) this.plain = false;
		return text;
	}

	private async take(name: string, which: string): Promise<void> {
		if (this.parts.length >= MAX_PARTS) throw new Error('A drawing with too many parts.');
		if (which === 'image') return this.picture(name);
		if (which === 'package') return this.workbook(name);
		if (Object.hasOwn(KINDS, which)) return this.xml(name, KINDS[which]!);
		throw new Error(`Not a part of a drawing: ${which}`);
	}

	/** Leaves out the parts from `first` on: what named them does not come along. */
	private forget(first: number): void {
		if (this.parts.length === first) return;
		const gone = new Set(this.parts.splice(first).map(({ name }) => name));
		for (const [source, name] of this.names) if (gone.has(name)) this.names.delete(source);
		const { brought } = this.host;
		for (const [id, { partName }] of Object.entries(brought))
			if (gone.has(partName)) delete brought[id];
	}

	/** Brings the part that `relationship` of `owner` leads to, and returns the id of that. */
	private async bring(owner: Owner, relationship: Relationship): Promise<string> {
		const name = resolvePartPath(owner.part, relationship.target);
		const which = kindOf(relationship);
		if (relationship.mode === 'External') throw new Error('A link is not a part.');
		if (this.failed.has(name)) throw new Error(`No usable part ${name}.`);
		if (this.ids >= MAX_LINKS) throw new Error('A drawing with too many parts.');
		if (!this.names.has(name)) {
			const before = this.parts.length;
			try {
				await this.take(name, which);
			} catch (error) {
				this.forget(before);
				this.failed.add(name);
				throw error;
			}
		}
		const id = `${owner.prefix}${++this.ids}`;
		owner.brought[id] = {
			type: Object.hasOwn(KINDS, which)
				? KINDS[which]!.type
				: RELATIONSHIP_TYPES[which as 'image' | 'package'],
			partName: this.names.get(name)!,
		};
		return id;
	}

	/** Brings what the markup of `owner` names, and names it there as it is called now. */
	async resolve(references: readonly PartReference[], owner: Owner): Promise<void> {
		const ids = new Map<string, string>();
		const remover = new Remover();
		for (const { attribute, kinds, ofDrawing, optional } of references)
			try {
				// Older files have the picture of SmartArt as a part of its data.
				const inHost = ofDrawing && this.host.relationships.get(attribute.value);
				const from = inHost ? this.host : owner;
				const found = inHost || owner.relationships.get(attribute.value);
				if (!found || !kinds.includes(kindOf(found))) throw new Error('No such part.');
				const key = `${from.part} ${attribute.value}`;
				const id = ids.get(key) ?? (await this.bring(from, found));
				ids.set(key, id);
				attribute.value = id;
			} catch (error) {
				if (!optional) throw error;
				remover.remove(optional);
			}
	}
}

/**
 * The relationships of the part `name`; none when it has no part for them. What comes from elsewhere
 * is read strictly: of two with one id, another reader could take the other.
 */
export async function relationshipsOf(
	zip: JSZip,
	name: string,
	allowance: Allowance,
): Promise<Map<string, Relationship>> {
	const part = relationshipsPartFor(name);
	const text = zip.file(part) ? await allowance.readText(zip, part) : undefined;
	return allowance.received && text !== undefined
		? new Map(parseRelationshipsPart(text).map((each) => [each.id, each]))
		: parseRelationships(text);
}

const kindOf = ({ type }: Relationship): string => type.slice(type.lastIndexOf('/') + 1);
