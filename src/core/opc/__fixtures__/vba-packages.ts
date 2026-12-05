// Small synthetic macro-enabled (and macro-free) packages for the VBA plumbing tests. The project
// bytes are a stand-in: the CFB signature and a few bytes, never a real or runnable project.
import { VBA_CONTENT_TYPES, VBA_RELATIONSHIP_TYPES } from '../vba-content-types';

/** Stand-in project bytes: the compound file signature followed by a marker. */
export const SYNTHETIC_PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);
/** A second stand-in, for replacements. */
export const OTHER_PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 9, 8, 7, 6);

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_DOCUMENT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

export type SignatureKind = 'legacy' | 'agile' | 'v3';

const SIGNATURES: Record<SignatureKind, [type: string, contentType: string, name: string]> = {
	legacy: [
		VBA_RELATIONSHIP_TYPES.vbaProjectSignature,
		VBA_CONTENT_TYPES.vbaProjectSignature,
		'vbaProjectSignature.bin',
	],
	agile: [
		VBA_RELATIONSHIP_TYPES.vbaProjectSignatureAgile,
		VBA_CONTENT_TYPES.vbaProjectSignatureAgile,
		'vbaProjectSignatureAgile.bin',
	],
	v3: [
		VBA_RELATIONSHIP_TYPES.vbaProjectSignatureV3,
		VBA_CONTENT_TYPES.vbaProjectSignatureV3,
		'vbaProjectSignatureV3.bin',
	],
};

export interface VbaFixture {
	/** Main part item name, such as `xl/workbook.xml`. */
	mainPart: string;
	mainType: string;
	/** Project bytes; none gives a package without a project. */
	project?: Uint8Array;
	/** Type `.bin` through a Default (as Excel and Word write) instead of an Override. */
	binDefault?: boolean;
	signatures?: SignatureKind[];
	/** Word's `vbaData.xml`, related from the project. */
	vbaData?: boolean;
	/** A `vbaProject.bin` the main part does not relate to (relative to the main part's folder). */
	unreferencedProject?: boolean;
	/** Another `.bin` item with its own override (printer settings). */
	printerSettings?: boolean;
	/** Relate the project from the main part (default true when there is a project). */
	related?: boolean;
}

const rel = (id: string, type: string, target: string) =>
	`<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const rels = (items: string[]) => `${DECL}<Relationships xmlns="${RELS_NS}">${items.join('')}</Relationships>`;

/** The parts of a package described by `fixture`, keyed by ZIP item name. */
export function vbaPackageParts(fixture: VbaFixture): Map<string, Uint8Array | string> {
	const folder = fixture.mainPart.slice(0, fixture.mainPart.lastIndexOf('/') + 1);
	const parts = new Map<string, Uint8Array | string>();
	const defaults = [
		'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
		'<Default Extension="xml" ContentType="application/xml"/>',
	];
	if (fixture.binDefault)
		defaults.push(`<Default Extension="bin" ContentType="${VBA_CONTENT_TYPES.vbaProject}"/>`);
	const overrides = [`<Override PartName="/${fixture.mainPart}" ContentType="${fixture.mainType}"/>`];
	parts.set('_rels/.rels', rels([rel('rId1', OFFICE_DOCUMENT, fixture.mainPart)]));
	parts.set(fixture.mainPart, `${DECL}<root/>`);
	const mainRels = [rel('rId1', 'urn:test:other', 'other.xml')];
	parts.set(`${folder}other.xml`, `${DECL}<other/>`);
	if (fixture.project) {
		const item = `${folder}vbaProject.bin`;
		parts.set(item, fixture.project);
		if (!fixture.binDefault)
			overrides.push(`<Override PartName="/${item}" ContentType="${VBA_CONTENT_TYPES.vbaProject}"/>`);
		if (fixture.related !== false)
			mainRels.push(rel('rId2', VBA_RELATIONSHIP_TYPES.vbaProject, 'vbaProject.bin'));
		const projectRels: string[] = [];
		for (const [n, kind] of (fixture.signatures ?? []).entries()) {
			const [type, contentType, name] = SIGNATURES[kind];
			parts.set(`${folder}${name}`, Uint8Array.of(0x30, 0x82, n));
			overrides.push(`<Override PartName="/${folder}${name}" ContentType="${contentType}"/>`);
			projectRels.push(rel(`rId${n + 1}`, type, name));
		}
		if (fixture.vbaData) {
			parts.set(
				`${folder}vbaData.xml`,
				`${DECL}<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wne:mcds/></wne:vbaSuppData>`,
			);
			overrides.push(
				`<Override PartName="/${folder}vbaData.xml" ContentType="${VBA_CONTENT_TYPES.wordVbaData}"/>`,
			);
			projectRels.push(rel('rId9', VBA_RELATIONSHIP_TYPES.wordVbaData, 'vbaData.xml'));
		}
		if (projectRels.length) parts.set(`${folder}_rels/vbaProject.bin.rels`, rels(projectRels));
	}
	if (fixture.unreferencedProject) {
		const item = `${folder}${fixture.project ? 'macros/' : ''}vbaProject.bin`;
		parts.set(item, SYNTHETIC_PROJECT);
	}
	if (fixture.printerSettings) {
		const item = `${folder}printerSettings/printerSettings1.bin`;
		parts.set(item, Uint8Array.of(1, 2, 3));
		overrides.push(
			`<Override PartName="/${item}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>`,
		);
	}
	parts.set(`${folder}_rels/${fixture.mainPart.slice(folder.length)}.rels`, rels(mainRels));
	parts.set(
		'[Content_Types].xml',
		`${DECL}<Types xmlns="${CT_NS}">${defaults.join('')}${overrides.join('')}</Types>`,
	);
	return parts;
}
