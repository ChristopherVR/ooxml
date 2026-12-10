import { mapDocumentRevisionParagraphs } from '../document-paragraphs';
import type { DocumentModel, TextRun } from '../model';

const sameLink = (a: TextRun['link'], b: TextRun['link']) =>
	a?.href === b?.href && a?.anchor === b?.anchor && a?.tooltip === b?.tooltip;

/** The HYPERLINK field code of a link, or undefined when its target cannot be written as one. */
function fieldCode(link: NonNullable<TextRun['link']>): string | undefined {
	const parts = ['HYPERLINK'];
	for (const value of [link.href, link.anchor, link.tooltip])
		if (value !== undefined && /["\\]/.test(value)) return undefined;
	if (link.href !== undefined) parts.push(`"${link.href}"`);
	if (link.anchor !== undefined) parts.push(`\\l "${link.anchor}"`);
	if (link.tooltip !== undefined) parts.push(`\\o "${link.tooltip}"`);
	return parts.length > 1 ? parts.join(' ') : undefined;
}

/**
 * A paragraph's runs with each link shown wholly inserted or deleted written as a HYPERLINK
 * field inside that revision, as Word 16's comparison writes it: a tracked change cannot hold a
 * `w:hyperlink`, so a link left empty by accepting or rejecting would otherwise remain.
 */
function linkFields(runs: readonly TextRun[]): TextRun[] {
	const out: TextRun[] = [];
	for (let start = 0; start < runs.length;) {
		const link = runs[start]!.link;
		let end = start + 1;
		if (link) while (end < runs.length && sameLink(runs[end]!.link, link)) end++;
		const group = runs.slice(start, end);
		const revision = group[0]!.revision;
		const code = link && fieldCode(link);
		if (
			code &&
			revision &&
			(revision.kind === 'insert' || revision.kind === 'delete') &&
			group.every((run) => run.revision === revision && !run.insertion)
		)
			out.push(
				{ text: '', fieldChar: 'begin', revision },
				{ text: '', fieldCode: code, revision },
				{ text: '', fieldChar: 'separate', revision },
				...group.map(({ link: _link, ...run }) => run),
				{ text: '', fieldChar: 'end', revision },
			);
		else out.push(...group);
		start = end;
	}
	return out;
}

/** The result with every link shown wholly inserted or deleted written as a tracked field. */
export function trackLinkFields(model: DocumentModel): DocumentModel {
	return mapDocumentRevisionParagraphs(model, (paragraph) =>
		paragraph.runs.some((run) => run.link && run.revision)
			? { ...paragraph, runs: linkFields(paragraph.runs) }
			: paragraph,
	);
}
