import type { PdfAProfile } from '../../pdf/write/pdf-archive';
import { attachmentIssue, type PdfAttachment } from '../../pdf/write/pdf-attachments';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { buildXml, elements, parseXml } from '../../xml';

interface ArchiveOptions {
	pdfA?: boolean | PdfAProfile;
	pdfALevel?: 'A' | 'U';
	attachments?: readonly PdfAttachment[];
	xmpExtensions?: string;
}

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const WRITTEN_NAMESPACES = new Set([
	'http://www.aiim.org/pdfa/ns/id/',
	'http://www.aiim.org/pdfua/ns/id/',
	'http://purl.org/dc/elements/1.1/',
	'http://ns.adobe.com/pdf/1.3/',
	'http://ns.adobe.com/xap/1.0/',
]);

function readXmpExtensions(fragment: string): string {
	const root = parseXml(`<rdf:RDF xmlns:rdf="${RDF}">${fragment}</rdf:RDF>`, {
		label: 'XMP extension',
		warningsAsErrors: true,
		limits: { maxDepth: 64, maxNodes: 10000 },
	}).documentElement;
	if (!root || root.localName !== 'RDF' || root.namespaceURI !== RDF)
		throw new Error('Expected an RDF fragment.');
	const descriptions = elements(root);
	if (
		!descriptions.length ||
		Array.from(root.childNodes).some((node) => node.nodeType === 3 && node.textContent?.trim())
	)
		throw new Error('Expected RDF descriptions.');
	for (const node of descriptions) {
		if (node.localName !== 'Description' || node.namespaceURI !== RDF)
			throw new Error('Expected RDF descriptions.');
		const stack = [node];
		for (let next = stack.pop(); next; next = stack.pop()) {
			if (
				WRITTEN_NAMESPACES.has(next.namespaceURI ?? '') ||
				Array.from(next.attributes).some((attribute) =>
					WRITTEN_NAMESPACES.has(attribute.namespaceURI ?? ''),
				)
			)
				throw new Error('Extensions cannot override generated metadata.');
			stack.push(...elements(next));
		}
	}
	return descriptions.map(buildXml).join('\n');
}

/** Resolves the shorthand and validates host data before writing archive objects. */
export function archiveOptions(
	options: ArchiveOptions,
	pages: readonly PdfVectorPage[],
):
	| { profile: PdfAProfile; issues: string[]; attachments: PdfAttachment[]; xmpExtensions?: string }
	| undefined {
	if (!options.pdfA) {
		if (options.attachments?.length || options.xmpExtensions)
			throw new RangeError('Attachments and XMP extensions require a PDF/A profile.');
		return undefined;
	}
	let profile: PdfAProfile =
		options.pdfA === true ? { part: 2, level: options.pdfALevel ?? 'U' } : options.pdfA;
	if (
		![1, 2, 3].includes(profile.part) ||
		!['A', 'B', 'U'].includes(profile.level) ||
		(profile.part === 1 && String(profile.level) === 'U')
	)
		throw new RangeError('Invalid PDF/A part or conformance level.');
	const issues: string[] = [];
	const attachments: PdfAttachment[] = [];
	if (options.attachments?.length && profile.part !== 3)
		issues.push('Associated files require PDF/A-3. The attachments were left out.');
	else {
		const names = new Set<string>();
		for (const file of options.attachments ?? []) {
			const issue = attachmentIssue(file, names);
			if (issue) issues.push(issue);
			else {
				names.add(file.name);
				attachments.push(file);
			}
		}
	}
	if (
		profile.part === 1 &&
		pages.some(
			(page) => page.alphas.size > 0 || [...page.images.values()].some((image) => !!image.alpha),
		)
	) {
		issues.push('PDF/A-1 forbids transparency. The export declares PDF/A-2 to preserve the page.');
		profile = { part: 2, level: profile.level };
	}
	let xmpExtensions: string | undefined;
	if (options.xmpExtensions) {
		try {
			xmpExtensions = readXmpExtensions(options.xmpExtensions);
		} catch {
			issues.push(
				'XMP extensions must be well-formed RDF descriptions with no generated metadata overrides.',
			);
		}
	}
	return { profile, issues, attachments, ...(xmpExtensions ? { xmpExtensions } : {}) };
}
