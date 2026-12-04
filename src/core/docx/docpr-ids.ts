// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Package-level allocator for `wp:docPr/@id`. Word expects drawing ids to be unique across the
// document, headers, footers and notes, so one allocator is shared by every part in a save.
import type JSZip from 'jszip';
import { forEachDescendantNS } from '../xml/index';
import type { XmlDocument } from './xml';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const DOC_PR_ID = /<(?:[\w.-]+:)?docPr\b[^>]*?\sid\s*=\s*["'](\d+)["']/g;
const OLE_SHAPE_ID = /<(?:[\w.-]+:)?shape\b[^>]*?\sid\s*=\s*["']_x0000_i(\d+)["']/g;
const VML_NS = 'urn:schemas-microsoft-com:vml';

export class DocPrIdAllocator {
	/**
	 * The ink that kept its own drawing in this save, with the part its story's relationship names.
	 * Only those parts may be rewritten: a copy of ink still names the part it was copied from, and
	 * a header copied this save names its own copies of its ink parts.
	 */
	readonly keptInk = new Map<object, string>();
	private max = 0;
	private used = new Set<number>();

	reserve(id: number): void {
		if (!Number.isSafeInteger(id) || id < 0) return;
		this.used.add(id);
		this.max = Math.max(this.max, id);
	}

	/** Reserves every `wp:docPr` id in an already parsed part. */
	reserveFromDocument(doc: XmlDocument): void {
		forEachDescendantNS(
			doc,
			(node) =>
				(node.localName === 'docPr' && node.namespaceURI === WP_NS) ||
				(node.localName === 'shape' && node.namespaceURI === VML_NS),
			(node) => {
				if (node.localName === 'docPr') return this.reserve(Number(node.getAttribute('id')));
				const id = /^_x0000_i(\d+)$/.exec(node.getAttribute('id') ?? '');
				if (id) this.reserve(Number(id[1]) - 1024);
			},
		);
	}

	/** Returns a function that puts the allocator back as it is now. */
	checkpoint(): () => void {
		const max = this.max;
		const used = new Set(this.used);
		const kept = new Map(this.keptInk);
		return () => {
			this.max = max;
			this.used = used;
			this.keptInk.clear();
			for (const [ink, part] of kept) this.keptInk.set(ink, part);
		};
	}

	next(preferred?: string): string {
		const id = preferred && /^\d+$/.test(preferred) ? Number(preferred) : NaN;
		if (Number.isInteger(id) && id <= 0xffffffff && !this.used.has(id)) {
			this.reserve(id);
			return String(id);
		}
		const next = this.max + 1;
		this.reserve(next);
		return String(next);
	}
}

/** The source identifiers from every story part in the package. */
export async function readPackageDocPrIds(zip: JSZip): Promise<ReadonlySet<number>> {
	const ids = new Set<number>();
	for (const file of zip.file(/^word\/[^/]+\.xml$/)) {
		const xml = await file.async('string');
		for (const match of xml.matchAll(DOC_PR_ID)) ids.add(Number(match[1]));
		for (const match of xml.matchAll(OLE_SHAPE_ID)) ids.add(Number(match[1]) - 1024);
	}
	return ids;
}
