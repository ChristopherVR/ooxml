// Builders of small .ods packages for the reader tests.
import JSZip from 'jszip';
import { NS, ODS_MIME } from '../odf';

const ROOT = `xmlns:office="${NS.office}" xmlns:table="${NS.table}" xmlns:text="${NS.text}" xmlns:style="${NS.style}" xmlns:fo="${NS.fo}" xmlns:svg="${NS.svg}" xmlns:number="${NS.number}" xmlns:xlink="${NS.xlink}" xmlns:dc="${NS.dc}" xmlns:draw="${NS.draw}" xmlns:calcext="${NS.calcext}" xmlns:config="${NS.config}" xmlns:meta="${NS.meta}"`;

export interface OdsParts {
	/** Children of `office:spreadsheet`. */
	body: string;
	/** Automatic styles of content.xml. */
	automatic?: string;
	/** Children of `office:styles` of styles.xml. */
	styles?: string;
	/** `office:settings` content. */
	settings?: string;
	mimetype?: string;
}

export const contentXml = (p: OdsParts): string =>
	`<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ROOT} office:version="1.3"><office:automatic-styles>${p.automatic ?? ''}</office:automatic-styles><office:body><office:spreadsheet>${p.body}</office:spreadsheet></office:body></office:document-content>`;

/** A zipped .ods holding `parts`. */
export async function odsPackage(p: OdsParts): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('mimetype', p.mimetype ?? ODS_MIME, { compression: 'STORE' });
	zip.file('content.xml', contentXml(p));
	if (p.styles !== undefined)
		zip.file(
			'styles.xml',
			`<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ROOT} office:version="1.3"><office:styles>${p.styles}</office:styles></office:document-styles>`,
		);
	if (p.settings !== undefined)
		zip.file(
			'settings.xml',
			`<?xml version="1.0" encoding="UTF-8"?><office:document-settings ${ROOT} office:version="1.3"><office:settings>${p.settings}</office:settings></office:document-settings>`,
		);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** A one-sheet table. */
export const table = (rows: string, name = 'Sheet1', attrs = ''): string =>
	`<table:table table:name="${name}"${attrs}>${rows}</table:table>`;
