import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readMasterRoundTripSource } from './master-roundtrip-source';

// A placeholder `type` read from a master must not match Object.prototype members.
const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const master = (type: string) =>
	`<p:sldMaster xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="300" cy="400"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldMaster>`;

async function placeholders(type: string) {
	const zip = new JSZip();
	zip.file(MASTER, master(type));
	return (await readMasterRoundTripSource(zip, MASTER)).placeholders;
}

describe('master placeholder kinds from a file-supplied ph type', () => {
	it('reads a known type', async () => {
		expect((await placeholders('title')).map((p) => p.kind)).toEqual(['title']);
	});
	it.each(['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'])(
		'skips the placeholder named %s like an unknown type',
		async (name) => {
			const unknown = await placeholders('notAName');
			expect(unknown).toEqual([]);
			expect(await placeholders(name)).toEqual(unknown);
		},
	);
});
