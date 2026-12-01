import JSZip from 'jszip';
import { buildBlankPresentationArchive } from '../../../pptx/core/builders/sdk/PresentationBuilder';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'invalid PowerPoint dimensions fall back to numeric XML attributes',
		limits: { ms: 1500, heapMb: 96 },
		async run() {
			const invalidDimension = '"invalid"' as unknown as number;
			const bytes = await buildBlankPresentationArchive({
				width: invalidDimension,
				height: invalidDimension,
			});
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file('ppt/presentation.xml')?.async('string');
			return (
				xml?.includes('<p:sldSz cx="12192000" cy="6858000"/>') === true &&
				xml.includes('<p:notesSz cx="6858000" cy="12192000"/>')
			);
		},
		expected: true,
	},
];
