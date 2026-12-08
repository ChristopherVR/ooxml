import { anchoredPicture, picturePackage } from '../../test-support/picture-package';

/** A generated six-page DOCX with wrapping screenshots and no external media. */
export function cyclicPictureDocument(): Promise<Uint8Array> {
	const blocks = [
		['Intro', 3, 74, 85],
		['Summary', 3],
		['Body', 5],
		['Transition', 2],
		['First screenshot', 5, 119, 84],
		['Second screenshot', 1, 181, 140],
		['Steps', 6],
		['Third screenshot', 2, 89, 101],
		['Alternating screenshot', 6, 174, 116],
	] as const;
	const body = blocks
		.map(([label, count, offset, height], index) => {
			const image =
				offset === undefined || height === undefined
					? ''
					: anchoredPicture({
							id: index + 1,
							h: ['column', 0],
							v: ['page', offset * 0.75],
							cx: 100 * 9525,
							cy: height * 9525,
							wrap: '<wp:wrapTopAndBottom/>',
						});
			// Place the anchor after the first character, as in the pagination-only fixture.
			const first = image ? `<w:r><w:t>${label[0]}</w:t></w:r>${image}` : '';
			const text = Array.from(
				{ length: count },
				(_, line) => `<w:t>${line === 0 && image ? label.slice(1) : label} ${line + 1}</w:t>`,
			).join('<w:br/>');
			return (
				'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="300"/></w:pPr>' +
				first +
				`<w:r>${text}</w:r></w:p>`
			);
		})
		.join('');
	return picturePackage(
		body,
		'<w:type w:val="nextPage"/><w:pgSz w:w="7500" w:h="3750"/>' +
			'<w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="0" w:footer="0" w:gutter="0"/>',
	);
}
