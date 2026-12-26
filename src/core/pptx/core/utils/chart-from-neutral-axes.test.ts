/** How a pptx chart axis carries the turn of its title, read from the title's own text body. */
import { describe, expect, it } from 'vitest';

import { parseChartSpace } from '../../../chart/index';
import { axesFromNeutral } from './chart-from-neutral-axes';

function axis(bodyPr: string) {
	const xml =
		'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
		'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea>' +
		'<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/>' +
		`<c:title><c:tx><c:rich>${bodyPr}<a:p><a:r><a:t>Millions</a:t></a:r></a:p></c:rich></c:tx></c:title>` +
		'<c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>';
	return axesFromNeutral(parseChartSpace(xml).chartSpace.plotArea.axes, [])[0]!;
}

describe('axis title orientation', () => {
	it.each([
		['<a:bodyPr rot="0" vert="horz"/>', { angle: 0 }],
		['<a:bodyPr rot="-2700000"/>', { angle: -45 }],
		['<a:bodyPr vert="vert270"/>', { angle: -90 }],
		['<a:bodyPr rot="0" vert="wordArtVert"/>', { angle: 0, stacked: 'ltr' }],
	])('reads %s', (bodyPr, expected) => {
		expect(axis(bodyPr)).toMatchObject({ titleText: 'Millions', titleOrientation: expected });
	});

	it.each(['<a:bodyPr/>', '<a:bodyPr rot="-60000000" vert="horz"/>'])(
		'leaves the automatic turn of %s unset',
		(bodyPr) => {
			expect(axis(bodyPr)).not.toHaveProperty('titleOrientation');
		},
	);
});
