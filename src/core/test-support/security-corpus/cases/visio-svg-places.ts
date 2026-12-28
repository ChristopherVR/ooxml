// One picture that very many shapes of a drawing show: the browser keeps a bitmap once, but paints an
// SVG again in every place, so its bytes count in every place before the drawing is shown.
import { parseVsdx } from '../../../visio';
import { svgPicture } from '../../../visio/picture-test-fixtures';
import { cell, fixture, relation, relations } from '../../../visio/test-fixtures';
import { assertViewableDocument } from '../../../visio/ui';
import type { SecurityCase } from '../case';

const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const PLACES = 12_000;

export const cases: readonly SecurityCase[] = [
	{
		name: 'an SVG picture that very many shapes show is counted for each of them',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const points = Array.from({ length: 44_000 }, (_, i) => `L${i % 97} ${i % 89}`);
			const picture = svgPicture(`<path d="M0 0${points.join('')}" fill="#1a2b3c"/>`);
			const size = cell('Width', 1) + cell('Height', 1);
			const uses = Array.from(
				{ length: PLACES },
				(_, i) =>
					`<Shape ID="${i + 1}" Type="Foreign" Master="2">${cell('PinX', i % 8)}${cell('PinY', i % 11)}</Shape>`,
			);
			const file = await fixture({
				pages: [{ id: '0', contents: `<Shapes>${uses.join('')}</Shapes>` }],
				masters: [
					{
						id: '2',
						shapes: `<Shape ID="5" Type="Foreign">${size}<ForeignData ForeignType="Bitmap"><Rel r:id="rId1"/></ForeignData></Shape>`,
					},
				],
				edit(zip) {
					zip.file('visio/media/image1.svg', picture);
					zip.file(
						'visio/masters/_rels/master1.xml.rels',
						relations(relation('rId1', '', '../media/image1.svg')).replace(
							/Type="[^"]*"/,
							`Type="${IMAGE}"`,
						),
					);
				},
			});
			const model = await parseVsdx(file);
			const pictures = model.pages[0]!.shapes.filter(({ image }) => image);
			const kilobytes = Math.round(picture.length / 1024);
			try {
				assertViewableDocument(model);
				return { pictures: pictures.length, kilobytes, shown: true };
			} catch (error) {
				return { pictures: pictures.length, kilobytes, refused: (error as Error).message };
			}
		},
		expected: { pictures: PLACES, kilobytes: 249, refused: 'The scene exceeds safe image limits.' },
	},
];
