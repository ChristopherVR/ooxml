import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { editSizeLimit } from 'ooxml-core/visio/ui';
import { fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { limitEditedShapes } from './edit-shape-limit';

it('opens a drawing read-only when one page has more shapes than can be edited', async () => {
	const group = shape(
		'1',
		`${rectangle}<Shapes>${shape('2')}${shape('3')}</Shapes>`,
		'Type="Group"',
	);
	const document = await parseVsdx(
		await fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${shape('1')}${shape('2')}</Shapes>` },
				{ id: '4', contents: `<Shapes>${group}${shape('5')}</Shapes>` },
			],
		}),
	);
	// The second page has four shapes with those of its group; the pages are not added up.
	expect(limitEditedShapes(document, 4)).toBe(document);
	const limited = limitEditedShapes(document, 3);
	expect(editSizeLimit(limited)).toBe(
		'This drawing is too large to edit here: a page has 4 shapes, more than the 3 that can be edited.',
	);
	expect(editSizeLimit(document)).toBeUndefined();
	expect(limitEditedShapes(limited, 1)).toBe(limited);
});
