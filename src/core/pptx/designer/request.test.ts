import { describe, expect, it } from 'vitest';

import { designIdeasRequest } from './index';
import { body, footer, picture, slide, text, title } from './slides';

describe('the request for a host provider', () => {
	it('names what is on the slide and says its text, and nothing of a picture but its alt text', () => {
		const photo = {
			...picture('p1'),
			altText: 'A lighthouse',
			imageData: 'data:image/png;base64,SECRET',
		};
		const request = designIdeasRequest({
			...slide([title('Coast'), photo, footer()]),
			themeColorMap: { accent1: '112233', lt1: '#FFFFFF' },
			language: 'fr',
		});
		expect(request?.elements.map(({ kind }) => kind)).toEqual(['title', 'picture', 'fixed']);
		expect(request?.elements[0]?.text).toEqual(['Coast']);
		expect(request?.elements[1]).toMatchObject({ id: 'p1', altText: 'A lighthouse' });
		expect(request?.elements[1]).not.toHaveProperty('text');
		expect(request).toMatchObject({
			themeColors: { accent1: '#112233', lt1: '#FFFFFF' },
			language: 'fr',
		});
		expect(JSON.stringify(request)).not.toContain('SECRET');
	});

	it('leaves out an alternative text that is the file name of a picture', () => {
		const altTextOf = (altText: string) => {
			const photo = { ...picture('p1'), altText };
			return designIdeasRequest(slide([title('Coast'), photo]))?.elements[1];
		};
		for (const name of ['C:\\Users\\me\\Holiday plan.JPG', 'holiday.png '])
			expect(altTextOf(name)).not.toHaveProperty('altText');
		expect(altTextOf('A chart of png downloads')).toHaveProperty('altText');
	});

	it('is not made for a slide that gets no ideas', () => {
		const boxes = [text('a', ['One']), text('b', ['Two']), text('c', ['Three'])];
		expect(designIdeasRequest(slide([title('T'), body(['x']), ...boxes]))).toBeUndefined();
	});
});
