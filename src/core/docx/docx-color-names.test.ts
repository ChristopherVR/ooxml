import { describe, expect, it } from 'vitest';
import { wordRunStyle } from './clipboard/word-runs';
import { swatchColor } from './ui/ribbon-colors';

// A pasted CSS colour name and a run's colour are text from outside; a name that is only a
// member of Object.prototype is passed through like any other unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

describe('docx colour names', () => {
	it.each(PROTOTYPE_NAMES)('keeps a pasted color:%s as written', (name) => {
		const style = wordRunStyle(new Map([['color', name]]));
		const unknown = wordRunStyle(new Map([['color', 'notacolour']]));
		expect(JSON.stringify(style).replace(name, 'X')).toBe(
			JSON.stringify(unknown).replace('notacolour', 'X'),
		);
	});

	it.each(PROTOTYPE_NAMES)('paints the swatch of %s as the value itself', (name) => {
		expect(swatchColor(name)).toBe(name);
	});
});
