import { expect, it } from 'vitest';
import { objectLabel } from './object-label';

it('translates the kind of an object and leaves its caption alone', () => {
	expect(objectLabel('de', 'Command button: Label: x')).toBe('Befehlsschaltfläche: Label: x');
	expect(objectLabel('fr', 'Embedded Excel workbook')).toBe('Classeur Excel incorporé');
	expect(objectLabel('en', 'ActiveX control')).toBe('ActiveX control');
	expect(objectLabel('de', 'Legacy VML drawing')).toBe('Legacy VML drawing');
	expect(objectLabel('de', 'constructor: x')).toBe('constructor: x');
});
