import { describe, expect, it } from 'vitest';

import { BUILTIN_SMARTART_COLORS_XML } from './builtin/definitions';
import { parseDiagramColors } from './definitions';
import { diagramRoleColors } from './role-colors';

const SCHEME = { accent1: '#4472C4', lt1: '#1E1E1E', dk1: '#F0F0F0', tx1: '#F0F0F0' };

describe('colours of a definition by style label', () => {
	it('resolves the fill, line and text lists against the theme', () => {
		const roles = diagramRoleColors(parseDiagramColors(BUILTIN_SMARTART_COLORS_XML).labels, SCHEME);
		expect(roles.fgAcc1).toEqual({ fill: ['#1E1E1E'], line: ['#4472C4'], textFill: ['#F0F0F0'] });
		expect(roles.node1?.textFill).toBeUndefined();
		expect(roles.revTx?.textFill).toEqual(['#F0F0F0']);
	});

	it('leaves out a label whose colours the theme does not have', () => {
		const list = (value: string) => ({
			colors: [{ kind: 'scheme' as const, value, transforms: [] }],
		});
		const label = (name: string, value: string) => ({
			name,
			fill: list(value),
			line: list(value),
			effect: list(value),
			textLine: list(value),
			textFill: list(value),
			textEffect: list(value),
		});
		const roles = diagramRoleColors(
			[label('fgAcc1', 'constructor'), label('__proto__', 'accent1')],
			SCHEME,
		);
		expect(Object.keys(roles)).toEqual(['__proto__']);
		expect(Object.getPrototypeOf(roles)).toBeNull();
	});
});
