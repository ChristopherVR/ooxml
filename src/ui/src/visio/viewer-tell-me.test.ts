import { expect, it } from 'vitest';
import { tellMeReason } from './viewer-tell-me';

it('drops the command name a disabled tooltip starts with', () => {
	expect(tellMeReason('Font Color', 'Font Color: Select a shape to edit formatting.')).toBe(
		'Select a shape to edit formatting.',
	);
	expect(
		tellMeReason('Glow: 5 pt; Accent color 1', 'Glow: 5 pt; Accent color 1: Select a shape.'),
	).toBe('Select a shape.');
	expect(tellMeReason('Ink', 'Ink: not available yet. Ink strokes are not supported.')).toBe(
		'Not available yet. Ink strokes are not supported.',
	);
	expect(tellMeReason('Bold', 'Select text first.')).toBe('Select text first.');
	expect(tellMeReason('Bold', null)).toBe('Not available');
});
