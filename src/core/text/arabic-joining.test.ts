import { describe, expect, it } from 'vitest';
import {
	arabicForms,
	arabicPresentationForm,
	lamAlefForm,
	type ArabicForm,
} from './arabic-joining';

const forms = (text: string) => arabicForms([...text]).map((form) => form ?? '-');

describe('arabicForms', () => {
	it('gives each letter its joined form', () => {
		// Marhaba: meem and hah join on, reh only backwards, so beh starts again.
		expect(forms('مرحبا')).toEqual(['init', 'fina', 'init', 'medi', 'fina']);
		expect(forms('هذا')).toEqual(['init', 'fina', 'isol']);
		expect(forms('ب ب')).toEqual(['isol', '-', 'isol']);
	});

	it('joins through marks, and stops at a hamza or a zero width non-joiner', () => {
		expect(forms('بَب')).toEqual(['init', '-', 'fina']);
		expect(forms('بءب')).toEqual(['isol', 'isol', 'isol']);
		expect(forms('ب\u200cب')).toEqual(['isol', '-', 'isol']);
		expect(forms('ب\u200d')).toEqual(['init', '-']);
	});
});

describe('arabicPresentationForm', () => {
	it('names the character whose compatibility decomposition is the letter', () => {
		const letters = [
			...Array.from({ length: 0x64a - 0x621 + 1 }, (_, index) => 0x621 + index),
			0x67e,
			0x686,
			0x698,
			0x6a9,
			0x6af,
			0x6cc,
		];
		let checked = 0;
		for (const letter of letters)
			for (const form of ['isol', 'fina', 'init', 'medi'] as ArabicForm[]) {
				const found = arabicPresentationForm(letter, form);
				if (!found) continue;
				checked++;
				expect(String.fromCodePoint(found).normalize('NFKC')).toBe(String.fromCodePoint(letter));
			}
		expect(checked).toBe(139);
		expect(arabicPresentationForm(0x628, 'init')).toBe(0xfe91);
		expect(arabicPresentationForm(0x64a, 'medi')).toBe(0xfef4);
	});

	it('knows the lam-alef ligatures', () => {
		for (const alef of [0x622, 0x623, 0x625, 0x627])
			for (const joined of [false, true])
				expect(String.fromCodePoint(lamAlefForm(alef, joined)!).normalize('NFKC')).toBe(
					`\u0644${String.fromCodePoint(alef)}`.normalize('NFKC'),
				);
		expect(lamAlefForm(0x628, false)).toBeUndefined();
	});
});
