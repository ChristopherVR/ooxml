import { expect, it } from 'vitest';
import { objectText } from './strings';

it('names the parts of the dialog as Office does in each language', () => {
	const words = ['en', 'fr', 'de', 'es', 'zh-CN', 'ja', 'ko'].map((locale) => {
		const t = objectText(locale);
		return [t('Create New'), t('Display as icon')];
	});
	expect(words.every(([title, icon]) => title && icon)).toBe(true);
	expect(new Set(words.map(([title]) => title)).size).toBe(7);
	expect(objectText('ja')('Create New')).toBe('新規作成');
});

it('fills in the name of an object, also one that looks like a pattern', () => {
	const text = objectText('en')(
		'This page cannot edit "{name}" ({type}). You can save a copy and open it in another app. The object in this file stays as it is.',
		{ name: '$& {type}', type: 'Word Document' },
	);
	expect(text).toContain('cannot edit "$& {type}" (Word Document)');
});
