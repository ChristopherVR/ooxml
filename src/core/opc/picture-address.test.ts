import { expect, it } from 'vitest';
import { linkedPictureAddress, pictureAddress } from './picture-address';
import { RELATIONSHIP_TYPES } from './relationship-types';

it('offers only web addresses without credentials and of a bounded length', () => {
	expect(pictureAddress(' https://a.example/x.png ')).toBe('https://a.example/x.png');
	expect(pictureAddress('HTTP://a.example/x y.png')).toBe('http://a.example/x%20y.png');
	for (const bad of [
		'https://user:secret@a.example/x.png',
		'http://user@a.example/',
		'javascript:alert(1)',
		'data:image/png;base64,AA',
		'file:///C:/logo.png',
		'//a.example/x.png',
		'logo.png',
		'http://',
		'',
		undefined,
		{ toString: () => 'https://a.example/x.png' },
	])
		expect(pictureAddress(bad)).toBeUndefined();
	expect(pictureAddress(`https://a.example/${'x'.repeat(3000)}`)).toBeUndefined();
});

it('reads the address of an external image relationship and of no other', () => {
	const target = 'https://a.example/x.png';
	const type = RELATIONSHIP_TYPES.image;
	expect(linkedPictureAddress({ type, target, mode: 'External' })).toBe(target);
	expect(linkedPictureAddress({ type, target, mode: 'Internal' })).toBeUndefined();
	expect(
		linkedPictureAddress({ type: RELATIONSHIP_TYPES.hyperlink, target, mode: 'External' }),
	).toBeUndefined();
	expect(linkedPictureAddress(undefined)).toBeUndefined();
});
