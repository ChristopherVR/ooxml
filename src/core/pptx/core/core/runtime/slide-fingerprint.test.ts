import { describe, it, expect } from 'vitest';

import type { PptxSlide, XmlObject } from '../../types';
import {
	fingerprintSlide,
	recordSlideFingerprints,
	SlideFingerprintPass,
	slideMatchesFingerprint,
} from './slide-fingerprint';
import { at } from '../../../test-support/access';

/**
 * The fingerprint is the only thing standing between "we stopped rewriting
 * untouched slides" and "we silently dropped the user's edit". Every test here
 * is about one of those two failure directions:
 *
 * - a change the hash CANNOT see is lost work;
 * - a non-change the hash reacts to is only a wasted write.
 *
 * So the bar for "different slides hash differently" is exhaustive, and the
 * bar for "equivalent slides hash the same" covers exactly the equivalences
 * the five bindings actually produce (spread-reordered keys, explicit
 * `undefined`, and the position field the save pipeline rewrites itself).
 */
const baseSlide = (): PptxSlide =>
	({
		id: 'ppt/slides/slide1.xml',
		rId: 'rId2',
		slideNumber: 1,
		elements: [
			{
				id: 'el-1',
				type: 'text',
				x: 10,
				y: 20,
				width: 100,
				height: 50,
				text: 'Hello',
				textSegments: [{ text: 'Hello', bold: false }],
			},
			{ id: 'el-2', type: 'shape', x: 0, y: 0, width: 10, height: 10, shapeType: 'rect' },
		],
	}) as unknown as PptxSlide;

describe('fingerprintSlide', () => {
	it('is stable for the same content', () => {
		expect(fingerprintSlide(baseSlide())).toBe(fingerprintSlide(baseSlide()));
	});

	it('produces a fixed digest for text, bytes and sampled payloads', () => {
		// A regression check for performance work on the hasher, not a compatibility promise: digests
		// are never persisted, so a deliberate change to the hash may re-pin this value.
		const slide = {
			...baseSlide(),
			media: new Uint8Array([1, 2, 3, 250]),
			video: new Uint8Array((1 << 20) + 5).map((_, index) => index % 251),
			notes: 'a'.repeat((1 << 20) + 7),
		} as unknown as PptxSlide;
		expect(fingerprintSlide(slide)).toBe('53eaa80415312158');
	});

	it('ignores key order, because every binding rebuilds slides by spreading', () => {
		const slide = baseSlide();
		const reordered = Object.fromEntries(Object.entries(slide).reverse()) as unknown as PptxSlide;
		expect(fingerprintSlide(reordered)).toBe(fingerprintSlide(slide));
	});

	it('treats an explicitly-undefined key as an absent key', () => {
		const slide = baseSlide();
		const withUndefined = { ...slide, notes: undefined, backgroundColor: undefined } as PptxSlide;
		expect(fingerprintSlide(withUndefined)).toBe(fingerprintSlide(slide));
	});

	it('ignores isDirty and slideNumber, which the save pipeline sets itself', () => {
		const slide = baseSlide();
		expect(fingerprintSlide({ ...slide, isDirty: true })).toBe(fingerprintSlide(slide));
		expect(fingerprintSlide({ ...slide, slideNumber: 9 })).toBe(fingerprintSlide(slide));
	});

	it('reacts to a nested text edit', () => {
		const slide = baseSlide();
		const edited = {
			...slide,
			elements: slide.elements.map((element, index) =>
				index === 0 ? { ...element, text: 'Goodbye' } : element,
			),
		} as PptxSlide;
		expect(fingerprintSlide(edited)).not.toBe(fingerprintSlide(slide));
	});

	it('reacts to a change deep inside a run style', () => {
		const slide = baseSlide();
		const edited = structuredClone(slide);
		at(
			(edited.elements[0] as unknown as { textSegments: { bold: boolean }[] }).textSegments,
			0,
		).bold = true;
		expect(fingerprintSlide(edited)).not.toBe(fingerprintSlide(slide));
	});

	it('reacts to a moved element, a deleted element and a reordered spTree', () => {
		const slide = baseSlide();
		const moved = structuredClone(slide);
		(moved.elements[1] as unknown as { x: number }).x = 1;
		const deleted = { ...slide, elements: slide.elements.slice(0, 1) } as PptxSlide;
		const reordered = { ...slide, elements: [...slide.elements].reverse() } as PptxSlide;
		const original = fingerprintSlide(slide);
		expect(fingerprintSlide(moved)).not.toBe(original);
		expect(fingerprintSlide(deleted)).not.toBe(original);
		expect(fingerprintSlide(reordered)).not.toBe(original);
	});

	it('distinguishes an added key from an absent one, however new the field is', () => {
		const slide = baseSlide();
		const extended = { ...slide, somethingNobodyHasWrittenYet: 1 } as unknown as PptxSlide;
		expect(fingerprintSlide(extended)).not.toBe(fingerprintSlide(slide));
	});

	it('distinguishes types that stringify alike', () => {
		const asNumber = { ...baseSlide(), rId: 5 } as unknown as PptxSlide;
		const asString = { ...baseSlide(), rId: '5' } as unknown as PptxSlide;
		expect(fingerprintSlide(asNumber)).not.toBe(fingerprintSlide(asString));
	});

	it('sees values swapped between keys, which an order-free record hash must not miss', () => {
		const slide = baseSlide();
		const element = at(slide.elements, 0);
		const swapped = {
			...slide,
			elements: [{ ...element, x: element.y, y: element.x }, at(slide.elements, 1)],
		} as unknown as PptxSlide;
		expect(fingerprintSlide(swapped)).not.toBe(fingerprintSlide(slide));
		const moved = { ...slide, rId: undefined, notesRId: slide.rId } as unknown as PptxSlide;
		expect(fingerprintSlide(moved)).not.toBe(fingerprintSlide(slide));
	});

	it('sees a change in raw passthrough XML', () => {
		const slide = { ...baseSlide(), rawXml: { 'p:sld': { 'p:cSld': { '@_name': 'A' } } } };
		const edited = { ...baseSlide(), rawXml: { 'p:sld': { 'p:cSld': { '@_name': 'B' } } } };
		expect(fingerprintSlide(edited as PptxSlide)).not.toBe(fingerprintSlide(slide as PptxSlide));
	});

	it('sees a change in binary payload bytes', () => {
		const slide = { ...baseSlide(), thumbnail: new Uint8Array([1, 2, 3]) };
		const edited = { ...baseSlide(), thumbnail: new Uint8Array([1, 2, 4]) };
		expect(fingerprintSlide(edited as PptxSlide)).not.toBe(fingerprintSlide(slide as PptxSlide));
	});

	it('terminates on a cyclic model instead of overflowing the stack', () => {
		const slide = baseSlide() as unknown as Record<string, unknown>;
		const loop: Record<string, unknown> = { name: 'group' };
		loop.self = loop;
		slide.custom = loop;
		expect(() => fingerprintSlide(slide as unknown as PptxSlide)).not.toThrow();
	});

	it('refuses to claim a slide it could not hash is unchanged', () => {
		// A throwing getter (or XML deep enough to exhaust the stack) means the
		// walk cannot prove anything, so the answer must never match a baseline.
		const slide = baseSlide() as unknown as Record<string, unknown>;
		Object.defineProperty(slide, 'hostile', {
			enumerable: true,
			get() {
				throw new Error('no');
			},
		});
		const first = fingerprintSlide(slide as unknown as PptxSlide);
		expect(first).toContain('unhashable');
		expect(fingerprintSlide(slide as unknown as PptxSlide)).not.toBe(first);
	});

	it('hashes a subtree shared by reference as its copies, and sees an edit inside it', () => {
		const shared = {
			'a:rPr': { '@_sz': '1800', 'a:solidFill': { 'a:srgbClr': { '@_val': 'FF0000' } } },
		};
		const slide = (left: unknown, right: unknown) =>
			({ ...baseSlide(), rawXml: { left, right, again: [left, right] } }) as unknown as PptxSlide;
		const sharing = slide(shared, shared);
		const copies = slide(structuredClone(shared), JSON.parse(JSON.stringify(shared)));
		expect(fingerprintSlide(sharing)).toBe(fingerprintSlide(copies));
		const before = fingerprintSlide(sharing);
		shared['a:rPr']['a:solidFill']['a:srgbClr']['@_val'] = '00FF00';
		expect(fingerprintSlide(sharing)).not.toBe(before);
	});

	it('hashes a deeply shared structure in linear time', () => {
		// Each level holds the next twice: 2^60 paths, 61 distinct objects.
		let node: Record<string, unknown> = { leaf: 'text' };
		for (let level = 0; level < 60; level++) node = { first: node, second: node, level };
		const slide = { ...baseSlide(), rawXml: node } as unknown as PptxSlide;
		const start = performance.now();
		const fingerprint = fingerprintSlide(slide);
		expect(performance.now() - start).toBeLessThan(1000);
		expect(fingerprint).not.toContain('unhashable');
	});

	it('ignores callbacks, whose identity changes on every render', () => {
		const slide = { ...baseSlide(), onThing: () => 1 } as unknown as PptxSlide;
		const other = { ...baseSlide(), onThing: () => 2 } as unknown as PptxSlide;
		expect(fingerprintSlide(slide)).toBe(fingerprintSlide(other));
	});
});

describe('slideMatchesFingerprint', () => {
	it('reads a shared subtree once in a pass and observes in-place edits in the next pass', () => {
		let reads = 0;
		let name = 'Original';
		const rawXml = {
			get title() {
				reads++;
				return name;
			},
		};
		const first = { ...baseSlide(), rawXml };
		const second = { ...first, id: 'ppt/slides/slide2.xml' };
		const baseline = new Map<string, string>();
		recordSlideFingerprints(baseline, [first, second]);
		expect(reads).toBe(1);
		const pass = new SlideFingerprintPass();
		expect(slideMatchesFingerprint(baseline, first, pass)).toBe(true);
		expect(slideMatchesFingerprint(baseline, second, pass)).toBe(true);
		expect(reads).toBe(2);
		name = 'Edited';
		pass.clear();
		expect(slideMatchesFingerprint(baseline, first, pass)).toBe(false);
		expect(slideMatchesFingerprint(baseline, second, pass)).toBe(false);
		expect(reads).toBe(3);
	});

	it('keeps standalone fingerprints for cycles seen from different slides', () => {
		const a: XmlObject = { letter: 'a' };
		const b: XmlObject = { letter: 'b', other: a };
		a.other = b;
		const first = { ...baseSlide(), rawXml: a };
		const second = { ...baseSlide(), id: 'ppt/slides/slide2.xml', rawXml: b };
		const baseline = new Map<string, string>();
		recordSlideFingerprints(baseline, [first, second]);
		expect(baseline.get(first.id)).toBe(fingerprintSlide(first));
		expect(baseline.get(second.id)).toBe(fingerprintSlide(second));
	});

	it('matches a recorded slide and rejects an edited one', () => {
		const fingerprints = new Map<string, string>();
		const slide = baseSlide();
		recordSlideFingerprints(fingerprints, [slide]);
		expect(slideMatchesFingerprint(fingerprints, slide)).toBeTruthy();
		// The bindings hand `save()` a NEW object every time; content decides.
		expect(slideMatchesFingerprint(fingerprints, { ...slide })).toBeTruthy();
		expect(slideMatchesFingerprint(fingerprints, { ...slide, notes: 'new' })).toBeFalsy();
	});

	it('matches reordered two-key XML nodes and sees an in-place edit', () => {
		const rawXml = { 'p:cSld': { '@_name': 'A', '@_id': '1' } };
		const slide = { ...baseSlide(), rawXml };
		const fingerprints = new Map<string, string>();
		recordSlideFingerprints(fingerprints, [slide]);
		expect(
			slideMatchesFingerprint(fingerprints, {
				...slide,
				rawXml: { 'p:cSld': { '@_id': '1', '@_name': 'A' } },
			}),
		).toBe(true);
		rawXml['p:cSld']['@_name'] = 'B';
		expect(slideMatchesFingerprint(fingerprints, slide)).toBe(false);
	});

	it('never claims a slide it has never seen is unchanged', () => {
		expect(slideMatchesFingerprint(new Map(), baseSlide())).toBeFalsy();
	});
});
