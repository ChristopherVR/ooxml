/**
 * Tests for {@link isExternalTarget} and the relationship registry's
 * `TargetMode="External"` decision.
 *
 * Covers PK-H4 — the legacy regex only recognised `https?:|mailto:|ftp:|file:`,
 * which silently dropped `TargetMode="External"` for `tel:`, `ms-teams:`,
 * `skype:`, and any other non-allowlisted scheme. The new policy uses
 * RFC 3986 §3.1 generic scheme detection.
 */

import { describe, expect, it } from 'vitest';

import type { XmlObject } from '../../types';
import { PptxSlideRelationshipRegistry, isExternalTarget } from './PptxSlideRelationshipRegistry';
import { at } from '../../../test-support/access';

describe('isExternalTarget', () => {
	it('treats common URL schemes as external', () => {
		expect(isExternalTarget('https://example.com')).toBeTruthy();
		expect(isExternalTarget('http://example.com')).toBeTruthy();
		expect(isExternalTarget('mailto:hi@example.com')).toBeTruthy();
		expect(isExternalTarget('ftp://server/file')).toBeTruthy();
		expect(isExternalTarget('file:///c:/x.txt')).toBeTruthy();
	});

	it('treats office/messaging schemes as external (PK-H4)', () => {
		expect(isExternalTarget('tel:+1-800-555')).toBeTruthy();
		expect(isExternalTarget('ms-teams://l/chat/0')).toBeTruthy();
		expect(isExternalTarget('skype:user?call')).toBeTruthy();
		expect(isExternalTarget('callto:user')).toBeTruthy();
		expect(isExternalTarget('webcal://example.com/cal.ics')).toBeTruthy();
	});

	it('treats relative package paths as internal', () => {
		expect(isExternalTarget('slides/slide1.xml')).toBeFalsy();
		expect(isExternalTarget('../theme/theme1.xml')).toBeFalsy();
		expect(isExternalTarget('./image.png')).toBeFalsy();
		expect(isExternalTarget('/ppt/slides/slide1.xml')).toBeFalsy();
	});

	it('rejects schemes that contain a slash before the colon', () => {
		// `path/to/file:something` is not a URL scheme — it's a relative path.
		expect(isExternalTarget('path/to/file:something')).toBeFalsy();
	});

	it('rejects empty / whitespace-only targets', () => {
		expect(isExternalTarget('')).toBeFalsy();
		expect(isExternalTarget('   ')).toBeFalsy();
	});
});

describe('pptxSlideRelationshipRegistry', () => {
	it('marks tel: and ms-teams: hyperlinks as External', () => {
		const relationships: XmlObject[] = [];
		const registry = new PptxSlideRelationshipRegistry({ relationships });

		registry.resolveHyperlinkRelationshipId('tel:+1-800-555');
		registry.resolveHyperlinkRelationshipId('ms-teams://l/chat/abc');

		expect(relationships).toHaveLength(2);
		expect(at(relationships, 0)['@_TargetMode']).toBe('External');
		expect(at(relationships, 1)['@_TargetMode']).toBe('External');
	});

	it('does not mark relative targets as External', () => {
		const relationships: XmlObject[] = [];
		const registry = new PptxSlideRelationshipRegistry({ relationships });
		registry.resolveHyperlinkRelationshipId('../slides/slide2.xml');
		expect(at(relationships, 0)['@_TargetMode']).toBeUndefined();
	});

	it('keeps an id for its own kind of relationship and gives another kind a new one', () => {
		const base = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const relationships: XmlObject[] = [
			{ '@_Id': 'rId1', '@_Type': `${base}/slideLayout`, '@_Target': '../slideLayouts/a.xml' },
			{ '@_Id': 'rId2', '@_Type': `${base}/video`, '@_Target': '../media/a.mp4' },
		];
		const registry = new PptxSlideRelationshipRegistry({ relationships });
		expect(registry.ownRelationshipId('rId1', `${base}/image`)).toBe('rId3');
		const media = 'http://schemas.microsoft.com/office/2007/relationships/media';
		expect(registry.ownRelationshipId('rId2', media)).toBe('rId2');
		expect(registry.ownRelationshipId('rId5', `${base}/image`)).toBe('rId5');
		registry.upsertRelationship('rId4', `${base}/image`, '../media/a.png');
		expect(registry.ownRelationshipId(undefined, `${base}/image`)).toBe('rId5');
	});

	it('finds the relationship to a part in a Strict file too, and never one of another type', () => {
		const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
		const base = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const relationships: XmlObject[] = [
			{ '@_Id': 'rId1', '@_Type': `${strict}/audio`, '@_Target': '../media/a.png' },
			{ '@_Id': 'rId2', '@_Type': `${strict}/image`, '@_Target': '../media/a.png' },
		];
		const registry = new PptxSlideRelationshipRegistry({ relationships });
		expect(registry.relationshipIdFor(`${base}/image`, '../media/a.png')).toBe('rId2');
		expect(registry.relationshipIdFor(`${base}/video`, '../media/a.png')).toBe('rId3');
		expect(relationships).toHaveLength(3);
	});
});
