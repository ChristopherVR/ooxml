import { describe, expect, it } from 'vitest';

import { connectorKind, connectorNeedsPath, svgLineCap } from './connector-style';

// ── connectorKind ──────────────────────────────────────────────────────────

describe('connectorKind', () => {
	it('classifies straight connectors', () => {
		expect(connectorKind('straightConnector1')).toBe('straight');
		expect(connectorKind('line')).toBe('straight');
		expect(connectorKind(undefined)).toBe('straight');
	});

	it('classifies bent connectors', () => {
		expect(connectorKind('bentConnector3')).toBe('bent');
	});

	it('classifies curved connectors', () => {
		expect(connectorKind('curvedConnector2')).toBe('curved');
	});
});

// ── connectorNeedsPath ──────────────────────────────────────────────────────

describe('connectorNeedsPath', () => {
	it('returns false for straight connectors', () => {
		expect(connectorNeedsPath('straightConnector1')).toBeFalsy();
		expect(connectorNeedsPath('line')).toBeFalsy();
		expect(connectorNeedsPath(undefined)).toBeFalsy();
	});

	it('returns true for bentConnector* variants', () => {
		expect(connectorNeedsPath('bentConnector2')).toBeTruthy();
		expect(connectorNeedsPath('bentConnector5')).toBeTruthy();
	});

	it('returns true for curvedConnector* variants', () => {
		expect(connectorNeedsPath('curvedConnector2')).toBeTruthy();
		expect(connectorNeedsPath('curvedConnector5')).toBeTruthy();
	});

	it('is case-insensitive', () => {
		expect(connectorNeedsPath('BentConnector3')).toBeTruthy();
		expect(connectorNeedsPath('CURVEDCONNECTOR2')).toBeTruthy();
	});
});

// ── svgLineCap ───────────────────────────────────────────────────────────────

describe('svgLineCap', () => {
	it('maps OOXML cap tokens to SVG stroke-linecap values', () => {
		expect(svgLineCap('flat')).toBe('butt');
		expect(svgLineCap('sq')).toBe('square');
		expect(svgLineCap('rnd')).toBe('round');
	});

	it('falls back to flat for an unset cap, like PowerPoint', () => {
		expect(svgLineCap(undefined)).toBe('butt');
	});
});
