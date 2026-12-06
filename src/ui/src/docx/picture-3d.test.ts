// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { applyPicture3d } from './picture-3d';

const frame = () => {
	const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
	svg.innerHTML = '<defs></defs><path d="M0 0H10V10H0Z"/>';
	return svg;
};

describe('applyPicture3d', () => {
	it('lights a bevel with the shared bevel filter', () => {
		const svg = frame();
		applyPicture3d(
			svg,
			{ shape: { bevelTopType: 'circle', bevelTopWidth: 254000, bevelTopHeight: 254000 } },
			160,
			80,
		);
		const filter = svg.querySelector('defs filter')!;
		expect(filter.querySelector('feDiffuseLighting')).not.toBeNull();
		expect(svg.querySelector(`g[filter="url(#${filter.id})"] path`)).not.toBeNull();
	});

	it('turns the picture with the camera', () => {
		const svg = frame();
		applyPicture3d(svg, { scene: { cameraPreset: 'perspectiveRelaxed' } }, 160, 80);
		expect(svg.style.transform).toMatch(/matrix3d|rotate/);
		const flat = frame();
		applyPicture3d(flat, { scene: { cameraPreset: 'orthographicFront' } }, 160, 80);
		expect(flat.style.transform).toBe('');
	});
});
