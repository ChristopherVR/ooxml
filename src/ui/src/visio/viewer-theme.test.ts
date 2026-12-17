import { afterEach, expect, it } from 'vitest';
import { demoDocument, visioThemeColorVars } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';

afterEach(() => document.body.replaceChildren());

it('scopes theme to the viewer and removes only the scope it set', () => {
	const host = document.body.appendChild(document.createElement('div'));
	const viewer = mountViewer(host, { document: structuredClone(demoDocument), theme: 'dark' });
	const element = viewer.element;
	expect(element.getAttribute('data-office-theme')).toBe('dark');
	expect(element.getAttribute('theme')).toBe('dark');
	viewer.update({ theme: 'auto' });
	expect(element.hasAttribute('data-office-theme')).toBe(false);
	expect(element.hasAttribute('theme')).toBe(false);
	// A scope the host set itself is left alone.
	element.setAttribute('data-office-theme', 'light');
	viewer.update({ theme: 'auto' });
	expect(element.getAttribute('data-office-theme')).toBe('light');
	// The attribute drives the property too.
	element.setAttribute('theme', 'dark');
	expect(element.theme).toBe('dark');
	viewer.destroy();
});

it('applies themeColors as --vv-* overrides, clears stale ones and keeps the drawing', () => {
	const host = document.body.appendChild(document.createElement('div'));
	const drawing = structuredClone(demoDocument);
	const viewer = mountViewer(host, { document: drawing, themeColors: { accent: '#0f6cbd' } });
	const style = viewer.element.style;
	expect(style.getPropertyValue('--vv-accent')).toBe('#0f6cbd');
	viewer.update({ themeColors: { statusBackground: 'navy' } });
	expect(style.getPropertyValue('--vv-accent')).toBe('');
	expect(style.getPropertyValue('--vv-status-background')).toBe('navy');
	viewer.update({ themeColors: null });
	expect(style.getPropertyValue('--vv-status-background')).toBe('');
	expect(viewer.element.document).toBe(drawing);
	viewer.destroy();
});

it('refuses values that could inject CSS', () => {
	expect(visioThemeColorVars({ accent: 'red; color: blue', ink: ' #111 ', border: '' })).toEqual({
		'--vv-ink': '#111',
	});
});
