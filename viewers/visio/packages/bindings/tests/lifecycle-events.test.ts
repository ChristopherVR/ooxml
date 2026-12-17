// Phase A lifecycle parity: every adapter forwards `theme` and `themeColors`, and surfaces
// `dirty-change` and `mode-change` through its native output as well as the `events` map.
import { beforeEach, expect, it, vi } from 'vitest';
import { current, emit, reset } from './mock-binding';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { createApp, h, nextTick } from 'vue';
import { createComponent as solidComponent } from 'solid-js';
import { render } from 'solid-js/web';
import { mount, unmount, flushSync, tick } from 'svelte';
import '@angular/compiler';
import { createApplication } from '@angular/platform-browser';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { VisioViewer as ReactViewer } from '../src/react';
import { VisioViewer as VueViewer } from '../src/vue';
import { VisioViewer as SolidViewer } from '../src/solid';
import { VisioViewerComponent } from '../src/angular';
import { createVisioViewer } from '../src/vanilla';
import SvelteViewer from '../src/VisioViewer.svelte';

beforeEach(reset);
const host = () => document.body.appendChild(document.createElement('div'));
const colors = { accent: '#0f6cbd' };
const fireLifecycle = () => {
	emit('dirty-change', true);
	emit('mode-change', 'view');
};
const expectForwarded = () => {
	expect(current().options.theme).toBe('dark');
	expect(current().options.themeColors).toEqual(colors);
};

it('React forwards theme and both lifecycle events', async () => {
	const events = { 'dirty-change': vi.fn(), 'mode-change': vi.fn() };
	const root = createRoot(host());
	await act(async () =>
		root.render(createElement(ReactViewer, { theme: 'dark', themeColors: colors, events })),
	);
	expectForwarded();
	fireLifecycle();
	expect(events['dirty-change']).toHaveBeenCalledWith(true);
	expect(events['mode-change']).toHaveBeenCalledWith('view');
	// Dropping the theme returns the viewer to the page's theme.
	await act(async () => root.render(createElement(ReactViewer, { events })));
	expect(current().options.theme).toBe('auto');
	expect(current().options.themeColors).toBeNull();
	await act(async () => root.unmount());
});

it('Vue forwards theme and emits dirty-change and mode-change', async () => {
	const onDirtyChange = vi.fn();
	const onModeChange = vi.fn();
	const app = createApp({
		render: () => h(VueViewer, { theme: 'dark', themeColors: colors, onDirtyChange, onModeChange }),
	});
	app.mount(host());
	await nextTick();
	expectForwarded();
	fireLifecycle();
	expect(onDirtyChange).toHaveBeenCalledWith(true);
	expect(onModeChange).toHaveBeenCalledWith('view');
	app.unmount();
});

it('Solid forwards theme and both lifecycle events', () => {
	const events = { 'dirty-change': vi.fn(), 'mode-change': vi.fn() };
	const dispose = render(
		() => solidComponent(SolidViewer, { theme: 'dark', themeColors: colors, events }),
		host(),
	);
	expectForwarded();
	fireLifecycle();
	expect(events['dirty-change']).toHaveBeenCalledWith(true);
	expect(events['mode-change']).toHaveBeenCalledWith('view');
	dispose();
});

it('Angular takes theme inputs and emits dirtyChange and modeChange outputs', async () => {
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const component = createComponent(VisioViewerComponent, {
		environmentInjector: app.injector,
		hostElement: host(),
	});
	component.setInput('theme', 'dark');
	component.setInput('themeColors', colors);
	const dirty = vi.fn();
	const mode = vi.fn();
	component.instance.dirtyChange.subscribe(dirty);
	component.instance.modeChange.subscribe(mode);
	app.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	expectForwarded();
	fireLifecycle();
	expect(dirty).toHaveBeenCalledWith(true);
	expect(mode).toHaveBeenCalledWith('view');
	component.destroy();
	app.destroy();
});

it('Svelte forwards theme and both lifecycle events', async () => {
	const events = { 'dirty-change': vi.fn(), 'mode-change': vi.fn() };
	const viewer = mount(SvelteViewer, {
		target: host(),
		props: { theme: 'dark', themeColors: colors, events },
	});
	flushSync();
	await tick();
	expectForwarded();
	fireLifecycle();
	expect(events['dirty-change']).toHaveBeenCalledWith(true);
	expect(events['mode-change']).toHaveBeenCalledWith('view');
	await unmount(viewer);
});

it('vanilla controller: callback slots, on(), setters, state and an idempotent destroy', () => {
	const onDirtyChange = vi.fn();
	const onModeChange = vi.fn();
	const onReady = vi.fn();
	const viewer = createVisioViewer(host(), {
		theme: 'dark',
		themeColors: colors,
		onReady,
		onDirtyChange,
		onModeChange,
	});
	expect(onReady).toHaveBeenCalledWith(viewer);
	expectForwarded();
	// Callback slots are not element properties.
	expect(current().options).not.toHaveProperty('onDirtyChange');
	const listener = vi.fn();
	const off = viewer.on('dirty-change', listener);
	fireLifecycle();
	expect(onDirtyChange).toHaveBeenCalledWith(true);
	expect(onModeChange).toHaveBeenCalledWith('view');
	expect(listener).toHaveBeenCalledWith(true);
	off();
	emit('dirty-change', false);
	expect(listener).toHaveBeenCalledTimes(1);
	viewer.setTheme('light', null);
	expect(current().options.theme).toBe('light');
	expect(current().options.themeColors).toBeNull();
	viewer.setReadOnly(true);
	expect(current().options.readOnly).toBe(true);
	expect(viewer.getState()).toMatchObject({ pageIndex: 0 });
	const seen = vi.fn();
	viewer.subscribe(seen);
	expect(seen).toHaveBeenCalledTimes(1);
	expect(viewer.exportVsdx().dirty).toBe(true);
	viewer.destroy();
	viewer.destroy();
	expect(current().destroy).toHaveBeenCalledTimes(1);
	expect(viewer.destroyed).toBe(true);
	expect(viewer.getState()).toBeNull();
	expect(() => viewer.exportVsdx()).toThrow();
	expect(() => viewer.setLocale('fr')).toThrow();
});
