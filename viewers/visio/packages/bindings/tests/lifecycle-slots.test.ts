// Phase B: the standard lifecycle slots (`onReady`, `onDirtyChange`...) come from the shared
// contract and fire exactly once per event in every adapter, and each adapter's reactive state
// reads the contract's state store.
import { beforeEach, expect, it, vi } from 'vitest';
import { current, emit, reset, setState } from './mock-binding';
import { act, createElement, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { createApp, h, nextTick, shallowRef } from 'vue';
import { createComponent as solidComponent, createRoot as solidRoot, createSignal } from 'solid-js';
import { render } from 'solid-js/web';
import { mount, unmount, flushSync, tick } from 'svelte';
import '@angular/compiler';
import { createApplication } from '@angular/platform-browser';
import { createComponent, provideZonelessChangeDetection } from '@angular/core';
import { stateOf } from 'ooxml-ui/bindings';
import { VisioViewer as ReactViewer } from '../src/react';
import { VisioViewer as VueViewer, useVisioViewerState as useVueState } from '../src/vue';
import { VisioViewer as SolidViewer, createVisioViewerState } from '../src/solid';
import { VisioViewerComponent, VisioViewerSignalsComponent } from '../src/angular';
import { VIEWER_CONTRACT, type ViewerHandle } from '../src/common';
import RunesHarness from './RunesHarness.svelte';

beforeEach(reset);
const host = () => document.body.appendChild(document.createElement('div'));
const slots = () => ({
	onReady: vi.fn(),
	onDirtyChange: vi.fn(),
	onModeChange: vi.fn(),
	onZoomChange: vi.fn(),
	onSelectionChange: vi.fn(),
	onLoad: vi.fn(),
	onError: vi.fn(),
});
const fireAll = () => {
	emit('dirty-change', true);
	emit('mode-change', 'edit');
	emit('zoom-change', 2);
	emit('selection-change', []);
	emit('document-error', new Error('bad'));
};
const expectOnce = (callbacks: ReturnType<typeof slots>) => {
	expect(callbacks.onReady).toHaveBeenCalledTimes(1);
	expect(callbacks.onDirtyChange).toHaveBeenCalledTimes(1);
	expect(callbacks.onDirtyChange).toHaveBeenCalledWith(true);
	expect(callbacks.onModeChange).toHaveBeenCalledWith('edit');
	expect(callbacks.onModeChange).toHaveBeenCalledTimes(1);
	expect(callbacks.onZoomChange).toHaveBeenCalledTimes(1);
	expect(callbacks.onSelectionChange).toHaveBeenCalledTimes(1);
	expect(callbacks.onError).toHaveBeenCalledTimes(1);
};

it('the contract declares the controller as its state and every standard slot', () => {
	expect(Object.keys(VIEWER_CONTRACT.lifecycle ?? {})).toEqual([
		'onReady',
		'onLoad',
		'onError',
		'onDirtyChange',
		'onModeChange',
		'onZoomChange',
		'onSelectionChange',
	]);
	expect(VIEWER_CONTRACT.state).toBeDefined();
});

it('React calls each lifecycle slot once, beside the events map, and slots are not forwarded', async () => {
	const callbacks = slots();
	const events = { 'dirty-change': vi.fn() };
	const viewer = createRef<ViewerHandle>();
	const root = createRoot(host());
	await act(async () =>
		root.render(createElement(ReactViewer, { ref: viewer, events, ...callbacks })),
	);
	expect(callbacks.onReady).toHaveBeenCalledWith(viewer.current);
	fireAll();
	expectOnce(callbacks);
	expect(events['dirty-change']).toHaveBeenCalledTimes(1);
	// The handle carries the contract's state store.
	setState({ pageIndex: 5 });
	expect(stateOf(viewer.current)?.getSnapshot()).toMatchObject({ pageIndex: 5 });
	await act(async () => root.unmount());
	emit('dirty-change', false);
	expect(callbacks.onDirtyChange).toHaveBeenCalledTimes(1);
});

it('Vue emits ready and each kebab event once; the composable reads the contract state', async () => {
	const onReady = vi.fn();
	const onDirtyChange = vi.fn();
	const onModeChange = vi.fn();
	const viewer = shallowRef<ViewerHandle | null>(null);
	let state!: ReturnType<typeof useVueState>;
	const app = createApp({
		setup() {
			state = useVueState(viewer);
			return () => h(VueViewer, { ref: viewer, onReady, onDirtyChange, onModeChange });
		},
	});
	app.mount(host());
	await nextTick();
	expect(onReady).toHaveBeenCalledTimes(1);
	emit('dirty-change', true);
	emit('mode-change', 'edit');
	expect(onDirtyChange).toHaveBeenCalledTimes(1);
	expect(onModeChange).toHaveBeenCalledTimes(1);
	setState({ pageIndex: 4 });
	await nextTick();
	expect(state.value).toMatchObject({ pageIndex: 4 });
	app.unmount();
});

it('Solid (createSolidBinding) calls each slot once, keeps host attributes and state', () => {
	const callbacks = slots();
	const [handle, setHandle] = createSignal<ViewerHandle>();
	const target = host();
	let state!: ReturnType<typeof createVisioViewerState>;
	const dispose = solidRoot((disposeRoot) => {
		state = createVisioViewerState(handle);
		render(
			() =>
				solidComponent(SolidViewer, {
					class: 'diagram',
					style: { height: '40px' },
					'aria-label': 'Diagram',
					viewerRef: (value) => setHandle(() => value),
					...callbacks,
				}),
			target,
		);
		return disposeRoot;
	});
	const div = target.firstElementChild as HTMLDivElement;
	expect(div.className).toBe('diagram');
	expect(div.style.height).toBe('40px');
	expect(div.getAttribute('aria-label')).toBe('Diagram');
	expect(callbacks.onReady).toHaveBeenCalledTimes(1);
	fireAll();
	expectOnce(callbacks);
	setState({ pageIndex: 3 });
	expect(state()).toMatchObject({ pageIndex: 3 });
	target.textContent = '';
	dispose();
});

it.each([
	['decorators', VisioViewerComponent],
	['signals', VisioViewerSignalsComponent],
] as const)('Angular (%s): ready once, one dirtyChange, state signal', async (_, type) => {
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const component = createComponent<VisioViewerComponent | VisioViewerSignalsComponent>(type, {
		environmentInjector: app.injector,
		hostElement: host(),
	});
	component.setInput('zoom', 2);
	const ready = vi.fn();
	const dirty = vi.fn();
	component.instance.ready.subscribe(ready);
	component.instance.dirtyChange.subscribe(dirty);
	app.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	expect(current().options.zoom).toBe(2);
	expect(ready).toHaveBeenCalledTimes(1);
	emit('dirty-change', true);
	expect(dirty).toHaveBeenCalledTimes(1);
	setState({ pageIndex: 7 });
	expect(component.instance.state()).toMatchObject({ pageIndex: 7 });
	// A later input reaches the binding (ngOnChanges, or the signals component's effect).
	component.setInput('zoom', 3);
	component.changeDetectorRef.detectChanges();
	await app.whenStable();
	expect(current().options.zoom).toBe(3);
	component.destroy();
	expect(component.instance.state()).toBeNull();
	app.destroy();
});

it('Svelte slots fire once and useVisioViewerState (runes) follows the viewer', async () => {
	const onReady = vi.fn();
	const onDirtyChange = vi.fn();
	const onModeChange = vi.fn();
	const target = host();
	const harness = mount(RunesHarness, { target, props: { onReady, onDirtyChange, onModeChange } });
	flushSync();
	await tick();
	expect(onReady).toHaveBeenCalledTimes(1);
	emit('dirty-change', true);
	emit('mode-change', 'view');
	expect(onDirtyChange).toHaveBeenCalledTimes(1);
	expect(onModeChange).toHaveBeenCalledTimes(1);
	setState({ pageIndex: 2 });
	flushSync();
	expect(harness.page()).toBe(2);
	expect(target.querySelector('[data-page]')?.textContent).toBe('2');
	await unmount(harness);
});
