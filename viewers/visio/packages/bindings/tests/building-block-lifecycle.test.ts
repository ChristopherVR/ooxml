// Building-block lifecycle parity: every adapter maps the controller's `dirty-change` and
// `mode-change` transitions to `onDirtyChange` / `onModeChange`, and exposes action availability.
import { afterEach, expect, it, vi } from 'vitest';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { createApp, defineComponent, h, nextTick } from 'vue';
import { createRoot as createSolidRoot } from 'solid-js';
import '@angular/compiler';
import { createApplication } from '@angular/platform-browser';
import { Component, createComponent, provideZonelessChangeDetection } from '@angular/core';
import { ViewerController } from 'ooxml-ui/visio';
import { buildingBlockEvents } from '../src/building-blocks';
import { createViewerBuildingBlocks as vanillaBlocks } from '../src/vanilla-building-blocks';
import { useViewerBuildingBlocks as useReactBlocks } from '../../react/src/building-blocks';
import { useViewerBuildingBlocks as useVueBlocks } from '../../vue/src/building-blocks';
import { createViewerBuildingBlocks as solidBlocks } from '../../solid/src/building-blocks';
import {
	ViewerBuildingBlocks,
	createViewerBuildingBlocks as angularBlocks,
} from '../../angular/src/building-blocks';

type Listener = Parameters<ViewerController['onEvent']>[0];
/** Captures the controller event listeners the adapter registers, to fire transitions directly. */
function captureEvents() {
	const listeners: Listener[] = [];
	const original = ViewerController.prototype.onEvent;
	const spy = vi.spyOn(ViewerController.prototype, 'onEvent').mockImplementation(function (
		this: ViewerController,
		listener: Listener,
	) {
		listeners.push(listener);
		return original.call(this, listener);
	});
	return {
		fire(name: 'dirty-change' | 'mode-change', detail: boolean | 'edit' | 'view') {
			for (const listener of listeners) (listener as (n: string, d: unknown) => void)(name, detail);
		},
		spy,
	};
}
afterEach(() => vi.restoreAllMocks());
const callbacks = () => ({ onDirtyChange: vi.fn(), onModeChange: vi.fn() });
const expectCalled = (spies: ReturnType<typeof callbacks>) => {
	expect(spies.onDirtyChange).toHaveBeenCalledWith(true);
	expect(spies.onModeChange).toHaveBeenCalledWith('edit');
};

it('buildingBlockEvents calls the latest callbacks only', () => {
	const first = callbacks();
	let options: ReturnType<typeof callbacks> = first;
	const listener = buildingBlockEvents(() => options);
	const second = callbacks();
	options = second;
	listener('dirty-change', true);
	listener('mode-change', 'edit');
	expect(first.onDirtyChange).not.toHaveBeenCalled();
	expectCalled(second);
});

it('vanilla building blocks map transitions and expose actions', () => {
	const events = captureEvents();
	const spies = callbacks();
	const blocks = vanillaBlocks(spies);
	events.fire('dirty-change', true);
	events.fire('mode-change', 'edit');
	expectCalled(spies);
	expect(blocks.toolbarProps.actions.undo).toMatchObject({ available: false, reason: 'not-ready' });
	expect(blocks.toolbarProps.actions.openFile.reason).toBe('not-enabled');
	blocks.destroy();
});

it('React building blocks map transitions', async () => {
	const events = captureEvents();
	const spies = callbacks();
	let actions: unknown;
	function Host() {
		const blocks = useReactBlocks(spies);
		actions = blocks.toolbarProps.actions;
		return null;
	}
	const root = createRoot(document.body.appendChild(document.createElement('div')));
	await act(async () => root.render(createElement(Host)));
	events.fire('dirty-change', true);
	events.fire('mode-change', 'edit');
	expectCalled(spies);
	expect(actions).toHaveProperty('paste.reason', 'not-ready');
	await act(async () => root.unmount());
});

it('Vue building blocks map transitions', async () => {
	const events = captureEvents();
	const spies = callbacks();
	const app = createApp(
		defineComponent({
			setup() {
				useVueBlocks(spies);
				return () => h('div');
			},
		}),
	);
	app.mount(document.body.appendChild(document.createElement('div')));
	await nextTick();
	events.fire('dirty-change', true);
	events.fire('mode-change', 'edit');
	expectCalled(spies);
	app.unmount();
});

it('Solid building blocks map transitions', () => {
	const events = captureEvents();
	const spies = callbacks();
	createSolidRoot((dispose) => {
		solidBlocks(() => spies);
		events.fire('dirty-change', true);
		events.fire('mode-change', 'edit');
		dispose();
	});
	expectCalled(spies);
});

it('Angular building blocks emit dirtyChange and modeChange and call the options', async () => {
	const events = captureEvents();
	const spies = callbacks();
	@Component({ standalone: true, template: '', providers: [ViewerBuildingBlocks] })
	class Host {
		readonly blocks = angularBlocks(() => spies);
	}
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const component = createComponent(Host, { environmentInjector: app.injector });
	app.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	const mode = vi.fn();
	component.instance.blocks.modeChange.subscribe(mode);
	events.fire('dirty-change', true);
	events.fire('mode-change', 'edit');
	expectCalled(spies);
	expect(mode).toHaveBeenCalledWith('edit');
	expect(component.instance.blocks.toolbarProps().actions.draw.reason).toBe('not-ready');
	component.destroy();
	app.destroy();
});
