// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	angularOutputs,
	bindElement,
	contractOptions,
	createBindingController,
	createStateStore,
	deferredHandle,
	followStore,
	lifecycleOptionNames,
	stateOf,
	type BindingContract,
	type StateSpec,
} from './index';
import { createElementState, handleState, readableState } from './element-state';
import {
	angularSignalOptions,
	signalInputDecorator,
	signalOutputDecorator,
	signalInputs,
} from './angular';
import { vueEmits } from './vue';

// A small element whose state is two attributes and whose events say when they change.
interface DemoState {
	dirty: boolean;
	zoom: number;
}
const DEMO_STATE: StateSpec<HTMLElement, DemoState> = {
	read: (element) => ({
		dirty: element.hasAttribute('dirty'),
		zoom: Number(element.getAttribute('zoom') ?? 1),
	}),
	events: ['dirty-change', 'zoom-change'],
};
function setDirty(element: HTMLElement, dirty: boolean): void {
	element.toggleAttribute('dirty', dirty);
	element.dispatchEvent(new CustomEvent('dirty-change', { detail: { dirty } }));
}

afterEach(() => document.body.replaceChildren());

describe('createStateStore', () => {
	it('is null until attached, keeps identity while unchanged and notifies on change', () => {
		const element = document.createElement('div');
		const store = createStateStore(DEMO_STATE);
		const onChange = vi.fn();
		const stop = store.subscribe(onChange);
		expect(store.getSnapshot()).toBeNull();
		store.attach(element);
		expect(onChange).toHaveBeenCalledTimes(1);
		const first = store.getSnapshot();
		expect(first).toEqual({ dirty: false, zoom: 1 });
		expect(store.getSnapshot()).toBe(first);
		element.dispatchEvent(new CustomEvent('zoom-change'));
		expect(onChange).toHaveBeenCalledTimes(1);
		setDirty(element, true);
		expect(onChange).toHaveBeenCalledTimes(2);
		expect(store.getSnapshot()).toEqual({ dirty: true, zoom: 1 });
		store.detach();
		expect(store.getSnapshot()).toBeNull();
		expect(onChange).toHaveBeenCalledTimes(3);
		setDirty(element, false);
		expect(onChange).toHaveBeenCalledTimes(3);
		stop();
	});
	it('follows an external source and stops it on detach', () => {
		const element = document.createElement('div');
		let fire = () => {};
		const unsubscribe = vi.fn();
		const store = createStateStore<HTMLElement, string>({
			read: (target) => target.title,
			subscribe: (_target, onChange) => {
				fire = onChange;
				return unsubscribe;
			},
		});
		const onChange = vi.fn();
		store.subscribe(onChange);
		store.attach(element);
		element.title = 'next';
		fire();
		expect(store.getSnapshot()).toBe('next');
		expect(onChange).toHaveBeenCalledTimes(2);
		store.detach();
		expect(unsubscribe).toHaveBeenCalledOnce();
	});
});

describe('createElementState', () => {
	it('exposes a current getter, a Svelte store contract and dispose', () => {
		const element = document.createElement('div');
		const state = createElementState(element, DEMO_STATE);
		const seen: (DemoState | null)[] = [];
		const stop = state.subscribe((value) => seen.push(value));
		setDirty(element, true);
		expect(state.current?.dirty).toBe(true);
		expect(seen.map((value) => value?.dirty)).toEqual([false, true]);
		stop();
		state.dispose();
		expect(state.current).toBeNull();
		const readable = readableState(state.store);
		const run = vi.fn();
		readable.subscribe(run)();
		expect(run).toHaveBeenCalledWith(null);
	});
});

interface Handle {
	readonly element: HTMLElement;
	readonly dirty: boolean;
}
const HANDLE = { element: 'get', dirty: { fallback: false } } as const;

function mountDemo(host: HTMLElement, _options: object) {
	const element = document.createElement('div');
	host.append(element);
	return {
		element,
		get dirty() {
			return element.hasAttribute('dirty');
		},
		update: vi.fn(),
		destroy: vi.fn(() => element.remove()),
	};
}

describe('createBindingController', () => {
	it('mounts, carries state on its handle, survives remount and calls onReady on mount', () => {
		const onReady = vi.fn();
		const controller = createBindingController<object, Handle>({
			handle: HANDLE,
			mount: mountDemo,
			contract: { state: DEMO_STATE, lifecycle: { onReady: 'mount' } },
		});
		const seen: (boolean | undefined)[] = [];
		const stop = followStore(controller.state, (value) =>
			seen.push((value as DemoState | null)?.dirty),
		);
		expect(stateOf(controller.handle)).toBe(controller.state);
		expect(controller.handle.dirty).toBe(false);
		const host = document.body.appendChild(document.createElement('div'));
		controller.mount(host, { onReady });
		expect(onReady).toHaveBeenCalledWith(controller.handle);
		setDirty(controller.handle.element, true);
		expect(controller.handle.dirty).toBe(true);
		controller.destroy();
		controller.destroy();
		expect(controller.handle.dirty).toBe(false);
		controller.mount(host, {});
		setDirty(controller.handle.element, true);
		expect(seen).toEqual([undefined, false, true, undefined, false, true]);
		stop();
		controller.destroy();
	});
	it('a handleState store resolves the handle on every call', () => {
		let handle: unknown = null;
		const store = handleState<DemoState>(() => handle);
		expect(store.getSnapshot()).toBeNull();
		expect(store.subscribe(() => {})).toBeTypeOf('function');
		const controller = createBindingController<object, Handle>({
			handle: HANDLE,
			mount: mountDemo,
			contract: { state: DEMO_STATE },
		});
		handle = controller.handle;
		controller.mount(document.body, {});
		expect(store.getSnapshot()).toEqual({ dirty: false, zoom: 1 });
		controller.destroy();
	});
});

describe('handle { fallback }', () => {
	it('reads live state and falls back when the binding getter throws', () => {
		let current: Record<string, unknown> | null = null;
		const handle = deferredHandle<Handle>(HANDLE, () => current as Handle | null);
		expect(handle.dirty).toBe(false);
		let dirty = true;
		current = {
			get dirty() {
				return dirty;
			},
		};
		expect(handle.dirty).toBe(true);
		dirty = false;
		expect(handle.dirty).toBe(false);
		current = {
			get dirty() {
				throw new Error('not mounted');
			},
		};
		expect(handle.dirty).toBe(false);
	});
});

// The lifecycle slots, mapped next to a product-specific option that keeps working.
const LIFE: BindingContract<HTMLElement, { label?: string }, Handle> = {
	props: { label: { forward: 'changed' } },
	events: {
		'dirty-change': { option: 'onDocumentDirty' },
		error: { option: 'onError' },
	},
	handle: HANDLE,
	lifecycle: {
		onDirtyChange: { event: 'dirty-change', args: (event) => [event.detail.dirty] },
		onError: 'error',
		onZoomChange: 'zoom-change',
		onReady: 'mount',
	},
};

describe('lifecycle slots', () => {
	it('lists the slots its events do not already deliver', () => {
		expect(lifecycleOptionNames(LIFE)).toEqual(['onReady', 'onDirtyChange', 'onZoomChange']);
		expect(Object.keys(contractOptions(LIFE, {}))).toEqual([
			'label',
			'onDocumentDirty',
			'onError',
			'onReady',
			'onDirtyChange',
			'onZoomChange',
		]);
		expect(vueEmits(LIFE)).toEqual(['dirty-change', 'error', 'ready', 'dirtyChange', 'zoomChange']);
	});
	it('bindElement calls both names once each and unlisten stops the slots', () => {
		const element = document.createElement('div');
		const handlers = {
			onDocumentDirty: vi.fn(),
			onDirtyChange: vi.fn(),
			onError: vi.fn(),
			onZoomChange: vi.fn(),
		};
		const bound = bindElement(element, LIFE, () => handlers);
		setDirty(element, true);
		element.dispatchEvent(new CustomEvent('error', { detail: 'bad' }));
		element.dispatchEvent(new CustomEvent('zoom-change', { detail: 2 }));
		expect(handlers.onDocumentDirty).toHaveBeenCalledWith({ dirty: true });
		expect(handlers.onDirtyChange).toHaveBeenCalledExactlyOnceWith(true);
		expect(handlers.onError).toHaveBeenCalledExactlyOnceWith('bad');
		expect(handlers.onZoomChange).toHaveBeenCalledWith(2);
		bound.unlisten(['zoom-change']);
		element.dispatchEvent(new CustomEvent('zoom-change', { detail: 3 }));
		expect(handlers.onZoomChange).toHaveBeenCalledOnce();
		bound.unlisten();
		setDirty(element, false);
		expect(handlers.onDirtyChange).toHaveBeenCalledOnce();
	});
	it('angularOutputs emits the slot outputs', () => {
		const component = { dirtyChange: { emit: vi.fn() }, zoomChange: { emit: vi.fn() } };
		const options = angularOutputs<Record<string, (value: unknown) => void>>(LIFE, component);
		options.onDirtyChange!(true);
		options.onZoomChange!(2);
		expect(component.dirtyChange.emit).toHaveBeenCalledWith(true);
		expect(component.zoomChange.emit).toHaveBeenCalledWith(2);
	});
});

describe('Angular signal helpers', () => {
	const signal = <T>(value: T) => Object.assign(() => value, { set: vi.fn() });
	const CONTRACT: BindingContract<HTMLElement, { label?: string; readOnly?: boolean }, Handle> = {
		props: { label: { forward: 'changed' }, readOnly: { forward: 'changed' } },
		events: {
			ping: { option: 'onPing' },
			'readonly-change': {
				option: 'onReadOnlyChange',
				model: { prop: 'readOnly', value: (value: boolean) => value },
			},
		},
		handle: HANDLE,
	};
	it('reads signal inputs, emits output() fields and sets a model() signal', () => {
		const readOnly = signal(false);
		const component = { label: signal('a'), readOnly, ping: { emit: vi.fn() } };
		expect(signalInputs(CONTRACT, component)).toEqual({ label: 'a', readOnly: false });
		const options = angularSignalOptions<Record<string, (value: unknown) => void>>(
			CONTRACT,
			component,
		);
		expect(options.label).toBe('a');
		options.onPing!(1);
		expect(component.ping.emit).toHaveBeenCalledWith(1);
		options.onReadOnlyChange!(false);
		expect(readOnly.set).not.toHaveBeenCalled();
		options.onReadOnlyChange!(true);
		expect(readOnly.set).toHaveBeenCalledWith(true);
	});
	it('makes a signal input decorator from the Input it is given', () => {
		const decorator = vi.fn<PropertyDecorator>();
		const input = vi.fn((_options: unknown) => decorator);
		const SignalInput = signalInputDecorator(input);
		expect(input).not.toHaveBeenCalled();
		const target = {};
		SignalInput()(target, 'zoom');
		expect(input).toHaveBeenCalledExactlyOnceWith({ isSignal: true });
		expect(decorator).toHaveBeenCalledExactlyOnceWith(target, 'zoom');
	});
	it('makes a signal output decorator, with or without an alias, inert as a standard one', () => {
		const decorator = vi.fn<PropertyDecorator>();
		const output = vi.fn((_alias?: string) => decorator);
		const SignalOutput = signalOutputDecorator(output);
		const target = {};
		SignalOutput()(target, 'zoomChange');
		SignalOutput('readOnlyChange')(target, 'readOnly');
		expect(output.mock.calls).toEqual([[], ['readOnlyChange']]);
		expect(decorator.mock.calls).toEqual([
			[target, 'zoomChange'],
			[target, 'readOnly'],
		]);
		SignalOutput()(undefined, { kind: 'field', name: 'zoomChange' });
		expect(decorator).toHaveBeenCalledTimes(2);
	});
	it('does nothing when applied as a standard decorator, as after an AOT compile', () => {
		const decorator = vi.fn<PropertyDecorator>(() => {
			throw new Error('Standard Angular field decorators are not supported in JIT mode.');
		});
		const SignalInput = signalInputDecorator(() => decorator);
		const standard = SignalInput();
		expect(standard(undefined, { kind: 'field', name: 'zoom' })).toBeUndefined();
		expect(decorator).not.toHaveBeenCalled();
	});
});
