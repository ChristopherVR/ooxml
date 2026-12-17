// The two Angular components: `VisioViewerComponent` keeps its decorator API (assignable `@Input`
// fields, RxJS `EventEmitter` outputs, `ngOnChanges`), and `VisioViewerSignalsComponent` declares
// the same inputs and outputs as signals, registered with Angular through decorator metadata.
import { beforeEach, expect, it, vi } from 'vitest';
import { current, emit, reset } from './mock-binding';
import '@angular/compiler';
import { createApplication } from '@angular/platform-browser';
import {
	EventEmitter,
	createComponent,
	isSignal,
	provideZonelessChangeDetection,
	reflectComponentType,
} from '@angular/core';
import { filter } from 'rxjs';
import { VisioViewerComponent, VisioViewerSignalsComponent } from '../src/angular';
import { eventKeys, propertyKeys } from '../src/common';

beforeEach(reset);
const sorted = (values: readonly string[]) => [...values].sort();
const host = () => document.body.appendChild(document.createElement('div'));

it('both components declare the same inputs and outputs', () => {
	const decorators = reflectComponentType(VisioViewerComponent)!;
	const signals = reflectComponentType(VisioViewerSignalsComponent)!;
	expect(sorted(signals.inputs.map((input) => input.propName))).toEqual(
		sorted([...propertyKeys, 'events']),
	);
	expect(sorted(signals.inputs.map((input) => input.propName))).toEqual(
		sorted(decorators.inputs.map((input) => input.propName)),
	);
	expect(signals.outputs).toHaveLength(eventKeys.length + 1);
	expect(sorted(signals.outputs.map((output) => output.propName))).toEqual(
		sorted(decorators.outputs.map((output) => output.propName)),
	);
	expect(signals.selector).not.toBe(decorators.selector);
});

it('the decorator component keeps assignable inputs, EventEmitter outputs and ngOnChanges', async () => {
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const component = createComponent(VisioViewerComponent, {
		environmentInjector: app.injector,
		hostElement: host(),
	});
	const viewer = component.instance;
	// Plain fields: a host may assign them in code.
	viewer.zoom = 2;
	expect(viewer.zoom).toBe(2);
	expect(isSignal(viewer.zoom)).toBe(false);
	expect(viewer.zoomChange).toBeInstanceOf(EventEmitter);
	expect(viewer.ready).toBeInstanceOf(EventEmitter);
	expect(typeof viewer.ngOnChanges).toBe('function');
	const large = vi.fn();
	viewer.zoomChange.pipe(filter((zoom) => zoom > 2)).subscribe(large);
	app.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	expect(current().options.zoom).toBe(2);
	emit('zoom-change', 1);
	emit('zoom-change', 3);
	expect(large).toHaveBeenCalledOnce();
	expect(large).toHaveBeenCalledWith(3);
	// An assignment followed by ngOnChanges (what Angular does for a template binding) forwards.
	viewer.zoom = 4;
	viewer.ngOnChanges();
	expect(current().options.zoom).toBe(4);
	expect(isSignal(viewer.state)).toBe(true);
	expect('set' in viewer.state).toBe(false);
	component.destroy();
	app.destroy();
});

it('the signals component forwards setInput changes and exposes the handle', async () => {
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const component = createComponent(VisioViewerSignalsComponent, {
		environmentInjector: app.injector,
		hostElement: host(),
	});
	component.setInput('zoom', 2);
	const zoom = vi.fn();
	const ready = vi.fn();
	component.instance.zoomChange.subscribe(zoom);
	component.instance.ready.subscribe(ready);
	app.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	const live = current();
	expect(live.options.zoom).toBe(2);
	expect(ready).toHaveBeenCalledWith(component.instance.handle);
	expect(isSignal(component.instance.zoom)).toBe(true);
	component.setInput('zoom', 5);
	component.changeDetectorRef.detectChanges();
	await app.whenStable();
	expect(live.options.zoom).toBe(5);
	emit('zoom-change', 5);
	expect(zoom).toHaveBeenCalledWith(5);
	component.instance.fit();
	expect(live.binding.fit).toHaveBeenCalledOnce();
	expect('set' in component.instance.state).toBe(false);
	component.destroy();
	expect(() => component.instance.fit()).toThrow('not mounted');
	app.destroy();
});
