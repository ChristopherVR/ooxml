import { ElementRef, Injector, runInInjectionContext } from '@angular/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TeamsWorkspaceComponent } from './index';
import { TeamsService } from './service';

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

// Driven by hand (no TestBed): signal inputs and outputs need an injection context, and Angular
// calls these lifecycle hooks in this order. Inputs keep their defaults, so the element uses the
// remembered identity and local mode.
function create(): TeamsWorkspaceComponent {
	return runInInjectionContext(
		Injector.create({ providers: [] }),
		() => new TeamsWorkspaceComponent(),
	);
}
function mount(component: TeamsWorkspaceComponent): HTMLElement {
	const host = document.createElement('div');
	document.body.append(host);
	component.host = new ElementRef(host);
	component.ngOnChanges();
	component.ngAfterViewInit();
	return host;
}

describe('Angular <teams-workspace>', () => {
	it('is the handle, emits outputs and keeps a state signal', async () => {
		localStorage.setItem('teams:identity', JSON.stringify({ id: 'ada', name: 'Ada' }));
		const component = create();
		expect(component.client).toBeNull();
		expect(component.handle.client).toBeNull();
		expect(() => component.element).toThrow('Teams is not mounted');
		const ready = vi.fn();
		const clientChange = vi.fn();
		component.ready.subscribe(ready);
		component.clientChange.subscribe(clientChange);
		const host = mount(component);
		await component.element.updateComplete;
		expect(host.querySelector('teams-app')).toBe(component.element);
		expect(component.handle.element).toBe(component.element);
		expect(ready).toHaveBeenCalledOnce();
		expect(clientChange).toHaveBeenCalledWith({ client: component.client });
		expect(component.state()?.user.name).toBe('Ada');
		const service = new TeamsService();
		service.follow(component);
		expect(service.state()?.user.name).toBe('Ada');
		expect(service.client()).toBe(component.client);
		component.disconnect();
		await component.element.updateComplete;
		expect(component.state()).toBeNull();
		expect(service.state()).toBeNull();
		service.ngOnDestroy();
		component.ngOnDestroy();
		expect(component.client).toBeNull();
		expect(component.state()).toBeNull();
	});
});
