import { ElementRef } from '@angular/core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TeamsWorkspaceComponent } from './index';
import { TeamsService } from './service';

const LOCAL = { mode: 'local' as const, iceServers: [] };

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

// Driven by hand (no TestBed): Angular calls these lifecycle hooks in this order.
function mount(component: TeamsWorkspaceComponent): HTMLElement {
	const el = document.createElement('teams-app');
	document.body.append(el);
	component.host = new ElementRef(el as never);
	component.ngOnChanges();
	component.ngAfterViewInit();
	return el;
}

describe('Angular <teams-workspace>', () => {
	it('is the handle, emits outputs and keeps a state signal', async () => {
		const component = new TeamsWorkspaceComponent();
		expect(component.client).toBeNull();
		expect(() => component.element).toThrow('Teams is not mounted');
		const ready = vi.fn();
		const clientChange = vi.fn();
		component.ready.subscribe(ready);
		component.clientChange.subscribe(clientChange);
		component.workspaceId = 'angular-handle';
		component.userName = 'Ada';
		component.config = LOCAL;
		component.className = 'host';
		const el = mount(component);
		await component.element.updateComplete;
		expect(component.element).toBe(el);
		expect(el.className).toBe('host');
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
	});
});
