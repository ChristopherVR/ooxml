import { Injectable, type OnDestroy, signal } from '@angular/core';
import { followStore } from 'ooxml-ui/bindings';
import {
	createTeams,
	teamsStateStore,
	type TeamsClient,
	type TeamsClientOptions,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';

/**
 * The raw service: provide it in a component (`providers: [TeamsService]`), call `connect()`
 * once and read `state()` (an Angular signal) in templates. Actions are on `client()`.
 *
 *   svc.connect({ workspaceId: 'acme', user, config });
 *   svc.state()?.channels;   svc.client()?.send({ text: 'hi' });
 */
@Injectable()
export class TeamsService implements OnDestroy {
	private readonly currentClient = signal<TeamsClient | null>(null);
	private readonly currentState = signal<TeamsState | null>(null);
	/** The client this service runs or follows (read-only; `connect`/`follow` change it). */
	readonly client = this.currentClient.asReadonly();
	/** The state of that client or workspace (read-only). */
	readonly state = this.currentState.asReadonly();
	private off: (() => void) | null = null;
	private owned = true;

	connect(options: TeamsClientOptions): TeamsClient {
		this.disconnect();
		const created = createTeams(options);
		this.currentClient.set(created);
		this.currentState.set(created.getState());
		this.off = created.subscribe(() => this.currentState.set(created.getState()));
		return created;
	}

	/**
	 * Follow a source this service does not own instead: a `<teams-workspace>` (the component is
	 * its handle) or a client created elsewhere. `state()` then follows the workspace on screen,
	 * across its client restarts and remounts, through the store the handle carries (so it may be
	 * called before the component has mounted); `disconnect()` stops following without destroying it.
	 */
	follow(source: TeamsStateSource & { readonly client?: TeamsClient | null }): void {
		this.disconnect();
		const store = teamsStateStore(source);
		// A handle's `client` is `null` before mount and follows restarts; a client is itself.
		const clientOf = (): TeamsClient | null =>
			'client' in source ? (source.client ?? null) : (source as TeamsClient);
		this.owned = false;
		this.off = followStore(store, (snapshot) => {
			this.currentState.set(snapshot ?? null);
			this.currentClient.set(clientOf());
		});
	}

	disconnect(): void {
		this.off?.();
		this.off = null;
		if (this.owned) this.client()?.destroy();
		this.owned = true;
		this.currentClient.set(null);
		this.currentState.set(null);
	}

	ngOnDestroy(): void {
		this.disconnect();
	}
}
