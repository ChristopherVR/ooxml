// Building blocks: the standalone pieces of <teams-app> (channel list, messages, composer, call
// stage, call controls, pre-join) mounted on their own, over a core client or the handle of a
// mounted <teams-app>. Every block is an existing `office-ui-*` element wired exactly as the app
// wires it (`block-views.ts`); the framework bindings only hand host elements to
// `createTeamsBlocks`.
import { nothing, render } from 'lit';
import { installOfficeUiTheme } from '../../theme';
import { registerTeams } from '../index';
import {
	renderTeamsBlock,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
} from './block-views';

export {
	TEAMS_BLOCKS,
	renderTeamsBlock,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
} from './block-views';

export interface TeamsBlocks {
	/**
	 * A stable ref callback for one block: hand it the host element (a framework `ref`), and `null`
	 * when the host goes away. The block renders inside the host.
	 */
	ref(kind: TeamsBlockKind): (host: HTMLElement | null) => void;
	/** Mounts a block into `host` until the returned function is called. */
	mount(kind: TeamsBlockKind, host: HTMLElement): () => void;
	/** Follows a client or a mounted binding's handle (`null` empties the blocks). */
	setSource(source: TeamsBlockSource | null): void;
	update(options: TeamsBlockOptions): void;
	readonly source: TeamsBlockSource | null;
	destroy(): void;
}

/**
 * The building blocks over one source. Hosts can be handed in before the source exists (a
 * framework ref runs before a sibling `<Teams>` mounts); they render once `setSource` is called.
 */
export function createTeamsBlocks(
	source: TeamsBlockSource | null = null,
	options: TeamsBlockOptions = {},
): TeamsBlocks {
	installOfficeUiTheme();
	registerTeams();
	const hosts = new Map<HTMLElement, TeamsBlockKind>();
	const refs = new Map<TeamsBlockKind, (host: HTMLElement | null) => void>();
	let current: TeamsBlockSource | null = null;
	let unsubscribe = (): void => undefined;
	let latest = options;
	let destroyed = false;
	const paint = (host: HTMLElement, kind: TeamsBlockKind): void =>
		renderTeamsBlock(host, kind, current, latest);
	const paintAll = (): void => {
		for (const [host, kind] of hosts) paint(host, kind);
	};
	// A handle throws until its binding has mounted; try again shortly (bounded) instead of failing.
	const follow = (next: TeamsBlockSource, attempt: number): void => {
		if (destroyed || next !== current) return;
		try {
			unsubscribe = next.subscribe(paintAll);
			paintAll();
		} catch (error) {
			if (attempt >= 50) throw error;
			setTimeout(() => follow(next, attempt + 1), 20);
		}
	};
	const blocks: TeamsBlocks = {
		get source() {
			return current;
		},
		setSource(next) {
			if (destroyed || next === current) return;
			unsubscribe();
			unsubscribe = () => undefined;
			current = next;
			if (next) follow(next, 0);
			paintAll();
		},
		mount(kind, host) {
			if (destroyed) return () => undefined;
			hosts.set(host, kind);
			paint(host, kind);
			return () => {
				if (hosts.get(host) !== kind) return;
				hosts.delete(host);
				render(nothing, host);
			};
		},
		ref(kind) {
			let ref = refs.get(kind);
			if (ref) return ref;
			let release = (): void => undefined;
			let last: HTMLElement | null = null;
			ref = (host) => {
				if (host === last) return;
				release();
				release = () => undefined;
				last = host;
				if (host) release = blocks.mount(kind, host);
			};
			refs.set(kind, ref);
			return ref;
		},
		update(next) {
			latest = next;
			paintAll();
		},
		destroy() {
			if (destroyed) return;
			unsubscribe();
			for (const host of hosts.keys()) render(nothing, host);
			hosts.clear();
			destroyed = true;
		},
	};
	blocks.setSource(source);
	return blocks;
}
