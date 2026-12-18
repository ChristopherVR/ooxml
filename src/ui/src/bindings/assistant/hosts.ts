// The two tool hosts behind the bridge (documents and Teams), created when the first tool is
// described or called: `ooxml-core/automation` is large, and a page nobody asked the assistant about
// must not download it. Editors added before that wait here and are registered then.
import type { LiveEditorElement, LiveTeamsHost, LiveToolHost } from 'ooxml-core/automation';
import type { TeamsClient } from 'ooxml-core/teams';
import type {
	AssistantFormat,
	AssistantOptions,
	AssistantToolCall,
	AssistantToolDescriptor,
	AssistantToolResult,
	PendingEdit,
} from './types';

interface Loaded {
	automation: typeof import('ooxml-core/automation');
	documents: LiveToolHost;
	teams: LiveTeamsHost;
}

export interface BridgeHostOptions {
	tools(): AssistantOptions['tools'];
	allowEdits(): boolean;
	review(proposal: Omit<PendingEdit, 'id' | 'format'>): boolean | Promise<boolean>;
}

export interface BridgeHosts {
	addDocument(
		id: string,
		format: Exclude<AssistantFormat, 'teams'>,
		element: LiveEditorElement,
	): () => void;
	addTeams(id: string, client: () => TeamsClient | null | undefined): () => void;
	/** The tools for editors of these formats; loads nothing when there are none. */
	describe(formats: ReadonlySet<AssistantFormat>): Promise<AssistantToolDescriptor[]>;
	call(teams: boolean, name: string, call: AssistantToolCall): Promise<AssistantToolResult>;
}

export function createBridgeHosts(options: BridgeHostOptions): BridgeHosts {
	/** Registers one editor once the hosts exist; returns its removal. */
	type Entry = (hosts: Loaded) => () => void;
	const entries = new Map<Entry, (() => void) | undefined>();
	let loaded: Loaded | undefined;
	let loading: Promise<Loaded> | undefined;

	async function create(): Promise<Loaded> {
		const automation = await import('ooxml-core/automation');
		const tools = (await options.tools()?.()) ?? Object.values(automation.automationTools).flat();
		const { review, allowEdits } = options;
		loaded = {
			automation,
			documents: automation.createLiveToolHost(tools, { review, allowEdits }),
			teams: automation.createLiveTeamsHost({ review, allowDrafts: allowEdits }),
		};
		for (const entry of entries.keys()) entries.set(entry, entry(loaded));
		return loaded;
	}
	function load(): Promise<Loaded> {
		loading ??= create().catch((error: unknown) => {
			// A failed download is tried again by the next call.
			loading = undefined;
			throw error;
		});
		return loading;
	}
	function add(entry: Entry): () => void {
		entries.set(entry, loaded && entry(loaded));
		return () => {
			entries.get(entry)?.();
			entries.delete(entry);
		};
	}

	return {
		addDocument: (id, format, element) =>
			add(({ documents, automation }) =>
				documents.register(id, automation.liveEditorFromElement(format, element)),
			),
		addTeams: (id, client) => add(({ teams }) => teams.register(id, client)),
		async describe(formats) {
			if (formats.size === 0) return [];
			const { documents, teams } = await load();
			return [...documents.describe(), ...(formats.has('teams') ? teams.describe() : [])];
		},
		async call(toTeams, name, call) {
			const { documents, teams } = await load();
			return (toTeams ? teams : documents).call(name, call);
		},
	};
}
