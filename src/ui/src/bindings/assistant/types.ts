// The public shapes of the assistant bridge. Types only.
import type { AiPolicy, AiWriteMode } from 'ooxml-core/ai';
import type {
	AutomationFormat,
	AutomationTool,
	LiveTeamsToolDescriptor,
	LiveToolCall,
	LiveToolDescriptor,
	LiveToolResult,
} from 'ooxml-core/automation';

export type AssistantFormat = AutomationFormat | 'teams';
export type AssistantToolDescriptor = LiveToolDescriptor | LiveTeamsToolDescriptor;
export type AssistantToolCall = LiveToolCall;
export type AssistantToolResult = LiveToolResult;

/** An edit or a message that waits for a person. */
export interface PendingEdit {
	readonly id: string;
	/** The id the editor was opened under. */
	readonly target: string;
	readonly format: AssistantFormat;
	readonly tool: string;
	readonly params: unknown;
	/** The tool's report; for a Teams draft `{ channelId, channelName, text }`. */
	readonly result: unknown;
	/** The file before and after, for a diff; absent for a Teams draft. */
	readonly before?: Uint8Array;
	readonly after?: Uint8Array;
}

export interface AssistantTarget {
	readonly id: string;
	readonly format: AssistantFormat;
}

/** Immutable; a new object after each change. */
export interface AssistantState {
	/** The mounted editors. */
	readonly targets: readonly AssistantTarget[];
	/** What waits for `approve` or `reject`, oldest first. */
	readonly pending: readonly PendingEdit[];
	/** What happens to an edit now: the host's choice, held to the policy. */
	readonly mode: AiWriteMode;
	/** Calls that have not finished, the ones waiting for a person included. */
	readonly running: number;
	/** Why the last call failed; cleared by the next one that succeeds. */
	readonly error: Error | undefined;
}

export interface AssistantOptions {
	/**
	 * `review` (the default) holds every edit in `pending`; `auto` applies edits straight away;
	 * `read-only` refuses them. A Teams message is always reviewed, also in `auto`.
	 */
	readonly mode?: AiWriteMode | undefined;
	/** The deployment's policy (`normalizeAiPolicy`): it can only take rights away. */
	readonly policy?: AiPolicy | null | undefined;
	/**
	 * The document tools to serve, loaded on first use; default every Word, Excel and Visio tool.
	 * Read once, when the first tool is described or called.
	 */
	readonly tools?: (() => Promise<readonly AutomationTool[]>) | undefined;
}

/** One editor's place in the bridge. */
export interface AssistantSeat {
	/** Follows a handle, a component instance or an element; a remount keeps the id. */
	follow(target: unknown): void;
	/** Rejects what is pending for this editor and frees the id. */
	release(): void;
}

/** What a host's assistant calls, the same on the bridge and on every framework's hook. */
export interface AssistantCommands {
	/** The tools for the mounted editors as function-calling specs; each requires a `target`. */
	describe(): Promise<AssistantToolDescriptor[]>;
	/**
	 * Runs one tool call. An edit resolves once decided and applied: `changed` says whether it was,
	 * and a rejected one carries `result.discarded`. Rejects with the reason a call cannot run.
	 * Calls for one editor run one at a time, so while an edit waits the next call waits too.
	 */
	call(name: string, call: AssistantToolCall): Promise<AssistantToolResult>;
	/** Applies a pending edit, or sends a draft. False when it is not pending any more. */
	approve(id: string): boolean;
	reject(id: string): boolean;
}

export interface AssistantBridge extends AssistantCommands {
	subscribe(onChange: () => void): () => void;
	getSnapshot(): AssistantState;
	/** Replaces the options. Tightening to `read-only` rejects what is pending. */
	configure(options: AssistantOptions): void;
	/** Reserves `id` for an editor and returns its place. Throws when the id is taken. */
	open(id: string, format: AssistantFormat): AssistantSeat;
}
