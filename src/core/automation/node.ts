import { link, open, realpath, rename, unlink } from 'node:fs/promises';
import { basename, dirname, extname, isAbsolute, parse, relative, resolve, sep } from 'node:path';
import { createHash, randomUUID } from 'node:crypto';
import { docxFromTemplate } from './docx-template';
import { registerDocumentWorkflows, type WorkflowServer } from './document-workflows';
import { isUnsafePathSegment, pathSegments } from './node-paths';
import type { AutomationEditTool, AutomationTool } from './tools/types';

export { documentServerInstructions } from './document-workflows';
export { parseAutomationArgs } from './mcp-options';

const OUTSIDE_ROOT = 'Path is outside the configured root';
const fingerprint = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

const leavesRoot = (path: string) =>
	path === '..' || path.startsWith(`..${sep}`) || isAbsolute(path);

/**
 * A caller's path judged on its text alone: nothing here touches the filesystem, so a refused path
 * (a UNC host above all) is never contacted. Every refusal is the same error, so it says nothing
 * about what exists. Returns the path relative to the root or, for an absolute path spelled
 * differently from the root (through a link, a short name or the real path), that absolute path
 * for {@link createFileOperations} to resolve.
 */
function confineLexically(rootDir: string, file: string): string {
	if (/^[\\/]{2}|^\\/.test(file)) throw new Error(OUTSIDE_ROOT);
	const { root } = parse(file);
	// On Windows only a drive root is a root: a bare `/x` or `C:x` depends on the current drive.
	if (process.platform === 'win32' && root !== '' && !/^[a-z]:[\\/]$/iu.test(root))
		throw new Error(OUTSIDE_ROOT);
	const kept: string[] = [];
	for (const segment of pathSegments(file.slice(root.length))) {
		if (segment === '' || segment === '.') continue;
		if (segment === '..') {
			if (kept.length === 0) throw new Error(OUTSIDE_ROOT);
			kept.pop();
		} else if (isUnsafePathSegment(segment)) throw new Error(OUTSIDE_ROOT);
		else kept.push(segment);
	}
	const path = kept.join(sep);
	if (root === '') return path;
	const inside = relative(resolve(rootDir), root + path);
	return leavesRoot(inside) ? root + path : inside;
}

/** `path` with links resolved as far as it exists; the rest cannot be a link yet. */
async function realPathOfExisting(path: string): Promise<string> {
	const rest: string[] = [];
	for (let probe = path; ;) {
		try {
			return resolve(await realpath(probe), ...rest);
		} catch (error) {
			const parent = dirname(probe);
			if ((error as NodeJS.ErrnoException).code !== 'ENOENT' || parent === probe) throw error;
			rest.unshift(basename(probe));
			probe = parent;
		}
	}
}

export interface ByteEditResult {
	/** Absent when the edit changed nothing. */
	bytes?: Uint8Array | undefined;
	outputExtension?: string;
}

/** Local filesystem boundary used by the repository-owned MCP adapters. */
export function createFileOperations(rootDir = process.cwd()) {
	const pending = new Map<string, Promise<unknown>>();
	const maxBytes = 64 * 1024 * 1024;
	/** Root-relative, forward-slash form of a confined absolute path (never the host path). */
	async function rel(target: string) {
		const root = await realpath(resolve(rootDir));
		return relative(root, target).split(sep).join('/') || '.';
	}
	/** Replace host paths in an error message so callers only see root-relative text. */
	async function scrub<T>(action: () => Promise<T>): Promise<T> {
		try {
			return await action();
		} catch (error) {
			if (!(error instanceof Error)) throw error;
			const hosts = [resolve(rootDir), await realpath(resolve(rootDir)).catch(() => '')];
			let message = error.message;
			for (const host of hosts.filter(Boolean).sort((a, b) => b.length - a.length))
				message = message
					.split(host + sep)
					.join('')
					.split(host)
					.join('<root>');
			const safe = new Error(message, { cause: undefined });
			const code = (error as NodeJS.ErrnoException).code;
			if (code !== undefined) (safe as NodeJS.ErrnoException).code = code;
			throw safe;
		}
	}
	/** The root-relative form of `file`; any failure to place an absolute path is a refusal. */
	async function underRoot(file: string) {
		const lexical = confineLexically(rootDir, file);
		if (!isAbsolute(lexical)) return lexical;
		const inside = await Promise.all([
			realpath(resolve(rootDir)),
			realPathOfExisting(lexical),
		]).then(
			([root, actual]) => relative(root, actual),
			() => '..',
		);
		if (leavesRoot(inside)) throw new Error(OUTSIDE_ROOT);
		return inside;
	}
	async function pathFor(file: string, extensions: readonly string[]) {
		const lexical = await underRoot(file);
		const checkExtension = (target: string) => {
			if (!extensions.includes(extname(target).toLowerCase()))
				throw new Error('Unsupported file extension');
		};
		checkExtension(lexical);
		const root = await realpath(resolve(rootDir));
		const path = resolve(root, lexical);
		const parent = await realpath(dirname(path));
		let actual = resolve(parent, basename(path));
		const inside = (target: string) => {
			if (leavesRoot(relative(root, target))) throw new Error(OUTSIDE_ROOT);
		};
		inside(actual);
		try {
			actual = await realpath(actual);
			inside(actual);
		} catch (error) {
			if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
		}
		checkExtension(actual);
		return actual;
	}
	async function read(path: string) {
		// Read-only opens never create a file. Keep the owner-only creation mode explicit.
		const handle = await open(path, 'r', 0o600);
		try {
			if ((await handle.stat()).size > maxBytes) throw new Error('File exceeds 64 MiB');
			const bytes = await handle.readFile();
			if (bytes.length > maxBytes) throw new Error('File exceeds 64 MiB');
			return new Uint8Array(bytes);
		} finally {
			await handle.close();
		}
	}
	async function write(path: string, bytes: Uint8Array, replace: boolean, original?: string) {
		if (bytes.length > maxBytes) throw new Error('Output exceeds 64 MiB');
		const temp = `${path}.${randomUUID()}.tmp`;
		const handle = await open(temp, 'wx', 0o600);
		try {
			await handle.writeFile(bytes);
			await handle.sync();
		} catch (error) {
			await handle.close();
			await unlink(temp).catch(() => {});
			throw error;
		}
		await handle.close();
		try {
			// Re-read after staging. A local editor can change the file outside our per-path queue.
			if (original !== undefined) {
				const current = await pathFor(path, [extname(path).toLowerCase()]);
				if (current !== path || fingerprint(await read(current)) !== original)
					throw new Error('The file changed during editing. Reopen it before applying the edit.');
			}
			if (replace) await rename(temp, path);
			else await link(temp, path);
		} finally {
			await unlink(temp).catch(() => {});
		}
	}
	async function serial<T>(path: string, action: () => Promise<T>): Promise<T> {
		if (process.platform === 'win32') path = path.toLowerCase();
		const before = pending.get(path) ?? Promise.resolve();
		const current = before.catch(() => {}).then(action);
		pending.set(path, current);
		try {
			return await current;
		} finally {
			if (pending.get(path) === current) pending.delete(path);
		}
	}
	/** Confine a directory (it may not exist yet) and return its root-relative path. */
	async function directoryFor(dir: string) {
		const lexical = await underRoot(dir);
		const root = await realpath(resolve(rootDir));
		const inside = relative(root, await realPathOfExisting(resolve(root, lexical)));
		if (leavesRoot(inside)) throw new Error(OUTSIDE_ROOT);
		return inside.split(sep).join('/') || '.';
	}
	const api = {
		async inspect<T>(
			file: string,
			extensions: readonly string[],
			inspect: (bytes: Uint8Array) => Promise<T>,
		) {
			const path = await pathFor(file, extensions);
			return serial(path, async () => inspect(await read(path)));
		},
		async create(file: string, extensions: readonly string[], create: () => Promise<Uint8Array>) {
			const path = await pathFor(file, extensions);
			return serial(path, async () => {
				await write(path, await create(), false);
				return { filePath: await rel(path), saved: true };
			});
		},
		/** Edit a file; an edit that returns no bytes changed nothing and writes nothing. */
		async edit<T extends ByteEditResult>(
			file: string,
			extensions: readonly string[],
			edit: (bytes: Uint8Array) => Promise<T>,
			outputPath?: string,
		) {
			const path = await pathFor(file, extensions);
			const output = outputPath ? await pathFor(outputPath, extensions) : path;
			if (extname(output).toLowerCase() !== extname(path).toLowerCase())
				throw new Error('Save-as must keep the source file extension');
			return serial(path, async () => {
				const source = await read(path);
				const original = output === path ? fingerprint(source) : undefined;
				const edited = await edit(source);
				const { bytes, ...result } = edited;
				if (!bytes) return { ...result, filePath: await rel(path), saved: false };
				if (edited.outputExtension && edited.outputExtension !== extname(output).toLowerCase())
					throw new Error(
						`The edited package requires a ${edited.outputExtension} file. The original is unchanged.`,
					);
				await write(output, bytes, output === path, original);
				return { ...result, filePath: await rel(output), saved: true };
			});
		},
		/** Write what `convert` makes of a file to a new file of another format; never overwrites. */
		async export<T extends { bytes: Uint8Array }>(
			file: string,
			extensions: readonly string[],
			convert: (bytes: Uint8Array) => Promise<T>,
			outputPath: string,
			outputExtension: string,
		) {
			const path = await pathFor(file, extensions);
			const output = await pathFor(outputPath, [outputExtension]);
			return serial(path, async () => {
				const { bytes, ...result } = await convert(await read(path));
				await serial(output, () => write(output, bytes, false));
				return { ...result, filePath: await rel(output), saved: true };
			});
		},
		/** Read a confined file (no serialisation; use inside {@link exclusive}). */
		async readFile(file: string, extensions: readonly string[]) {
			return read(await pathFor(file, extensions));
		},
		/** Atomically replace a confined file (no serialisation; use inside {@link exclusive}). */
		async writeFile(
			file: string,
			extensions: readonly string[],
			bytes: Uint8Array,
			original?: Uint8Array,
		) {
			await write(await pathFor(file, extensions), bytes, true, original && fingerprint(original));
		},
		/** Run `action` holding the per-path lock of a confined file. */
		async exclusive<T>(file: string, extensions: readonly string[], action: () => Promise<T>) {
			return serial(await pathFor(file, extensions), action);
		},
		/** Confine a directory under the root and return its root-relative path. */
		directory: directoryFor,
		/** Root-relative description of a root-confined file path. */
		relativePath: async (file: string, extensions: readonly string[]) =>
			rel(await pathFor(file, extensions)),
	};
	type Api = typeof api;
	const wrapped = {} as Record<string, unknown>;
	for (const [name, fn] of Object.entries(api))
		wrapped[name] = (...args: unknown[]) =>
			scrub(() => (fn as (...a: unknown[]) => Promise<unknown>)(...args));
	return wrapped as unknown as Api;
}

type FileOperations = ReturnType<typeof createFileOperations>;

/** What `runAutomationFileTool` takes: the tool's own parameters plus where the file is. */
export interface FileToolParams extends Record<string, unknown> {
	filePath: string;
	/**
	 * Edit tools: save to this path instead of replacing the source. Export tools: required. A
	 * Word template is never changed, so its edits require it and write a new `.docx`.
	 */
	outputPath?: string;
}

/**
 * Runs a headless tool against a file under the root: reads never write, creates never
 * overwrite, edits replace the source atomically unless `outputPath` is given, and exports write a
 * new file at `outputPath`. A Word tool also takes a template (`.dotx`), read or exported as the
 * new document it makes; an edit writes that document to `outputPath`, a new `.docx`, and the
 * template never changes.
 */
export async function runAutomationFileTool(
	files: FileOperations,
	tool: AutomationTool,
	{ filePath, outputPath, ...params }: FileToolParams,
): Promise<unknown> {
	const template = tool.format === 'docx' && extname(filePath).toLowerCase() === TEMPLATE;
	const extensions = template ? [TEMPLATE] : tool.extensions;
	const opened = async (bytes: Uint8Array) => (template ? docxFromTemplate(bytes) : bytes);
	if (tool.kind === 'read')
		return files.inspect(filePath, extensions, async (bytes) =>
			tool.run(await opened(bytes), params),
		);
	if (tool.kind === 'create')
		return files.create(filePath, tool.extensions, () => tool.run(params));
	if (tool.kind === 'export') {
		if (!outputPath) throw new Error(`${tool.name} needs an outputPath`);
		const convert = async (bytes: Uint8Array) => tool.run(await opened(bytes), params);
		return files.export(filePath, extensions, convert, outputPath, tool.outputExtension);
	}
	if (template) return editTemplate(files, tool, filePath, outputPath, params);
	return files.edit(filePath, tool.extensions, (bytes) => tool.run(bytes, params), outputPath);
}

const TEMPLATE = '.dotx';

/** Writes the document a Word template makes, edited by `tool`, to a new file at `outputPath`. */
async function editTemplate(
	files: FileOperations,
	tool: AutomationEditTool,
	filePath: string,
	outputPath: string | undefined,
	params: Record<string, unknown>,
) {
	if (!outputPath)
		throw new Error('A template is never changed: give an outputPath for the new .docx');
	let report = {};
	const saved = await files.create(outputPath, tool.extensions, () =>
		files.inspect(filePath, [TEMPLATE], async (bytes) => {
			const document = await docxFromTemplate(bytes);
			const { bytes: edited, ...result } = await tool.run(document, params);
			report = result;
			return edited ?? document;
		}),
	);
	return { ...report, ...saved };
}

/**
 * An MCP SDK `McpServer`, or anything with its `registerTool`. Typed loosely so every SDK version
 * fits without core depending on it; the calls below follow the SDK's `registerTool` contract.
 */
export interface McpToolServer extends WorkflowServer {
	registerTool(name: string, config: never, handler: never): unknown;
}

interface ToolConfig {
	description: string;
	inputSchema: Readonly<Record<string, unknown>>;
	annotations: { readOnlyHint: boolean; destructiveHint: boolean; openWorldHint: boolean };
	_meta: { schemaVersion: number; format: string; kind: string };
}

type ToolHandler = (
	params: FileToolParams,
) => Promise<{ content: { type: 'text'; text: string }[]; isError?: boolean }>;

const NOTES = {
	read: '',
	create: ' Existing files are never overwritten.',
	edit: ' Without outputPath the source is updated.',
	export: ' The source is not changed, and an existing file at outputPath is never overwritten.',
};

/** Added to the Word tools that open a file: a template is taken as the document it makes. */
const TEMPLATE_NOTES = {
	read: ' A .dotx template is read as the new document it makes.',
	create: '',
	edit: ' A .dotx template is read as the new document it makes; an edit writes that document to outputPath, a new .docx, and leaves the template unchanged.',
	export: ' A .dotx template is exported as the new document it makes.',
};

/**
 * Registers headless tools on an MCP server as file tools confined to `rootDir`: each gains a
 * `filePath` (and, for edits and exports, `outputPath`), returns its result as JSON text and reports a
 * failure as a tool error. This is all an MCP package needs; the tools themselves live in core.
 */
export function registerAutomationTools(
	server: McpToolServer,
	tools: readonly AutomationTool[],
	options: {
		rootDir?: string | undefined;
		/** Register reads only. No edit, create or export handler is reachable. */
		readOnly?: boolean | undefined;
		/** Enable prompts and resources when registering complete format catalogues. */
		workflows?: boolean;
	} = {},
): void {
	const files = createFileOperations(options.rootDir);
	const enabled = options.readOnly ? tools.filter((tool) => tool.kind === 'read') : tools;
	if (options.workflows) registerDocumentWorkflows(server, enabled);
	for (const tool of enabled) {
		const readOnly = tool.kind === 'read';
		const config: ToolConfig = {
			description:
				tool.description +
				NOTES[tool.kind] +
				(tool.format === 'docx' ? TEMPLATE_NOTES[tool.kind] : ''),
			inputSchema: tool.fileInput,
			annotations: {
				readOnlyHint: readOnly,
				destructiveHint: !readOnly && tool.kind !== 'export',
				openWorldHint: false,
			},
			_meta: { schemaVersion: tool.version, format: tool.format, kind: tool.kind },
		};
		const handler: ToolHandler = async (params) => {
			try {
				const result = await runAutomationFileTool(files, tool, params);
				return { content: [{ type: 'text', text: JSON.stringify(result) }] };
			} catch (error) {
				const text = error instanceof Error ? error.message : String(error);
				return { isError: true, content: [{ type: 'text', text }] };
			}
		};
		server.registerTool(tool.name, config as never, handler as never);
	}
}
