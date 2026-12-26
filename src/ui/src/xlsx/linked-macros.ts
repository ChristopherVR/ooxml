// Workbooks opened for one of their macros. Each has its own project, Worker, message bar and
// consent, bound to the bytes it was read from; none is shown, saved or asked for a second time.
import type { LinkedWorkbookFile } from 'ooxml-core/embedding';
import type { LinkedMacro, Workbook } from 'ooxml-core/xlsx';
import { externalLinksOf } from 'ooxml-core/xlsx/links';
import { isOoxmlCryptoError, loadWorkbook } from 'ooxml-core/xlsx/load';
import { VbaDocumentSession } from '../vba/session';
import { askLinkedWorkbook } from './dialogs/linked-macro';
import { packagePassword } from './dialogs/package-password';
import type { EditorCore } from './editor-core';
import { linkedMacrosAllowed } from './linked-macro-run';
import { macrosIdle } from './macro-turns';
import { workbookVbaHost } from './vba-host';
import { linkedWorkbook } from './vba-linked';
import { workbookVbaSource } from './vba-source';

const MAX_LINKED_BOOKS = 4;

interface OpenBook {
	readonly file: string;
	readonly session: VbaDocumentSession;
	close(): void;
}

export class LinkedMacros {
	/** By the link target as the workbook stores it. */
	readonly #books = new Map<string, OpenBook>();
	readonly #stop: () => void;
	#asking = false;
	/** Takes back the question on screen. */
	#dismiss: (() => void) | undefined;
	#disposed = false;

	constructor(private readonly core: EditorCore) {
		// A workbook that became read-only or shared, or a host that turned macros off, ends them.
		const check = () => {
			if ((this.#asking || this.#books.size) && !linkedMacrosAllowed(core)) this.#closeAll();
		};
		core.host.addEventListener('editor-state-change', check);
		this.#stop = () => core.host.removeEventListener('editor-state-change', check);
	}

	/** A macro of a linked workbook runs. */
	get busy(): boolean {
		return !!this.whenIdle();
	}

	/** Until the macro of a linked workbook has ended; undefined when none runs. */
	whenIdle(): Promise<void> | undefined {
		for (const { session } of this.#books.values()) {
			const running = session.whenIdle();
			if (running) return running;
		}
		return undefined;
	}

	/** How many runs have started in the workbooks that are open. */
	get runs(): number {
		return [...this.#books.values()].reduce((sum, { session }) => sum + session.runs, 0);
	}

	/** The user clicked an object with this macro. */
	async run(macro: LinkedMacro): Promise<void> {
		const { core } = this;
		const { ctx } = core;
		if (this.#disposed || this.#asking) return;
		// One macro at a time, as a button of the workbook's own.
		if (macrosIdle(core)) return this.#unavailable(macro);
		const workbook = core.workbook;
		if (!workbook) return;
		for (const [target, book] of this.#books)
			if (!externalLinksOf(workbook).some((link) => link.target === target)) {
				book.close();
				this.#books.delete(target);
			}
		const open = this.#books.get(macro.target);
		if (open) return this.#start(open, macro);
		const same = (name: string) => name.toLowerCase() === macro.file.toLowerCase();
		if (same(core.fileName) || [...this.#books.values()].some(({ file }) => same(file)))
			return ctx.toast(
				ctx.t('{file} cannot be opened because a workbook with the same name is already open.', {
					file: macro.file,
				}),
				'warning',
			);
		if (this.#books.size >= MAX_LINKED_BOOKS)
			return ctx.toast(
				ctx.t(
					'Only {count} linked workbooks can be open at once. Close this workbook and open it again to use another one.',
					{ count: MAX_LINKED_BOOKS },
				),
				'warning',
			);
		this.#asking = true;
		try {
			const current = () =>
				!this.#disposed &&
				core.workbook === workbook &&
				linkedMacrosAllowed(core) &&
				externalLinksOf(workbook)[macro.index]?.target === macro.target;
			const file = await askLinkedWorkbook(ctx, macro, current, (close) => {
				this.#dismiss = close;
			});
			if (!file || !current()) return;
			const book = await this.#open(macro, file, current);
			if (!book) return;
			this.#books.set(macro.target, book);
			this.#start(book, macro);
		} catch (error) {
			ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'error');
		} finally {
			this.#asking = false;
		}
	}

	#start(book: OpenBook, macro: LinkedMacro): void {
		if (!book.session.runAssignedMacro(macro.procedure)) this.#unavailable(macro);
	}

	#unavailable({ procedure, file }: LinkedMacro): void {
		const { ctx } = this.core;
		ctx.toast(
			ctx.t(
				'Cannot run the macro {name}. It may not be available in {file}, or macros may be disabled.',
				{ name: procedure, file },
			),
			'warning',
		);
	}

	/** Reads the file, asking for its password when it has one. */
	async #load(
		macro: LinkedMacro,
		file: LinkedWorkbookFile,
		current: () => boolean,
	): Promise<Workbook | undefined> {
		const { core } = this;
		// The host keeps its buffer: what is read here is what the user is asked about.
		const bytes = file.bytes.slice();
		const { limits } = core;
		let password: string | undefined;
		for (;;) {
			try {
				return await loadWorkbook(bytes, {
					fileName: file.name || macro.file,
					...(limits ? { limits } : {}),
					...(password === undefined ? {} : { password }),
				});
			} catch (error) {
				if (!isOoxmlCryptoError(error) || error.code === 'data-integrity' || !current())
					throw error;
				if (error.code === 'incorrect-password')
					core.ctx.toast(core.ctx.t(error.message), 'warning');
				password = await packagePassword(core.ctx, false, ({ close }) => {
					this.#dismiss = close;
				});
				if (password === undefined || !current()) return undefined;
			}
		}
	}

	async #open(
		macro: LinkedMacro,
		file: LinkedWorkbookFile,
		current: () => boolean,
	): Promise<OpenBook | undefined> {
		const { core } = this;
		// Not the file itself: what stays open would keep its bytes too.
		const { origin } = file;
		const workbook = await this.#load(macro, file, current);
		if (!workbook || !current()) return undefined;
		const source = workbookVbaSource(workbook);
		const { shadowRoot } = core.host;
		if (!source || !shadowRoot || !core.vbaNotices) {
			this.#unavailable(macro);
			return undefined;
		}
		const notices = core.host.ownerDocument.createElement('div');
		core.vbaNotices.append(notices);
		let isOpen = true;
		const linked = linkedWorkbook(workbook, { name: macro.file, isOpen: () => isOpen });
		const session = new VbaDocumentSession({
			product: 'excel',
			appName: 'Microsoft Excel',
			dialogs: shadowRoot,
			notices,
			fileName: () => macro.file,
			locale: () => core.locale,
			readOnly: () => !linkedMacrosAllowed(core),
			// Asked before each step of a run. What the host says of the open file is not said of this one.
			activeContent: () => ({
				fileOrigin: linkedMacrosAllowed(core) ? origin : 'internet',
			}),
			opened: { file: macro.file, returnFocus: () => core.ctx.grid()?.focus() },
			officeHost: (signal) => workbookVbaHost(core, signal, false, linked),
			// The open workbook's own handlers, if its macros are enabled, end before the next line.
			settle: () => core.vba.whenIdle(),
			others: () => macrosIdle(core),
			onChange: () => undefined,
			onNotice: (message) => core.ctx.toast(message, 'warning'),
		});
		const close = () => {
			isOpen = false;
			session.dispose();
			notices.remove();
		};
		if (source.suspicious) session.block();
		else await session.loadResult(source.read);
		if (current()) return { file: macro.file, session, close };
		close();
		return undefined;
	}

	#closeAll(): void {
		this.#dismiss?.();
		// What was cut off cannot turn the events of this workbook on again itself.
		if (this.busy) this.core.vbaApplication.enableEvents = true;
		for (const book of this.#books.values()) book.close();
		this.#books.clear();
	}

	/** The document was closed or replaced, or macros were turned off. */
	dispose(): void {
		this.#disposed = true;
		this.#stop();
		this.#closeAll();
	}
}
