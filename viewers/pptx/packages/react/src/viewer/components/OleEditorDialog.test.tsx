// @vitest-environment happy-dom
/**
 * OleEditorDialog: the "Edit content" dialog for embedded OLE objects
 * (spreadsheet grid / document paragraphs / nested-deck slide titles,
 * plus Replace File). Builds real minimal payloads (xlsx/docx/pptx) the
 * same way `packages/core`'s own OLE editor tests do, rather than mocking
 * `pptx-viewer-core`, so this exercises the real async load -> edit ->
 * commit path a user's click actually runs.
 */
import JSZip from 'jszip';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import type { OlePptxElement } from 'pptx-viewer-core';
import { oleBytesToDataUrl, PptxHandler } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { OleEditorDialog } from './OleEditorDialog';

vi.mock<typeof import('../i18n/use-translation')>(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
	}),
}));

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
});

/** Flush pending microtasks/macrotasks so the dialog's async load effect settles before assertions. */
async function flush(rounds = 10): Promise<void> {
	await act(async () => {
		for (let i = 0; i < rounds; i++) {
			await new Promise<void>((resolve) => {
				setTimeout(resolve, 0);
			});
		}
	});
}

/**
 * Wait until `condition` holds, by rounds and not by time. A document load imports the Word reader
 * on first use, which takes as long as the machine is busy, so each round first waits for the
 * imports in flight; the rounds left are the load's own event-loop turns (a nested-deck load or
 * commit runs the full save/load pipeline), whose number does not depend on the load of the
 * machine. A 15 s deadline that gave up silently failed the next assertion instead of saying what
 * never happened, so this throws.
 */
async function until(what: string, condition: () => boolean, maxRounds = 200): Promise<void> {
	for (let round = 0; round < maxRounds; round += 1) {
		if (condition()) {
			return;
		}
		await act(async () => {
			await vi.dynamicImportSettled();
		});
		await flush(5);
	}
	throw new Error(`gave up waiting for ${what}`);
}

/** Wait until the dialog's "Loading content..." placeholder disappears. */
async function waitForLoadingToFinish(): Promise<void> {
	const loading = translationsEn['pptx.ole.editDialog.loading']!;
	await until(
		'the dialog to finish loading its content',
		() => !(container.textContent ?? '').includes(loading),
	);
}

/** Wait for `condition` after an edit (a nested-deck commit runs the full save/load pipeline). */
async function waitUntil(condition: () => boolean, maxRounds = 200): Promise<void> {
	await until('the edit to be committed', condition, maxRounds);
}

async function makeXlsxElement(): Promise<OlePptxElement> {
	const zip = new JSZip();
	zip.file(
		'xl/workbook.xml',
		'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets></workbook>',
	);
	// Worksheets are found through the workbook's relationships, in tab order.
	zip.file(
		'xl/_rels/workbook.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
	);
	zip.file(
		'xl/worksheets/sheet1.xml',
		'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>',
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return {
		id: 'ole1',
		type: 'ole',
		x: 0,
		y: 0,
		width: 100,
		height: 100,
		oleObjectType: 'excel',
		oleEmbeddedData: oleBytesToDataUrl(
			bytes,
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		),
	};
}

async function makeDocxElement(): Promise<OlePptxElement> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>',
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return {
		id: 'ole2',
		type: 'ole',
		x: 0,
		y: 0,
		width: 100,
		height: 100,
		oleObjectType: 'word',
		oleEmbeddedData: oleBytesToDataUrl(
			bytes,
			'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		),
	};
}

async function makeDeckElement(): Promise<OlePptxElement> {
	const { handler, data, createSlide } = await PptxHandler.createBlank({ initialSlideCount: 0 });
	data.slides.push(
		createSlide('Blank')
			.addText('Nested Title', { fontSize: 32, x: 0, y: 0, width: 400, height: 60 })
			.addText('Nested Body', { fontSize: 18, x: 0, y: 80, width: 400, height: 60 })
			.build(),
	);
	const bytes = await handler.save(data.slides);
	return {
		id: 'ole3',
		type: 'ole',
		x: 0,
		y: 0,
		width: 100,
		height: 100,
		oleObjectType: 'powerpoint',
		oleEmbeddedData: oleBytesToDataUrl(
			bytes,
			'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		),
	};
}

describe('oleEditorDialog', () => {
	it('renders nothing when closed', () => {
		act(() => {
			root.render(
				<OleEditorDialog
					isOpen={false}
					onClose={() => {}}
					element={{ id: 'x', type: 'ole', x: 0, y: 0, width: 1, height: 1 }}
					onUpdateElement={() => {}}
				/>,
			);
		});
		expect(container.innerHTML).toBe('');
	});

	it('loads and edits a spreadsheet cell, committing an oleContentDirty patch', async () => {
		const element = await makeXlsxElement();
		const onUpdateElement = vi.fn();
		act(() => {
			root.render(
				<OleEditorDialog
					isOpen
					onClose={() => {}}
					element={element}
					onUpdateElement={onUpdateElement}
				/>,
			);
		});
		await waitForLoadingToFinish();

		const cellInput = container.querySelector('table input');
		expect(cellInput).toBeInstanceOf(HTMLInputElement);
		const input = cellInput as HTMLInputElement;
		expect(input.value).toBe('10');

		const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
		act(() => {
			setter?.call(input, '250');
			// React delegates `onBlur` via the bubbling `focusout` event (native
			// `blur` does not bubble), so that is what a real blur triggers.
			input.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
		});
		// The commit re-encodes the workbook asynchronously; a fixed number of
		// flush rounds was not always enough under CI load, so poll like the
		// nested-deck case below does.
		await waitUntil(() => onUpdateElement.mock.calls.length > 0);
		// `onUpdateElement` fires mid-handler, before the trailing
		// `getOleSheetGrid` re-fetch that follows it settles. Give that
		// trailing await room to resolve before this test (and its `afterEach`
		// unmount) returns, so no save promise is still in flight once the
		// component is gone.
		await flush(20);

		expect(onUpdateElement).toHaveBeenCalledWith(
			expect.objectContaining({
				oleContentDirty: true,
				oleEmbeddedData: expect.stringMatching(/^data:/) as unknown as string,
			}),
		);
	});

	it('loads document paragraphs into editable textareas', async () => {
		const element = await makeDocxElement();
		act(() => {
			root.render(
				<OleEditorDialog isOpen onClose={() => {}} element={element} onUpdateElement={() => {}} />,
			);
		});
		await waitForLoadingToFinish();

		const textarea = container.querySelector('textarea');
		expect(textarea).toBeInstanceOf(HTMLTextAreaElement);
		expect((textarea as HTMLTextAreaElement).value).toBe('Hello');
	});

	it('lists every text-bearing shape on every nested-deck slide, and edits one specifically', async () => {
		const element = await makeDeckElement();
		const onUpdateElement = vi.fn();
		act(() => {
			root.render(
				<OleEditorDialog
					isOpen
					onClose={() => {}}
					element={element}
					onUpdateElement={onUpdateElement}
				/>,
			);
		});
		await waitForLoadingToFinish();

		const inputs = Array.from(
			container.querySelectorAll('input[type="text"]'),
		) as HTMLInputElement[];
		expect(inputs.map((i) => i.value)).toStrictEqual(['Nested Title', 'Nested Body']);

		const bodyInput = inputs[1]!;
		const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
		act(() => {
			setter?.call(bodyInput, 'Edited Body');
			bodyInput.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
		});
		await waitUntil(() => onUpdateElement.mock.calls.length > 0);
		// As above: `onUpdateElement` fires before the trailing
		// `getOleNestedDeckDetail` re-fetch (a full save/load round-trip) has
		// settled. Let it finish before this test returns and unmounts, rather
		// than leaving it to resolve after teardown.
		await flush(20);

		expect(onUpdateElement).toHaveBeenCalledWith(
			expect.objectContaining({ oleContentDirty: true }),
		);
		// The untouched title input must still read the original text.
		const refreshedInputs = Array.from(
			container.querySelectorAll('input[type="text"]'),
		) as HTMLInputElement[];
		expect(refreshedInputs.map((i) => i.value)).toStrictEqual(['Nested Title', 'Edited Body']);
	});

	it('shows the unsupported message for a plain (non-editable) payload kind', async () => {
		const element: OlePptxElement = {
			id: 'ole4',
			type: 'ole',
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			oleObjectType: 'pdf',
			oleEmbeddedData: oleBytesToDataUrl(new Uint8Array([1, 2, 3]), 'application/pdf'),
		};
		act(() => {
			root.render(
				<OleEditorDialog isOpen onClose={() => {}} element={element} onUpdateElement={() => {}} />,
			);
		});
		await flush();
		expect(container.textContent).toContain(translationsEn['pptx.ole.editDialog.unsupported']);
	});

	it('always offers the Replace File action, even for an unsupported kind', async () => {
		const element: OlePptxElement = {
			id: 'ole5',
			type: 'ole',
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			oleObjectType: 'pdf',
		};
		act(() => {
			root.render(
				<OleEditorDialog isOpen onClose={() => {}} element={element} onUpdateElement={() => {}} />,
			);
		});
		const button = Array.from(
			container.querySelector('pptx-ui-dialog-footer')?.shadowRoot?.querySelectorAll('button') ??
				[],
		).find((b) => b.textContent === translationsEn['pptx.ole.editDialog.replaceFile']);
		expect(button).toBeDefined();
	});

	it('takes the focus, and Escape closes it without reaching the canvas', async () => {
		const onClose = vi.fn();
		const canvas = vi.fn();
		const element: OlePptxElement = { id: 'x', type: 'ole', x: 0, y: 0, width: 1, height: 1 };
		window.addEventListener('keydown', canvas);
		act(() => {
			root.render(
				<OleEditorDialog isOpen onClose={onClose} element={element} onUpdateElement={() => {}} />,
			);
		});
		await flush();
		expect(container.querySelector('[role="dialog"]')?.contains(document.activeElement)).toBe(true);
		act(
			() =>
				void document.activeElement?.dispatchEvent(
					new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }),
				),
		);
		window.removeEventListener('keydown', canvas);
		expect(onClose).toHaveBeenCalledOnce();
		expect(canvas).not.toHaveBeenCalled();
	});

	it('has one Save button, the one of the shared footer', () => {
		act(() => {
			root.render(
				<OleEditorDialog
					isOpen
					onClose={() => {}}
					element={{ id: 'x', type: 'ole', x: 0, y: 0, width: 1, height: 1 }}
					onUpdateElement={() => {}}
				/>,
			);
		});
		const save = translationsEn['pptx.ole.editDialog.save'];
		const own = Array.from(container.querySelectorAll('button'));
		expect(own.filter((b) => b.textContent === save)).toHaveLength(0);
	});

	it('keeps the fields, and what is typed in them, while an edit is saved', async () => {
		const xlsx = await makeXlsxElement();
		function Host(): React.ReactElement {
			const [element, setElement] = React.useState(xlsx);
			return (
				<OleEditorDialog
					isOpen
					onClose={() => {}}
					element={element}
					onUpdateElement={(patch) => {
						saved.push(patch);
						setElement((current) => ({ ...current, ...patch }) as OlePptxElement);
					}}
				/>
			);
		}
		const saved: unknown[] = [];
		act(() => root.render(<Host />));
		await waitForLoadingToFinish();
		const input = container.querySelector<HTMLInputElement>('table input')!;
		input.value = '250';
		act(() => void input.dispatchEvent(new FocusEvent('focusout', { bubbles: true })));
		input.value = '250 and more';
		await waitUntil(() => saved.length > 0);
		await flush(20);
		expect(container.querySelector('table input')).toBe(input);
		expect(input.value).toBe('250 and more');
	});

	it('says that an empty file did not replace the content, and stays open', async () => {
		const onClose = vi.fn();
		const onUpdateElement = vi.fn();
		const element = await makeXlsxElement();
		act(() => {
			root.render(
				<OleEditorDialog
					isOpen
					onClose={onClose}
					element={element}
					onUpdateElement={onUpdateElement}
				/>,
			);
		});
		await waitForLoadingToFinish();
		const picker = container.querySelector<HTMLInputElement>('input[type="file"]')!;
		Object.defineProperty(picker, 'files', { value: [new File([], 'empty.xlsx')] });
		act(() => void picker.dispatchEvent(new Event('change', { bubbles: true })));
		await waitUntil(() => container.querySelector('[role="alert"]') !== null);
		expect(container.querySelector('[role="alert"]')?.textContent).toBe(
			translationsEn['pptx.ole.editDialog.saveError'],
		);
		expect(container.querySelector('table input')).not.toBeNull();
		expect(onClose).not.toHaveBeenCalled();
		expect(onUpdateElement).not.toHaveBeenCalled();
	});
});
