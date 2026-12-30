// @vitest-environment happy-dom
import type { PptxCommentMention, PptxModernCommentAuthor } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { CommentMentionTextarea } from './CommentMentionTextarea';

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

const AUTHORS: PptxModernCommentAuthor[] = [
	{ id: 'author-1', name: 'Alice', initials: 'AL' },
	{ id: 'author-2', name: 'Bob', initials: 'BO' },
];

interface HarnessHandle {
	getText: () => string;
	getMentions: () => PptxCommentMention[];
}

function Harness({
	initialValue,
	onReady,
}: {
	initialValue: string;
	onReady?: (handle: HarnessHandle) => void;
}): React.ReactElement {
	const [value, setValue] = React.useState(initialValue);
	const [mentions, setMentions] = React.useState<PptxCommentMention[]>([]);

	onReady?.({ getText: () => value, getMentions: () => mentions });

	return (
		<CommentMentionTextarea
			value={value}
			mentions={mentions}
			authors={AUTHORS}
			onChange={(text, next) => {
				setValue(text);
				setMentions(next);
			}}
		/>
	);
}

function dispatchSelect(textarea: HTMLTextAreaElement, caret: number): void {
	textarea.focus();
	textarea.setSelectionRange(caret, caret);
	textarea.click();
}

describe('commentMentionTextarea (wave-4 B5)', () => {
	it('lists an author matching the typed query, and accepting inserts the mention', () => {
		let handle: HarnessHandle | null = null;
		act(() => {
			root.render(
				<Harness
					initialValue='@al'
					onReady={(h) => {
						handle = h;
					}}
				/>,
			);
		});

		const textarea = container.querySelector('textarea') as HTMLTextAreaElement;
		act(() => {
			dispatchSelect(textarea, 3);
		});

		const options = container.querySelectorAll('[data-testid="pptx-comment-mention-option"]');

		expect(options).toHaveLength(1);
		expect(options[0].textContent).toBe('Alice');

		act(() => {
			(options[0] as HTMLButtonElement).dispatchEvent(
				new MouseEvent('mousedown', { bubbles: true, cancelable: true }),
			);
		});

		expect(handle!.getText()).toBe('@Alice ');

		const mentions = handle!.getMentions();

		expect(mentions).toHaveLength(1);
		expect(mentions[0].startIndex).toBe(0);
		// `.length` here is `PptxCommentMention.length` (a character-span field),
		// not an array/string length, so `toHaveLength` does not apply.
		// oxlint-disable-next-line vitest/prefer-to-have-length
		expect(mentions[0].length).toBe('@Alice'.length);
		expect(mentions[0].personId).toBe('author-1');
	});

	it('can continue typing before existing text immediately after accepting with Enter', () => {
		act(() => {
			root.render(<Harness initialValue='Ask @alabout the budget.' />);
		});
		const field = container.querySelector('textarea')!;
		act(() => dispatchSelect(field, 7));
		act(() => {
			field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
		});

		expect(field.value).toBe('Ask @Alice about the budget.');
		expect(field.selectionStart).toBe('Ask @Alice '.length);
		expect(field.selectionEnd).toBe(field.selectionStart);
	});

	it('shows no suggestion list when the caret is not inside an @-token', () => {
		act(() => {
			root.render(<Harness initialValue='hello world' />);
		});

		expect(container.querySelector('[data-testid="pptx-comment-mention-suggestions"]')).toBeNull();
	});
});
