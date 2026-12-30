import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { afterEach, beforeAll, expect, test } from 'vitest';

import { CommentMentionTextareaComponent } from './comment-mention-textarea.component';

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});

afterEach(() => TestBed.resetTestingModule());

test('accepts a mention in the current field before a host update reaches the template', () => {
	TestBed.configureTestingModule({ imports: [CommentMentionTextareaComponent] });
	// The JIT test build needs explicit signal inputs.
	TestBed.overrideComponent(CommentMentionTextareaComponent, {
		add: { inputs: ['text', 'authors'] },
	});
	const fixture = TestBed.createComponent(CommentMentionTextareaComponent);
	fixture.componentRef.setInput('text', signal(''));
	fixture.componentRef.setInput('authors', signal([{ id: 'a1', name: 'Alice' }]));
	fixture.detectChanges();
	const field = (fixture.nativeElement as HTMLElement).querySelector('textarea')!;
	field.value = 'Ask @alabout the budget.';
	field.setSelectionRange(7, 7);
	field.dispatchEvent(new Event('input'));
	field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));

	expect(field.value).toBe('Ask @Alice about the budget.');
	expect(field.selectionStart).toBe('Ask @Alice '.length);
	expect(field.selectionEnd).toBe(field.selectionStart);
});
