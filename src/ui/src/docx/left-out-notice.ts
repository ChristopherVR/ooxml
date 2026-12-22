import { LEFT_OUT_MESSAGE } from 'ooxml-core/collab';
import { translateCollabText } from 'ooxml-core/i18n';
import { emit } from './events';

/** Says once in a session that something a co-author sent is not in the document. */
export function reportLeftOut(element: HTMLElement, locale: string): void {
	emit(element, 'document-warning', translateCollabText(LEFT_OUT_MESSAGE, locale));
}
