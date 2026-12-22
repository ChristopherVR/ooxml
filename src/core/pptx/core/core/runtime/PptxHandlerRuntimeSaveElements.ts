import { XmlObject, TextSegment } from '../../types';
import type {
	ConnectorPptxElement,
	MediaPptxElement,
	PptxElementWithText,
	PptxImageLikeElement,
} from '../../types';
import { selectNotesBodyShapes } from './notes-body-shapes';
import { applyNotesParagraphEdits, notesParagraphSources } from './notes-paragraph-edits';
import { preserveNotesParagraphXml } from './notes-paragraph-scoped-xml';
import { declareMathNamespaces, equationTextSegments } from './paragraph-equation';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveParagraphs';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	protected updateNotesXmlText(
		notesXmlObj: XmlObject,
		notesText: string | undefined,
		notesSegments?: TextSegment[],
		resolveHyperlinkRelationshipId?: (target: string) => string | undefined,
	): boolean {
		const notesRoot = notesXmlObj?.['p:notes'] as XmlObject | undefined;
		const spTree = (notesRoot?.['p:cSld'] as XmlObject | undefined)?.['p:spTree'] as
			| XmlObject
			| undefined;
		if (!spTree) {
			return false;
		}

		const shapes = this.ensureArray(spTree['p:sp']) as XmlObject[];
		if (shapes.length === 0) {
			return false;
		}

		const noteShapes = selectNotesBodyShapes(shapes);
		const notesBodyShape = noteShapes.find((shape) => Boolean(shape['p:txBody'])) ?? noteShapes[0];

		if (!notesBodyShape) {
			return false;
		}
		if (!notesBodyShape['p:txBody']) {
			notesBodyShape['p:txBody'] = {
				'a:bodyPr': {},
				'a:lstStyle': {},
			};
		}

		const txBody = notesBodyShape['p:txBody'] as XmlObject;

		// If the caller supplied both plain text and rich segments, check whether
		// the segments still match the plain text.  When a consumer sets
		// `slide.notes` directly without updating `notesSegments`, the stale
		// segments would otherwise take precedence (createParagraphsFromTextContent
		// prefers segments when they are present).  Discard stale segments so the
		// updated plain text wins.
		let effectiveSegments = notesSegments;
		if (notesSegments && notesSegments.length > 0 && notesText !== undefined) {
			// A break may carry no text, and the loaded text has no space at its ends.
			const segmentsText = notesSegments
				.map((s) => (s.isParagraphBreak || s.isLineBreak ? '\n' : String(s.text ?? '')))
				.join('');
			if (segmentsText.trim() !== notesText.trim()) {
				effectiveSegments = equationTextSegments(notesText, notesSegments);
			}
		}

		declareMathNamespaces(notesRoot, effectiveSegments);

		// Notes paragraphs carry their own `a:pPr` and `a:endParaRPr` (`tableParagraph`), so text
		// typed between two of them cannot shift one paragraph's layout to the next. Notes set as
		// plain text have none: those match the paragraphs already in the part by their position.
		const sources = notesParagraphSources(effectiveSegments);
		const paragraphs = preserveNotesParagraphXml(
			sources ?? this.ensureArray(txBody['a:p']),
			this.createParagraphsFromTextContent(
				notesText,
				undefined,
				effectiveSegments,
				resolveHyperlinkRelationshipId,
			),
		);
		txBody['a:p'] = effectiveSegments
			? applyNotesParagraphEdits(paragraphs, effectiveSegments, sources)
			: paragraphs;

		return true;
	}

	protected createPictureXml(el: PptxImageLikeElement, relationshipId: string): XmlObject {
		return this.elementXmlBuilder.createPictureXml(el, relationshipId);
	}

	protected createMediaGraphicFrameXml(el: MediaPptxElement, relationshipId: string): XmlObject {
		return this.elementXmlBuilder.createMediaGraphicFrameXml(el, relationshipId);
	}

	/**
	 * Determine MIME type from a media file path.
	 */
	protected getMediaMimeType(mediaPath: string | undefined): string | undefined {
		return this.mediaDataParser.getMediaMimeType(mediaPath);
	}

	protected createElementXml(el: PptxElementWithText): XmlObject {
		return this.elementXmlBuilder.createElementXml(el);
	}

	protected createConnectorXml(el: ConnectorPptxElement): XmlObject {
		return this.elementXmlBuilder.createConnectorXml(el);
	}
}
