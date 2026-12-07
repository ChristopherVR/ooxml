/**
 * Pure normalizer functions for editor animation attribute values.
 * Extracted from PptxEditorAnimationService to keep file sizes manageable.
 */
import type {
	PptxElementAnimation,
	PptxAnimationTimingCurve,
	PptxAnimationRepeatMode,
	PptxAnimationTrigger,
	PptxAnimationDirection,
	PptxAnimationSequence,
	PptxAfterAnimationAction,
} from '../types';

export function normalizeAnimationPreset(
	value: unknown,
): PptxElementAnimation['entrance'] | undefined {
	const token = String(value || '')
		.trim()
		.toLowerCase();
	if (!token) {
		return undefined;
	}

	const presetMap: Record<string, PptxElementAnimation['entrance']> = {
		none: 'none',
		// Entrance
		appear: 'appear',
		fadein: 'fadeIn',
		flyin: 'flyIn',
		zoomin: 'zoomIn',
		blindsin: 'blindsIn',
		boxin: 'boxIn',
		checkerboardin: 'checkerboardIn',
		expandin: 'expandIn',
		dissolvein: 'dissolveIn',
		flashin: 'flashIn',
		peekin: 'peekIn',
		randombarsin: 'randomBarsIn',
		wipein: 'wipeIn',
		riseup: 'riseUp',
		bouncein: 'bounceIn',
		floatin: 'floatIn',
		swivel: 'swivel',
		spinnerin: 'spinnerIn',
		growturnin: 'growTurnIn',
		splitin: 'splitIn',
		wheelin: 'wheelIn',
		// Exit
		fadeout: 'fadeOut',
		flyout: 'flyOut',
		zoomout: 'zoomOut',
		disappear: 'disappear',
		bounceout: 'bounceOut',
		wipeout: 'wipeOut',
		shrinkout: 'shrinkOut',
		dissolveout: 'dissolveOut',
		// Emphasis
		spin: 'spin',
		pulse: 'pulse',
		colorwave: 'colorWave',
		bounce: 'bounce',
		flash: 'flash',
		growshrink: 'growShrink',
		teeter: 'teeter',
		transparency: 'transparency',
		boldflash: 'boldFlash',
		wave: 'wave',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(presetMap, token) ? presetMap[token] : undefined;
}

export function normalizeTrigger(value: unknown): PptxAnimationTrigger | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAnimationTrigger> = {
		onClick: 'onClick',
		// Both interactive triggers used to be missing here, so an effect the
		// panel set to "On click of" / "On bookmark" reloaded with no trigger at
		// all and fell back to a plain click step.
		onShapeClick: 'onShapeClick',
		onMediaBookmark: 'onMediaBookmark',
		onHover: 'onHover',
		afterPrevious: 'afterPrevious',
		withPrevious: 'withPrevious',
		afterDelay: 'afterDelay',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}

export function normalizeTimingCurve(value: unknown): PptxAnimationTimingCurve | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAnimationTimingCurve> = {
		ease: 'ease',
		'ease-in': 'ease-in',
		'ease-out': 'ease-out',
		linear: 'linear',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}

export function normalizeRepeatMode(value: unknown): PptxAnimationRepeatMode | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAnimationRepeatMode> = {
		untilNextClick: 'untilNextClick',
		untilEndOfSlide: 'untilEndOfSlide',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}

export function normalizeDirection(value: unknown): PptxAnimationDirection | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAnimationDirection> = {
		fromLeft: 'fromLeft',
		fromRight: 'fromRight',
		fromTop: 'fromTop',
		fromBottom: 'fromBottom',
		fromTopLeft: 'fromTopLeft',
		fromTopRight: 'fromTopRight',
		fromBottomLeft: 'fromBottomLeft',
		fromBottomRight: 'fromBottomRight',
		horizontal: 'horizontal',
		vertical: 'vertical',
		horizontalIn: 'horizontalIn',
		horizontalOut: 'horizontalOut',
		verticalIn: 'verticalIn',
		verticalOut: 'verticalOut',
		in: 'in',
		out: 'out',
		objectCenter: 'objectCenter',
		slideCenter: 'slideCenter',
		inSlightly: 'inSlightly',
		outSlightly: 'outSlightly',
		inFromScreenCenter: 'inFromScreenCenter',
		outFromScreenCenter: 'outFromScreenCenter',
		outFromScreenBottom: 'outFromScreenBottom',
		inToScreenBottom: 'inToScreenBottom',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}

export function normalizeSequence(value: unknown): PptxAnimationSequence | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAnimationSequence> = {
		asOne: 'asOne',
		byParagraph: 'byParagraph',
		byWord: 'byWord',
		byLetter: 'byLetter',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}

export function normalizeAfterAnimation(value: unknown): PptxAfterAnimationAction | undefined {
	const token = String(value || '').trim();
	if (!token) {
		return undefined;
	}
	const map: Record<string, PptxAfterAnimationAction> = {
		none: 'none',
		hideOnNextClick: 'hideOnNextClick',
		hideAfterAnimation: 'hideAfterAnimation',
		dimToColor: 'dimToColor',
	};
	// Own keys only; a token like "constructor" must not read Object.prototype.
	return Object.hasOwn(map, token) ? map[token] : undefined;
}
