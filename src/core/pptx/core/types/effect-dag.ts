import type { XmlObject } from './common';

export type EffectDagBlendMode = 'darken' | 'lighten' | 'mult' | 'over' | 'screen';
export type EffectDagContainerType = 'sib' | 'tree';

export type EffectDagNode =
	| EffectDagContainer
	| EffectDagBlend
	| EffectDagXfrm
	| EffectDagRelOff
	| EffectDagBlur
	| EffectDagAlphaOutset
	| EffectDagPresetShadow
	| EffectDagRawLeaf;

export interface EffectDagContainer {
	kind: 'cont';
	type: EffectDagContainerType;
	name?: string;
	children: EffectDagNode[];
}

export interface EffectDagBlend {
	kind: 'blend';
	mode: EffectDagBlendMode;
	container: EffectDagContainer;
}

export interface EffectDagXfrm {
	kind: 'xfrmEffect';
	sx?: number;
	sy?: number;
	kx?: number;
	ky?: number;
	tx?: number;
	ty?: number;
}

export interface EffectDagRelOff {
	kind: 'relOff';
	tx?: number;
	ty?: number;
}

/** Typed CT_BlurEffect with its original payload retained for lossless edits. */
export interface EffectDagBlur {
	kind: 'blur';
	radiusEmu?: number;
	grow?: boolean;
	xml: XmlObject;
}

/** Typed CT_AlphaOutsetEffect with original XML retained for lossless edits. */
export interface EffectDagAlphaOutset {
	kind: 'alphaOutset';
	radiusEmu?: number;
	xml: XmlObject;
}

/** Typed CT_PresetShadowEffect with colour and extension XML retained verbatim. */
export interface EffectDagPresetShadow {
	kind: 'prstShdw';
	preset?: `shdw${number}`;
	distanceEmu?: number;
	direction?: number;
	xml: XmlObject;
}

/** One image operation of an effect graph; `input`, `mask` and `image` name earlier steps. */
export type EffectGraphStep =
	/** The element as painted. Always the first step. */
	| { kind: 'source' }
	/** A colour matrix: four rows of R, G, B, A and a constant, on 0..1 channels. */
	| { kind: 'matrix'; input: number; values: number[] }
	/**
	 * A move in pixels plus fractions of the element's box. `onSlide`: the direction stays that of
	 * the slide when the element is turned.
	 */
	| {
			kind: 'offset';
			input: number;
			x: number;
			y: number;
			relativeX?: number;
			relativeY?: number;
			onSlide?: boolean;
	  }
	/** A Gaussian blur, by its standard deviation in pixels. */
	| { kind: 'blur'; input: number; deviation: number }
	/** The shape grown by a radius in pixels, or shrunk by a negative one. */
	| { kind: 'grow'; input: number; radius: number }
	/** The input, its alpha multiplied by that of `mask`. */
	| { kind: 'mask'; input: number; mask: number }
	/** Images from the bottom up, each laid over the ones before it. */
	| { kind: 'composite'; layers: { image: number; blend?: EffectDagBlendMode }[] };

/** An effect DAG as the steps that paint it. */
export interface EffectPaintGraph {
	steps: EffectGraphStep[];
	/** The step that is the finished picture. */
	output: number;
}

/**
 * How an `a:effectDag` was read: never written to the file. `loaded` holds the effect fields of
 * the style as they were at load, so that an edit of one of them retires the graph
 * (`effectDagAsLoaded`).
 */
export interface EffectDagPaint {
	loaded: Record<string, unknown>;
	/** Absent when the style's one list of effects paints the DAG, or the graph is too large. */
	graph?: EffectPaintGraph;
}

export interface EffectDagRawLeaf {
	kind: 'raw';
	tag: string;
	xml: Record<string, unknown>;
}
