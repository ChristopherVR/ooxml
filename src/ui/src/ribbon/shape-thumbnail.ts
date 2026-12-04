import { evaluatePresetShape } from 'ooxml-core/geometry';
import { shapeThumbnailPathWith } from './shape-thumbnail-path';

export { SHAPE_THUMB_VIEW_BOX } from './shape-thumbnail-path';

export function shapeThumbnailPath(preset: string): string {
	return shapeThumbnailPathWith(evaluatePresetShape, preset);
}
