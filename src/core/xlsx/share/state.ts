// Where the code that shares drawings is kept once an edit session has filled it (`kit.ts`). Apart
// from `engine-state.ts`, which every screen of the suite loads.
import { engineState } from '../engine-registry';
import type { DrawingShareKit } from './kit';

export const drawingShareState = engineState<DrawingShareKit>('xlsx.drawingShare.v2');
