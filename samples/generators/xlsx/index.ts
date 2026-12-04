/** The Excel sample workbooks. */
// The workbooks add their charts with the synchronous `EditSession.addChart`, which needs Excel's
// chart engine registered: the published entries import it statically, the sources load it on
// demand, so the generators import it here as the published entries do.
import '../../../src/core/xlsx/chart-kit';
import type { SampleDefinition } from '../lib/types';
import { financialModel } from './financial-model/index';
import { operationsTracker } from './operations-tracker/index';
import { salesAnalysis } from './sales-analysis/index';

export const samples: SampleDefinition[] = [financialModel, salesAnalysis, operationsTracker];
