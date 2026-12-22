import { loadModule } from './load-module';

/** The code that few drawings or commands need. */
export const loadOnDemand = (): Promise<typeof import('./on-demand')> =>
	loadModule(() => import('./on-demand'), 'readVisioShapeSheet');
