import { testWorkers } from '../../../../scripts/ci/test-workers.mjs';

export default {
	test: {
		maxWorkers: testWorkers(),
		testTimeout: 30_000,
	},
};
