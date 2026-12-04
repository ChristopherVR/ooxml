// The published Excel bundles import the chart engine statically (`xlsx-chart-engine-inline` in
// tsup.config.ts), so their synchronous chart APIs work at once. Tests run the sources, where the
// engine is a dynamic import; registering it here gives every test the published behaviour. The
// on-demand loading itself is tested with a fresh registry (`xlsx/chart-engine.test.ts`).
import '../xlsx/chart-kit';
