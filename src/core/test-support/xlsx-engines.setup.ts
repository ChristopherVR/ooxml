// The published Excel bundles import Excel's engines (charts, SmartArt, shape geometry) statically
// (`xlsx-engine-inline` in tsup.config.ts), so their synchronous APIs work at once. Tests run the
// sources, where each engine is a dynamic import; registering them here gives every test the
// published behaviour. The on-demand loading itself is tested with fresh registries
// (`xlsx/chart-engine.test.ts`, `xlsx/drawing-engines.test.ts`).
import '../xlsx/chart-kit';
import '../xlsx/smart-art-kit';
