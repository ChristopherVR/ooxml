// The published `ooxml-core` bundles import Excel's chart engine statically, so a workbook's
// chart APIs work at once there; the tests resolve the core to its sources, where the engine is a
// dynamic import. Registering it here gives the tests the published behaviour. On-demand loading
// is tested in the core (`xlsx/chart-engine.test.ts`) and in the browser suites.
import '../core/xlsx/chart-kit';
