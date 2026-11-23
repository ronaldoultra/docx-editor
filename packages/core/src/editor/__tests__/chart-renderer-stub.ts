// A chart renderer for tests of the chart chrome. The chrome shows Insert > Chart and Edit chart
// only while a chart renderer is installed (`chartsRenderable`). The stub draws nothing, so each
// chart keeps its placeholder.
import { installDrawingRenderers } from '../../store/package/drawing-renderers.ts';

/** Install the stub; the returned function removes it. */
export function installStubChartRenderer(): () => void {
  const warn = console.warn;
  // A document read earlier in the process starts the late-install warning; a test does not care.
  console.warn = () => {};
  try {
    installDrawingRenderers({ chart: () => null });
  } finally {
    console.warn = warn;
  }
  return () => installDrawingRenderers({ chart: undefined });
}
