// A chart renderer for specs of the chart chrome. The chrome shows Insert > Chart and Edit chart
// only while a chart renderer is installed (`chartsRenderable`). The stub draws nothing, so each
// chart keeps its placeholder.
import { installDrawingRenderers } from '@docx-editor.dev/core/store';

/** Install the stub; the returned function removes it. */
export function installStubChartRenderer(): () => void {
  const warn = console.warn;
  // A document read earlier in the run starts the late-install warning; a spec does not care.
  console.warn = () => {};
  try {
    installDrawingRenderers({ chart: () => null });
  } finally {
    console.warn = warn;
  }
  return () => installDrawingRenderers({ chart: undefined });
}
