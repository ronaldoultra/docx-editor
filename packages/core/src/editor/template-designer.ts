// The report template designer facade (`report-template-designer` §3, design D2).
//
// The designer places, lists, changes, and removes `dx:` markers in the open editor. It reads
// the live package of the session store, so it needs no save and reread. The pure template
// logic stays in the `template` lane; this facade reaches that lane only through `import()`,
// the same pattern as the `pdf` lane in `runChromeExport`. A host that never opens the
// designer never loads the template lane.

import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import { contentControlPropertiesOf } from '../store/package/content-control-nodes.ts';
import { parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type * as TemplateLane from '../template/index.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';
import {
  joinListScope,
  templateOutline,
  type TemplateOutlineEntry,
} from './template-designer-outline.ts';

export { joinListScope, type TemplateOutlineEntry };

/** The template lane module, as `import()` gives it. */
type TemplateModule = typeof TemplateLane;

/**
 * What the designer reads from an editor. A `DocxEditorInstance` satisfies it. The surface is
 * read at each use, because an editor can open a new document or remount its surface.
 */
export interface TemplateDesignerHost {
  readonly surface: PaginatedSurface | null;
}

export interface TemplateDesigner {
  /**
   * The list scope at a selection: the `dx:list` paths of the controls that hold the head of
   * the selection, outermost first, joined with `[]`, such as `dias[].vendas[]`. A list path
   * with `$.` starts again from the root. `''` outside every list, and when no document is
   * open. The default selection is the live selection of the editor.
   */
  scopeAt(selection?: SemanticSelection): string;
  /**
   * The markers of the open document, in document order over the body, then the headers and
   * footers. Each call reads the current revision, so the outline follows every change; the
   * same revision returns the same array. Empty when no document is open.
   */
  templateMarkers(): readonly TemplateOutlineEntry[];
}

/** The deepest ancestry the scope walk follows. A deeper tree gives the root scope. */
const MAX_ANCESTRY = 256;

/** The list paths that hold a node, outermost first. Null when the walk passes its cap. */
function listPathsAbove(
  template: TemplateModule,
  part: OoxmlPart,
  nodeId: string
): TemplateLane.TemplateDataPath[] | null {
  const paths: TemplateLane.TemplateDataPath[] = [];
  let id = nodeId;
  for (let depth = 0; depth <= MAX_ANCESTRY; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return paths.reverse();
    if (parent.kind === 'contentControl') {
      const parse = template.parseTemplateTag(contentControlPropertiesOf(parent).tag ?? '');
      if (parse.status === 'marker' && parse.kind === 'list') paths.push(parse.path);
    }
    id = parent.id;
  }
  return null;
}

class SurfaceTemplateDesigner implements TemplateDesigner {
  private outline: { pkg: OoxmlPackage; entries: readonly TemplateOutlineEntry[] } | null = null;

  constructor(
    private readonly host: TemplateDesignerHost,
    private readonly template: TemplateModule
  ) {}

  scopeAt(selection?: SemanticSelection): string {
    const surface = this.host.surface;
    if (!surface) return '';
    const head = (selection ?? surface.state().selection).head;
    const part = partOfNodeId(surface.session, head.paragraphId);
    if (!part) return '';
    const paths = listPathsAbove(this.template, part, head.paragraphId);
    return paths ? joinListScope(paths) : '';
  }

  templateMarkers(): readonly TemplateOutlineEntry[] {
    const surface = this.host.surface;
    if (!surface) return [];
    const pkg = surface.session.currentPackage();
    let outline = this.outline;
    if (outline?.pkg !== pkg) {
      const { markers } = this.template.collectTemplateMarkers(pkg);
      outline = { pkg, entries: templateOutline(pkg, markers) };
      this.outline = outline;
    }
    return outline.entries;
  }
}

/**
 * Create a template designer over an editor. The first call loads the template lane.
 */
export async function createTemplateDesigner(
  editor: TemplateDesignerHost
): Promise<TemplateDesigner> {
  const template = await import('../template/index.ts');
  return new SurfaceTemplateDesigner(editor, template);
}
