// The design view labels of the template designer (`report-template-designer` task 4.1).

import { describe, expect, test } from 'bun:test';
import * as template from '../../template/index.ts';
import { templateDesignView } from '../template-designer-design-view.ts';
import { createSurfaceTemplateDesign } from '../surface-template-design.ts';
import type { ContentControlBoundaryRecord } from '@docx-editor.dev/core/layout';

describe('templateDesignView', () => {
  const view = templateDesignView(template);

  test('a marker gets its kind and path, and a band kind is marked as a band', () => {
    expect(view.markerOf('dx:list:dias')).toEqual({ kind: 'list', text: 'list dias', band: true });
    expect(view.markerOf('dx:unless:$.dias')).toEqual({
      kind: 'unless',
      text: 'unless $.dias',
      band: true,
    });
    expect(view.markerOf('dx:field:totals.QTD')).toEqual({
      kind: 'field',
      text: 'field totals.QTD',
      band: false,
    });
    expect(view.markerOf('dx:image:logo')?.band).toBe(false);
  });

  test('a dx: tag that cannot be read is an invalid marker, and other tags are no marker', () => {
    expect(view.markerOf('dx:table:rows')).toEqual({
      kind: 'invalid',
      text: 'invalid table:rows',
      band: false,
    });
    expect(view.markerOf('dx:field:a..b')?.kind).toBe('invalid');
    expect(view.markerOf('customer')).toBeNull();
    expect(view.markerOf('DX:field:a')).toBeNull();
  });

  test('an invalid tag copies a bounded part of the file text', () => {
    const marker = view.markerOf(`dx:${'x'.repeat(10_000)}`)!;
    expect(marker.kind).toBe('invalid');
    expect(marker.text.length).toBeLessThanOrEqual(200);
  });

  test('the host label builds the text', () => {
    const translated = templateDesignView(
      template,
      (kind, path) => `${kind.toUpperCase()}: ${path}`
    );
    expect(translated.markerOf('dx:list:dias')?.text).toBe('LIST: dias');
  });
});

describe('createSurfaceTemplateDesign', () => {
  const control = (id: string, tag?: string) =>
    ({ id, ...(tag ? { tag } : {}) }) as unknown as ContentControlBoundaryRecord;

  test('off gives no markers; on maps each dx: control id and repaints once per change', () => {
    let repaints = 0;
    const design = createSurfaceTemplateDesign(
      null,
      () => {},
      () => (repaints += 1)
    );
    const controls = [control('a', 'dx:list:dias'), control('b', 'name'), control('c')];
    expect(design.markers(controls)).toBeUndefined();

    const view = templateDesignView(template);
    design.set(view);
    design.set(view);
    expect(repaints).toBe(1);
    const markers = design.markers(controls)!;
    expect([...markers.keys()]).toEqual(['a']);
    // The same control list gives the same map, so the paint key does not move.
    expect(design.markers(controls)).toBe(markers);

    design.set(null);
    expect(repaints).toBe(2);
    expect(design.markers(controls)).toBeUndefined();
  });
});
