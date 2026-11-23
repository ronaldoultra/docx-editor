import {
  Injectable,
  InjectionToken,
  signal,
  type EmbeddedViewRef,
  type Signal,
  type TemplateRef,
  type ViewContainerRef,
} from '@angular/core';
import {
  observeUnsupportedElements,
  unsupportedElementRuleMatches,
  type DocxEditorInstance,
  type UnsupportedElement,
  type UnsupportedElementHost,
  type UnsupportedElementRule,
} from '@docx-editor.dev/core/editor';

/**
 * The template context of a `docxEditorUnsupportedElement` template: the occurrence as
 * `$implicit` and as `element`.
 *
 * @public
 */
export interface DocxUnsupportedElementContext {
  /** The occurrence, for `let-element`. */
  readonly $implicit: UnsupportedElement;
  /** The occurrence, for `let-element="element"`. */
  readonly element: UnsupportedElement;
}

/**
 * The rules of the `docxEditorUnsupportedElement` declarations of one root, in mount order,
 * and the painted occurrences that each declaration wins. The first matching rule wins.
 *
 * @internal
 */
@Injectable()
export class UnsupportedElementRegistry {
  private readonly entries = new Map<symbol, UnsupportedElementRule>();
  private readonly ranks = new Map<symbol, number>();
  private nextRank = 0;
  private editor: DocxEditorInstance | null = null;
  private observed: readonly UnsupportedElementHost[] = [];
  private stop: (() => void) | undefined;
  private scheduled = false;
  private readonly versionSignal = signal(0);

  /** Changes on each rule or occurrence change. */
  readonly version: Signal<number> = this.versionSignal.asReadonly();

  /** Add or replace the rule of a declaration. A replaced rule keeps its priority. */
  register(id: symbol, rule: UnsupportedElementRule): void {
    if (!this.ranks.has(id)) this.ranks.set(id, this.nextRank++);
    this.entries.set(id, rule);
    this.apply();
  }

  /** Remove the rule of a declaration. */
  unregister(id: symbol): void {
    if (this.entries.delete(id)) this.apply();
  }

  /** Give the rules to this engine, now and after each change. `null` disconnects. */
  connect(editor: DocxEditorInstance | null): void {
    this.editor = editor;
    if (editor) this.apply();
  }

  /** The rules in priority order, for the construction of an engine. */
  current(): readonly UnsupportedElementRule[] {
    return this.ordered().map(([, rule]) => rule);
  }

  /** Observe the painted occurrences inside this element. `null` stops. */
  setContainer(container: HTMLElement | null): void {
    this.stop?.();
    for (const host of this.observed) host.setCustomized(false);
    this.observed = [];
    this.stop = container
      ? observeUnsupportedElements(container, (next) => {
          this.observed = next;
          this.notify();
        })
      : undefined;
    this.notify();
  }

  /** The occurrences whose first matching rule is the rule of `id`. Reactive. */
  hosts(id: symbol): readonly UnsupportedElementHost[] {
    this.versionSignal();
    const rules = this.ordered();
    return this.observed.filter(
      (host) =>
        rules.find(([, rule]) => unsupportedElementRuleMatches(rule, host.unsupported))?.[0] === id
    );
  }

  private ordered(): [symbol, UnsupportedElementRule][] {
    return [...this.entries].sort((a, b) => this.ranks.get(a[0])! - this.ranks.get(b[0])!);
  }

  private notify(): void {
    this.versionSignal.update((n) => n + 1);
  }

  private apply(): void {
    this.notify();
    if (this.scheduled) return;
    this.scheduled = true;
    queueMicrotask(() => {
      this.scheduled = false;
      this.editor?.setUnsupportedElementRules(this.current());
    });
  }
}

/**
 * The registry of `<docx-editor>`, so that declarations in its content reach the root inside
 * its view.
 *
 * @internal
 */
export const PACKAGED_UNSUPPORTED_REGISTRY = new InjectionToken<UnsupportedElementRegistry>(
  'docx-packaged-unsupported-registry'
);

// A new winner can mount before the earlier one is destroyed. Only the current owner of a
// host gives the built-in fallback back.
const owners = new WeakMap<UnsupportedElementHost, symbol>();

/**
 * One rendered template over one occurrence. Its nodes move into the occurrence's slot. The
 * engine shows them only when they hold an element or text, so a template that renders
 * nothing keeps the built-in fallback.
 *
 * @internal
 */
export class UnsupportedElementPlaceholder {
  private readonly owner = Symbol('unsupported-host-owner');
  private readonly view: EmbeddedViewRef<DocxUnsupportedElementContext>;

  constructor(
    readonly host: UnsupportedElementHost,
    container: ViewContainerRef,
    template: TemplateRef<DocxUnsupportedElementContext>
  ) {
    const element = host.unsupported;
    this.view = container.createEmbeddedView(template, { $implicit: element, element });
    host.slot.append(...this.view.rootNodes);
    this.view.detectChanges();
    owners.set(host, this.owner);
    host.setCustomized(true);
  }

  destroy(): void {
    this.view.destroy();
    if (owners.get(this.host) !== this.owner) return;
    owners.delete(this.host);
    this.host.setCustomized(false);
  }
}

/**
 * The placeholders of one template, kept in step with a list of occurrences.
 *
 * @internal
 */
export class UnsupportedElementPlaceholders {
  private readonly byKey = new Map<string, UnsupportedElementPlaceholder>();

  constructor(
    private readonly container: ViewContainerRef,
    private readonly template: TemplateRef<DocxUnsupportedElementContext>
  ) {}

  sync(hosts: readonly UnsupportedElementHost[]): void {
    const next = new Map(hosts.map((host) => [host.key, host]));
    for (const [key, placeholder] of this.byKey) {
      if (next.get(key) === placeholder.host) continue;
      placeholder.destroy();
      this.byKey.delete(key);
    }
    for (const [key, host] of next) {
      if (!this.byKey.has(key)) {
        this.byKey.set(key, new UnsupportedElementPlaceholder(host, this.container, this.template));
      }
    }
  }

  clear(): void {
    for (const placeholder of this.byKey.values()) placeholder.destroy();
    this.byKey.clear();
  }
}
