export const DESIGN_CHROME_GROUP = {
  // Document design: the client brand picker. Contextual, because the control means nothing
  // until a host registers a brand list through `setBrandChrome`; an adapter places it when
  // the host asks for a picker.
  id: 'design',
  labelKey: 'brand.picker.label',
  contextual: true,
  controls: [
    {
      // A text dropdown of **None** and the registered brand names; the value is a brand id,
      // or `''` for **None**. See `brand-chrome.ts`.
      id: 'brand',
      shape: 'dropdown',
      labelKey: 'brand.picker.label',
      paths: null,
      valueKey: 'brand.picker.none',
      state: { kind: 'value' },
    },
  ],
} as const;
