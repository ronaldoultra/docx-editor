import type { FontSource } from '@docx-editor.dev/core/contracts/editor';
import { isFontResolver } from '@docx-editor.dev/core/editor';
import { describe, expect, test } from 'vitest';
import { sampleBrand } from '../../testing/brand';
import { brandOption, initialBrandId } from './brand-options';
import { mergeBrandFonts } from './brand-state';

const A = sampleBrand('a');
const B = sampleBrand('b');

describe('brandOption', () => {
  test('false, null, and undefined turn the brand off', () => {
    expect(brandOption(false)).toBeNull();
    expect(brandOption(null)).toBeNull();
    expect(brandOption(undefined)).toBeNull();
  });

  test('one brand becomes a one-item list, and it is active', () => {
    const options = brandOption(A);
    expect(options).toEqual({ brands: [A] });
    expect(initialBrandId(options)).toBe('a');
  });

  test('a list becomes the options; a one-item list is active, a longer list is not', () => {
    expect(brandOption([A, B])).toEqual({ brands: [A, B] });
    expect(initialBrandId(brandOption([A]))).toBe('a');
    expect(initialBrandId(brandOption([A, B]))).toBeNull();
  });

  test('the options pass through, and active sets the initial id', () => {
    const options = { brands: [A, B], active: 'b', picker: true };
    expect(brandOption(options)).toBe(options);
    expect(initialBrandId(options)).toBe('b');
    expect(initialBrandId({ brands: [A], active: null })).toBeNull();
  });
});

describe('mergeBrandFonts', () => {
  const source = { id: 'brand-font' } as unknown as FontSource;
  const withFonts = sampleBrand('f', {
    fonts: { headings: 'Cambria', body: 'Arial', sources: [source] },
  });

  test('a brand without font sources keeps the fonts input', () => {
    const fonts = { sources: [] };
    expect(mergeBrandFonts(fonts, A)).toBe(fonts);
    expect(mergeBrandFonts(undefined, null)).toBeUndefined();
  });

  test('the brand sources come first in a configuration', () => {
    const other = { id: 'other' } as unknown as FontSource;
    expect(mergeBrandFonts(undefined, withFonts)).toEqual({ sources: [source] });
    expect(mergeBrandFonts({ sources: [other] }, withFonts)).toEqual({ sources: [source, other] });
  });

  test('a resolver stays a resolver', () => {
    const merged = mergeBrandFonts(() => undefined, withFonts);
    expect(typeof merged).toBe('function');
    expect(isFontResolver(merged)).toBe(true);
  });
});
