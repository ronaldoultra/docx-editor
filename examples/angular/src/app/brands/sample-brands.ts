import type { DocxBrand } from '@docx-editor.dev/angular';

/**
 * Three fictional client standards. A real host reads them from its back end. The fonts are
 * families that `packagedFonts()` substitutes, so the font notice does not show.
 */
export const SAMPLE_BRANDS: readonly DocxBrand[] = [
  {
    id: 'lima-associados',
    name: 'Lima & Associados Advocacia',
    colors: { primary: '1F2A44', secondary: 'B08D57', text: '1C1C1C', hyperlink: '1F4E79' },
    fonts: { headings: 'Cambria', body: 'Times New Roman' },
    header: {
      lines: ['Lima & Associados Advocacia', 'OAB/SP 12.345 · Av. Paulista, 1000 · São Paulo'],
      color: '1F2A44',
      rule: true,
    },
    footer: {
      lines: ['Documento confidencial'],
      align: 'center',
      color: '6B6B6B',
      pageNumber: 'page-of-pages',
    },
  },
  {
    id: 'clinica-aurora',
    name: 'Clínica Aurora',
    colors: { primary: '0E7C7B', secondary: '7FC8A9', accents: ['F5B041'], hyperlink: '0E7C7B' },
    fonts: { headings: 'Century Gothic', body: 'Calibri' },
    header: {
      lines: ['Clínica Aurora', 'Rua das Flores, 100 · (11) 4000-1000'],
      align: 'center',
      color: '0E7C7B',
    },
    footer: {
      lines: ['Paciente: {{ paciente }}'],
      color: '0E7C7B',
      rule: true,
      pageNumber: 'page',
    },
  },
  {
    id: 'construtora-horizonte',
    name: 'Construtora Horizonte',
    colors: { primary: 'D35400', secondary: '34495E', accents: ['7F8C8D'], text: '2C3E50' },
    fonts: { headings: 'Segoe UI', body: 'Arial' },
    header: {
      lines: ['Construtora Horizonte', 'CNPJ 00.000.000/0001-00'],
      color: '34495E',
      rule: true,
    },
    footer: {
      lines: ['Obra: {{ obra }}'],
      align: 'right',
      color: '34495E',
      pageNumber: 'page-of-pages',
    },
  },
];

/** Where each logo sits in the header, by brand id. */
const LOGO_PLACEMENT: Readonly<Record<string, 'header-left' | 'header-center' | 'header-right'>> = {
  'lima-associados': 'header-left',
  'clinica-aurora': 'header-center',
  'construtora-horizonte': 'header-right',
};

/** The logo file of each brand, in `public/brands/`. */
function logoUrl(id: string): string {
  return `brands/${id}.png`;
}

/**
 * The sample brands with their logos. A logo that does not load leaves its brand without a
 * logo, so the other brand values still apply.
 */
export async function loadSampleBrands(): Promise<readonly DocxBrand[]> {
  return Promise.all(
    SAMPLE_BRANDS.map(async (brand) => {
      try {
        const response = await fetch(logoUrl(brand.id));
        if (!response.ok) return brand;
        const data = new Uint8Array(await response.arrayBuffer());
        return {
          ...brand,
          logo: {
            data,
            widthPt: 36,
            heightPt: 36,
            placement: LOGO_PLACEMENT[brand.id] ?? 'header-left',
            altText: `Logotipo ${brand.name}`,
          },
        };
      } catch {
        return brand;
      }
    })
  );
}
