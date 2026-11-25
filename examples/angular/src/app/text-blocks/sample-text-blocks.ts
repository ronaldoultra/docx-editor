import type { DocxTextBlock } from '@docx-editor.dev/angular';

/**
 * Starter form blocks of the example host. A real host loads its blocks from its own store and
 * passes them to `<docx-editor [textBlocks]>` or `<docx-editor-text-blocks [blocks]>`.
 */
export const SAMPLE_TEXT_BLOCKS: readonly DocxTextBlock[] = [
  {
    id: 'solicitante',
    name: 'Dados do solicitante',
    category: 'Formulário',
    description: 'Nome, CPF e telefone',
    text: 'Nome completo:\nCPF:\nTelefone:',
  },
  {
    id: 'endereco',
    name: 'Endereço',
    category: 'Formulário',
    description: 'Logradouro, cidade e CEP',
    text: 'Logradouro:\nCidade/UF:\nCEP:',
  },
  {
    id: 'assinatura',
    name: 'Assinatura e data',
    category: 'Formulário',
    text: 'Local e data:\nAssinatura:',
  },
  {
    id: 'clausula-confidencialidade',
    name: 'Cláusula de confidencialidade',
    category: 'Cláusulas',
    text: 'As partes mantêm em sigilo as informações trocadas neste instrumento.',
  },
];
