import type { DocxTextBlock } from '@docx-editor.dev/angular';

/**
 * Starter form blocks of the example host. A real host loads its blocks from its own store and
 * passes them to `<docx-editor [textBlocks]>` or `<docx-editor-text-blocks [blocks]>`. A block with
 * `html` keeps its formatting in text mode; `text` is its plain form and the filter source. In text
 * box mode the box is transparent and has no outline, unless the block sets a `boxStyle`.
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
  {
    id: 'aviso-formatado',
    name: 'Aviso importante',
    category: 'Formatado',
    description: 'Negrito, itálico e cor',
    text: 'Atenção: preencha todos os campos.\nCampos marcados com * são obrigatórios.',
    html:
      '<p><b>Atenção:</b> preencha <span style="color:#C00000">todos</span> os campos.</p>' +
      '<p><i>Campos marcados com * são obrigatórios.</i></p>',
  },
  {
    id: 'documentos-formatado',
    name: 'Documentos anexos',
    category: 'Formatado',
    description: 'Lista com marcadores',
    text: 'Documentos anexos:\nRG\nComprovante de residência',
    html:
      '<p><b>Documentos anexos:</b></p>' + '<ul><li>RG</li><li>Comprovante de residência</li></ul>',
  },
  {
    id: 'observacao-caixa',
    name: 'Observação em destaque',
    category: 'Caixa de texto',
    description: 'Caixa verde com contorno tracejado',
    text: 'Observação:',
    boxStyle: {
      fill: { color: 'A1a1a1' },
    },
  },
];
