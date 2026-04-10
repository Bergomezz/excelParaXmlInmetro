const ExcelJS = require('exceljs');
const { create } = require('xmlbuilder2');
const fs = require('fs');

const arquivoParaLeitura =
  './MemorialDescritivo_Coroa,Pinhão & Corrente428H.xlsx';

async function processarPlanilha(caminhoArquivo, abaPlanilha) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(caminhoArquivo);
  const worksheet = workbook.getWorksheet(abaPlanilha);

  const listaFinalItens = [];

  // O loop percorre as linhas de 38 a 165
  for (let i = 38; i <= 165; i++) {
    const row = worksheet.getRow(i);

    // 1. Captura os dados da linha
    const marcasBrutas = row.getCell('A').text;
    const modelo = row.getCell('C').text.trim();
    const descricao = row.getCell('E').text.trim();
    const codigoBarras = row.getCell('H').text.trim();

    // Pula linhas vazias
    if (!marcasBrutas || !modelo || !descricao) continue;

    // 2. Transforma a célula de marcas em um Array (Lista)
    const arrayMarcas = marcasBrutas
      .split(/[/|\n]/)
      .map(m => m.trim())
      .filter(m => m.length > 0);

    // 3. Para cada marca da lista, cria um item no XML
    // Se houver 16 marcas e 129 linhas de modelo, o total será a multiplicação deles
    arrayMarcas.forEach(marca => {
      listaFinalItens.push({
        Marca: marca,
        Modelo: modelo,
        Nome: descricao,
        Codigo: !codigoBarras || codigoBarras === 'N/A' ? '' : codigoBarras,
      });
    });
  }

  // 4. Construção do XML final
  const root = create({ version: '1.0', encoding: 'UTF-8' }).ele(
    'ArrayOfItemSolicitacao'
  );

  listaFinalItens.forEach(item => {
    const node = root.ele('ItemSolicitacao');
    node.ele('Marca').txt(item.Marca);
    node.ele('Modelo').txt(item.Modelo);
    node.ele('Nome').txt(item.Nome);
    node.ele('CodigosBarras').ele('Codigo').txt(item.Codigo);
  });

  const xmlString = root.end({ prettyPrint: true });
  fs.writeFileSync('INMETRO_todas_as_marcas.xml', xmlString);

  console.log(`--- Processamento Concluído ---`);
  console.log(`Total de itens gerados: ${listaFinalItens.length}`);
}

processarPlanilha(arquivoParaLeitura, 1).catch(err =>
  console.error('Erro ao processar:', err)
);
