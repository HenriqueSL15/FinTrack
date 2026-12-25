import ExcelJS from "exceljs";
import AnaliseInvestimento from "@/components/layout/Simulators/AnaliseInvestimento";
import Result from "@/components/layout/Simulators/Result";

interface ExportSimulationParams {
  data: AnaliseInvestimento;
  vpl?: Result;
  tir?: Result;
  cae?: Result;
  chartBase64?: string;
}

export async function exportSimulationToExcel({
  data,
  vpl,
  tir,
  cae,
  chartBase64,
}: ExportSimulationParams): Promise<void> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Análise de Investimento");

  // Largura das colunas
  sheet.columns = [
    { width: 28 },
    { width: 22 }, 
    { width: 20 }, 
    { width: 28 }, 
  ];

  // Cabeçalho
  sheet.mergeCells("A1:D1");
  const titleCell = sheet.getCell("A1");
  titleCell.value = "FinTrack - Análise de Investimento";
  titleCell.font = { bold: true, size: 14, color: { argb: "FFFFFFFF" } };
  titleCell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF18181B" },
  };
  titleCell.alignment = { vertical: "middle", horizontal: "center" };
  sheet.getRow(1).height = 28;

  sheet.addRow([`Gerado em: ${new Date().toLocaleDateString("pt-BR")}`]);
  sheet.addRow([]);

  // Parâmetros da Simulação
  const paramHeader = sheet.addRow(["Parâmetros da Simulação", "Valor"]);
  paramHeader.font = { bold: true };

  const pvRow = sheet.addRow(["Investimento Inicial (Mês 0)", -data.PV]);
  pvRow.getCell(2).numFmt = "R$ #,##0.00";

  sheet.addRow(["Prazo do Projeto", `${data.n} meses`]);
  sheet.addRow(["TMA (% a.m.)", `${data.i.toFixed(2).replace(".", ",")}%`]);
  sheet.addRow([]);

  // Resultados
  const resHeader = sheet.addRow(["Indicador", "Resultado", "Status"]);
  resHeader.font = { bold: true };

  [vpl, tir, cae].forEach((item) => {
    if (!item) return;
    const row = sheet.addRow([item.title, item.text, item.viable || "-"]);
    if (item.success === 1) {
      row.getCell(2).font = { bold: true, color: { argb: "FF15803D" } };
    } else if (item.success === 0) {
      row.getCell(2).font = { bold: true, color: { argb: "FFB91C1C" } };
    }
  });
  sheet.addRow([]);

  // Fluxos Cadastrados
  const fluxHeader = sheet.addRow(["Fluxo", "Período", "Valor", "Tipo"]);
  fluxHeader.font = { bold: true };

  const initialRow = sheet.addRow([
    "Investimento Inicial",
    "Mês 0",
    -data.PV,
    "Investimento",
  ]);
  initialRow.getCell(3).numFmt = "R$ #,##0.00";

  data.fArr.forEach((f, idx) => {
    const periodo =
      f.finalMonth !== undefined
        ? `Mês ${f.initialMonth} a ${f.finalMonth}`
        : `Mês ${f.initialMonth}`;
    const valor = f.type === "Despesa" ? -f.value : f.value;

    const row = sheet.addRow([`Fluxo ${idx + 1}`, periodo, valor, f.type]);
    row.getCell(3).numFmt =
      f.finalMonth !== undefined ? 'R$ #,##0.00"/mês"' : "R$ #,##0.00";
  });

  // Gráfico do Chart.js ao lado direito (a partir da coluna F)
  if (chartBase64) {
    const imageId = workbook.addImage({
      base64: chartBase64,
      extension: "png",
    });

    sheet.addImage(imageId, {
      tl: { col: 5, row: 1 }, 
      ext: { width: 520, height: 280 },
    });
  }

  // Gera o arquivo em memória e dispara o download
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `fintrack-analise-investimento-${new Date().toISOString().split("T")[0]}.xlsx`;
  link.click();
  URL.revokeObjectURL(url);
}