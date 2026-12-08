/**
 * Carregamento sob demanda das bibliotecas pesadas de planilhas e PDF
 * para manter o bundle inicial leve e rápido.
 */

let xlsxPromise: Promise<typeof import('xlsx')> | null = null;

export async function loadXlsx(): Promise<typeof import('xlsx')> {
  if (!xlsxPromise) {
    xlsxPromise = Promise.all([
      import('xlsx'),
      import('xlsx/dist/cpexcel.full.mjs'),
    ]).then(([XLSX, cptable]) => {
      if (typeof (XLSX as any).set_cptable === 'function') {
        (XLSX as any).set_cptable(cptable);
      }
      return XLSX;
    });
  }
  return xlsxPromise;
}

export async function loadJsPdf(): Promise<{
  jsPDF: typeof import('jspdf').default;
  autoTable: typeof import('jspdf-autotable').default;
}> {
  const [jspdfMod, autoTableMod] = await Promise.all([
    import('jspdf'),
    import('jspdf-autotable'),
  ]);
  return {
    jsPDF: jspdfMod.default,
    autoTable: autoTableMod.default,
  };
}
