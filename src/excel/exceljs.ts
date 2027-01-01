import type ExcelJSNamespace from 'exceljs';

/** ExcelJS is large, so it loads with the first import or export. It is CommonJS: bundlers differ on where its exports land. */
export const loadExcelJS = async (): Promise<typeof ExcelJSNamespace> => {
    const loaded = await import('exceljs');
    return loaded.default ?? (loaded as unknown as typeof ExcelJSNamespace);
};
