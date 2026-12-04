import {
  parseCustomerInvoicesRows,
  parseDailySalesPerformanceSheets,
  parseDailyStockRows,
  parseGenericMasterRows,
  parseMasterHargaRows,
  parseMasterProductRows,
  parseTargetsRows,
  readAllSpreadsheetSheetsFromBuffer,
  readSpreadsheetMatrixFromBuffer,
} from '../utils/excelImport';
import type { Branch, Product, SalesTarget } from '../types/retail';
import type { TagProductRule } from '../utils/tagProductRules';

export type WorkerParseRequest =
  | {
      id: number;
      task: 'master-product';
      fileName: string;
      buffer: ArrayBuffer;
      branches: Branch[];
      existingProducts: Product[];
      tagRules?: TagProductRule[];
      masterTagRows?: Array<Record<string, string>>;
    }
  | {
      id: number;
      task: 'customer-invoices';
      fileName: string;
      buffer: ArrayBuffer;
      branches: Branch[];
      masterProducts: Product[];
      defaultBranchId?: string;
      tagRules?: TagProductRule[];
      masterTagRows?: Array<Record<string, string>>;
    }
  | {
      id: number;
      task: 'targets';
      fileName: string;
      buffer: ArrayBuffer;
      branches: Branch[];
      existingBranchTargets: SalesTarget[];
    }
  | {
      id: number;
      task: 'daily-stock';
      fileName: string;
      buffer: ArrayBuffer;
      branches: Branch[];
      masterProducts: Product[];
    }
  | {
      id: number;
      task: 'daily-sales-perf';
      fileName: string;
      buffer: ArrayBuffer;
      existingBranches: Branch[];
    }
  | {
      id: number;
      task: 'master-harga';
      fileName: string;
      buffer: ArrayBuffer;
    }
  | {
      id: number;
      task: 'generic-master';
      fileName: string;
      buffer: ArrayBuffer;
      hintKeywords: string[];
    };

export type WorkerParseMessage =
  | { id: number; type: 'progress'; stage: string }
  | { id: number; type: 'result'; result: unknown }
  | { id: number; type: 'error'; error: string };

interface MinimalWorkerScope {
  onmessage: ((event: MessageEvent<WorkerParseRequest>) => void) | null;
  postMessage: (message: WorkerParseMessage) => void;
}

const workerScope = self as unknown as MinimalWorkerScope;

workerScope.onmessage = (event: MessageEvent<WorkerParseRequest>) => {
  const req = event.data;
  try {
    workerScope.postMessage({
      id: req.id,
      type: 'progress',
      stage: 'Membaca file Excel/CSV...',
    });

    let result: unknown;
    if (req.task === 'daily-sales-perf') {
      const sheets = readAllSpreadsheetSheetsFromBuffer(req.buffer, req.fileName);
      const totalRows = sheets.reduce((s, sh) => s + sh.rows.length, 0);
      workerScope.postMessage({
        id: req.id,
        type: 'progress',
        stage: `Memproses ${totalRows.toLocaleString('id-ID')} baris dari ${sheets.length} sheet...`,
      });
      result = parseDailySalesPerformanceSheets(sheets, req.existingBranches);
    } else {
      const { rows } = readSpreadsheetMatrixFromBuffer(req.buffer, req.fileName);

      workerScope.postMessage({
        id: req.id,
        type: 'progress',
        stage: `Memproses ${rows.length.toLocaleString('id-ID')} baris data...`,
      });

      switch (req.task) {
        case 'master-product':
          result = parseMasterProductRows(
            rows,
            req.branches,
            req.existingProducts,
            req.tagRules,
            req.masterTagRows
          );
          break;
        case 'customer-invoices':
          result = parseCustomerInvoicesRows(
            rows,
            req.branches,
            req.masterProducts,
            req.defaultBranchId,
            req.tagRules,
            req.masterTagRows
          );
          break;
        case 'targets':
          result = parseTargetsRows(rows, req.branches, req.existingBranchTargets);
          break;
        case 'daily-stock':
          result = parseDailyStockRows(rows, req.branches, req.masterProducts, req.fileName);
          break;
        case 'master-harga':
          result = parseMasterHargaRows(rows, req.fileName);
          break;
        case 'generic-master':
          result = parseGenericMasterRows(rows, req.hintKeywords);
          break;
      }
    }

    workerScope.postMessage({
      id: req.id,
      type: 'result',
      result,
    });
  } catch (err) {
    workerScope.postMessage({
      id: req.id,
      type: 'error',
      error: err instanceof Error ? err.message : 'Gagal membaca file Excel/CSV',
    });
  }
};
