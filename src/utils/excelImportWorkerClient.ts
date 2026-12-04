import type { Branch, Product, SalesTarget } from '../types/retail';
import {
  type ParsedDailySalesPerfResult,
  type ParsedDailyStockResult,
  type ParsedGenericMasterTable,
  type ParsedInvoicesResult,
  type ParsedMasterHargaResult,
  type ParsedMasterProductResult,
  type ParsedTargetsResult,
  parseCustomerInvoicesRows,
  parseDailySalesPerformanceSheets,
  parseDailyStockRows,
  parseGenericMasterRows,
  parseMasterHargaRows,
  parseMasterProductRows,
  parseTargetsRows,
  readAllSpreadsheetSheetsFromBuffer,
  readSpreadsheetMatrixFromBuffer,
} from './excelImport';
import type { WorkerParseMessage, WorkerParseRequest } from '../workers/excelImportWorker';
import { readTagProductRules } from './tagProductRules';
import { readStoredMasterDataset } from './masterSubmenuStorage';

type ParsePayload =
  | {
      task: 'master-product';
      branches: Branch[];
      existingProducts: Product[];
    }
  | {
      task: 'customer-invoices';
      branches: Branch[];
      masterProducts: Product[];
      defaultBranchId?: string;
    }
  | {
      task: 'targets';
      branches: Branch[];
      existingBranchTargets: SalesTarget[];
    }
  | {
      task: 'daily-stock';
      branches: Branch[];
      masterProducts: Product[];
    }
  | {
      task: 'daily-sales-perf';
      existingBranches: Branch[];
    }
  | {
      task: 'master-harga';
    }
  | {
      task: 'generic-master';
      hintKeywords: string[];
    };

export type ParseResultByTask = {
  'master-product': ParsedMasterProductResult;
  'customer-invoices': ParsedInvoicesResult;
  targets: ParsedTargetsResult;
  'daily-stock': ParsedDailyStockResult;
  'daily-sales-perf': ParsedDailySalesPerfResult;
  'master-harga': ParsedMasterHargaResult;
  'generic-master': ParsedGenericMasterTable;
};

let sharedWorker: Worker | null = null;
let workerDisabled = false;
let nextReqId = 1;

const pendingRequests = new Map<
  number,
  {
    resolve: (val: unknown) => void;
    reject: (err: Error) => void;
    onProgress?: (stage: string) => void;
  }
>();

function getWorker(): Worker | null {
  if (workerDisabled || typeof Worker === 'undefined') return null;
  if (sharedWorker) return sharedWorker;
  try {
    const w = new Worker(new URL('../workers/excelImportWorker.ts', import.meta.url), {
      type: 'module',
    });
    w.onmessage = (event: MessageEvent<WorkerParseMessage>) => {
      const msg = event.data;
      const entry = pendingRequests.get(msg.id);
      if (!entry) return;
      if (msg.type === 'progress') {
        entry.onProgress?.(msg.stage);
      } else if (msg.type === 'result') {
        pendingRequests.delete(msg.id);
        entry.resolve(msg.result);
      } else if (msg.type === 'error') {
        pendingRequests.delete(msg.id);
        entry.reject(new Error(msg.error));
      }
    };
    w.onerror = () => {
      // Fallback cleanly if worker fails to boot in restricted environments
      workerDisabled = true;
      sharedWorker = null;
      pendingRequests.forEach((entry) => {
        entry.reject(new Error('WORKER_UNAVAILABLE'));
      });
      pendingRequests.clear();
    };
    sharedWorker = w;
    return w;
  } catch {
    workerDisabled = true;
    return null;
  }
}

function runSyncFallback(
  buffer: ArrayBuffer,
  fileName: string,
  payload: ParsePayload,
  onProgress?: (stage: string) => void
): unknown {
  onProgress?.('Membaca file Excel/CSV...');
  if (payload.task === 'daily-sales-perf') {
    const sheets = readAllSpreadsheetSheetsFromBuffer(buffer, fileName);
    const totalRows = sheets.reduce((s, sh) => s + sh.rows.length, 0);
    onProgress?.(`Memproses ${totalRows.toLocaleString('id-ID')} baris dari ${sheets.length} sheet...`);
    return parseDailySalesPerformanceSheets(sheets, payload.existingBranches);
  }
  const { rows } = readSpreadsheetMatrixFromBuffer(buffer, fileName);
  onProgress?.(`Memproses ${rows.length.toLocaleString('id-ID')} baris data...`);
  switch (payload.task) {
    case 'master-product':
      return parseMasterProductRows(
        rows,
        payload.branches,
        payload.existingProducts,
        readTagProductRules(),
        readStoredMasterDataset('master-tag-product').rows
      );
    case 'customer-invoices':
      return parseCustomerInvoicesRows(
        rows,
        payload.branches,
        payload.masterProducts,
        payload.defaultBranchId,
        readTagProductRules(),
        readStoredMasterDataset('master-tag-product').rows
      );
    case 'targets':
      return parseTargetsRows(rows, payload.branches, payload.existingBranchTargets);
    case 'daily-stock':
      return parseDailyStockRows(rows, payload.branches, payload.masterProducts, fileName);
    case 'master-harga':
      return parseMasterHargaRows(rows, fileName);
    case 'generic-master':
      return parseGenericMasterRows(rows, payload.hintKeywords);
  }
}

function compactProductsForWorker(
  task: ParsePayload['task'],
  products: Product[]
): Product[] {
  if (task === 'daily-stock') {
    // parseDailyStockRows only reads sku & itemCode — stripping heavy stockByBranch & daily price maps cuts clone overhead >95%
    return products.map(
      (p) =>
        ({
          itemCode: p.itemCode,
          sku: p.sku,
        }) as Product
    );
  }
  if (task === 'customer-invoices') {
    // parseCustomerInvoicesRows never reads stockByBranch, dailyCostByDate, or dailySellPriceByDate
    return products.map(
      (p) =>
        ({
          id: p.id,
          itemCode: p.itemCode,
          sku: p.sku,
          name: p.name,
          dept: p.dept,
          subdept: p.subdept,
          category: p.category,
          subcategory: p.subcategory,
          baseUom: p.baseUom,
          costPrice: p.costPrice,
          sellPrice: p.sellPrice,
          minStock: p.minStock,
          tag: p.tag,
          status: p.status,
          ...(p.imageUrl ? { imageUrl: p.imageUrl } : {}),
          stockByBranch: {},
        }) as Product
    );
  }
  return products;
}

/**
 * Parse an uploaded Excel/CSV file inside a dedicated Web Worker (zero UI freeze)
 * with automatic main-thread fallback if Web Workers are unavailable.
 */
export async function parseSpreadsheetFileOffThread<T extends ParsePayload>(
  file: File,
  payload: T,
  onProgress?: (stage: string) => void
): Promise<ParseResultByTask[T['task']]> {
  onProgress?.('Membaca buffer file...');
  const buffer = await file.arrayBuffer();
  const worker = getWorker();

  const extraTagPayload =
    payload.task === 'master-product' || payload.task === 'customer-invoices'
      ? {
          tagRules: readTagProductRules(),
          masterTagRows: readStoredMasterDataset('master-tag-product').rows,
        }
      : {};

  if (worker) {
    // Keep a fallback copy only if file is small, otherwise retry by re-reading file if worker crashes
    const id = nextReqId++;
    try {
      const compactPayload =
        payload.task === 'customer-invoices' || payload.task === 'daily-stock'
          ? {
              ...payload,
              masterProducts: compactProductsForWorker(payload.task, payload.masterProducts),
            }
          : payload;
      const result = await new Promise<unknown>((resolve, reject) => {
        pendingRequests.set(id, { resolve, reject, onProgress });
        const message = {
          id,
          fileName: file.name,
          buffer,
          ...compactPayload,
          ...extraTagPayload,
        } as WorkerParseRequest;
        // Transfer ArrayBuffer zero-copy to the Worker thread
        worker.postMessage(message, [buffer]);
      });
      return result as ParseResultByTask[T['task']];
    } catch (err) {
      if (err instanceof Error && err.message === 'WORKER_UNAVAILABLE') {
        const freshBuffer = await file.arrayBuffer();
        return runSyncFallback(
          freshBuffer,
          file.name,
          payload,
          onProgress
        ) as ParseResultByTask[T['task']];
      }
      throw err;
    }
  }

  return runSyncFallback(buffer, file.name, payload, onProgress) as ParseResultByTask[T['task']];
}
