
import * as XLSX from 'xlsx';
import { SourceRow, SheetType } from '../types';

/**
 * Parses an Excel file based on the specific sheet rules provided.
 */
export const parseExcelFile = async (file: File, type: SheetType): Promise<SourceRow[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const jsonData: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

        // Skip header row
        const rows = jsonData.slice(1);
        const result: SourceRow[] = [];

        rows.forEach((row) => {
          let customer = '';
          let qty = 0;
          let value = 0;
          let date = '';

          if (type === SheetType.OU) {
            // OU Sheet
            // Customer Name: Column A (0)
            // Quantity: Column I (8)
            // Value: Column K (10)
            // Delivery Date: Column L (11)
            customer = String(row[0] || '').trim();
            qty = Number(row[8] || 0);
            value = Number(row[10] || 0);
            date = formatDate(row[11]);
          } else {
            // ST Sheet
            // Customer Name: Column E (4)
            // Quantity: Column G (6)
            // Value: Column H (7)
            // Delivery Date: Column B (1)
            customer = String(row[4] || '').trim();
            qty = Number(row[6] || 0);
            value = Number(row[7] || 0);
            date = formatDate(row[1]);
          }

          if (customer && date) {
            result.push({ customer, qty, value, date });
          }
        });

        resolve(result);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
};

/**
 * Normalizes Excel date formats to YYYY-MM-DD
 */
const formatDate = (val: any): string => {
  if (!val) return '';
  
  // If it's a number (Excel date), convert it
  if (typeof val === 'number') {
    const date = XLSX.utils.format_cell({ v: val, t: 'd' });
    // We expect DD/MM/YYYY or similar; normalize to ISO
    const d = new Date(val * 86400000 - 2209161600000); // Rough conversion for basic sheetjs usage
    return d.toISOString().split('T')[0];
  }

  // If it's a string, try to parse
  try {
    const d = new Date(val);
    if (!isNaN(d.getTime())) {
      return d.toISOString().split('T')[0];
    }
  } catch {
    return String(val);
  }
  
  return String(val);
};

export const formatNumber = (num: number): string => {
  return new Intl.NumberFormat('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 2
  }).format(num);
};
