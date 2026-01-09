
export interface SourceRow {
  customer: string;
  qty: number;
  value: number;
  date: string;
}

export interface ConsolidatedData {
  [customer: string]: {
    [date: string]: {
      qty: number;
      value: number;
    };
  };
}

export interface SummaryItem {
  label: string;
  qty: number;
  value: number;
}

export interface ReportConfig {
  dates: string[];
  customers: string[];
  data: ConsolidatedData;
  customerSummaries: SummaryItem[];
  dateSummaries: SummaryItem[];
}

export enum SheetType {
  OU = 'OU',
  ST = 'ST'
}

export type ViewTab = 'pivot' | 'analysis' | 'tables';
