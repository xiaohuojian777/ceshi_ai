export interface Order {
  id: string;
  externalCode?: string;
  senderName: string;
  senderPhone: string;
  senderAddress: string;
  receiverName: string;
  receiverPhone: string;
  receiverAddress: string;
  weight: number;
  pieces: number;
  temperature: '常温' | '冷藏' | '冷冻';
  remark?: string;
  status: 'pending' | 'submitted' | 'completed';
  createdAt: Date;
  updatedAt: Date;
}

export interface ColumnMapping {
  id: string;
  excelColumn: string;
  systemField: keyof Order;
  createdAt: Date;
}

export interface Template {
  id: string;
  name: string;
  columnMappings: ColumnMapping[];
  createdAt: Date;
  updatedAt: Date;
}

export interface ParsedRow {
  rowIndex: number;
  data: Partial<Order>;
  errors: RowError[];
}

export interface RowError {
  field: string;
  message: string;
}

export interface ImportProgress {
  totalRows: number;
  processedRows: number;
  currentFile: string;
  status: 'idle' | 'parsing' | 'mapping' | 'validating' | 'completed' | 'error';
}