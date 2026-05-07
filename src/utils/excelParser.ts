import * as XLSX from 'xlsx';
import type { Order, ParsedRow, RowError } from '@/types';

const REQUIRED_FIELDS: (keyof Order)[] = [
  'senderName',
  'senderPhone',
  'senderAddress',
  'receiverName',
  'receiverPhone',
  'receiverAddress',
  'weight',
  'pieces',
  'temperature'
];

const TEMPERATURE_OPTIONS = ['常温', '冷藏', '冷冻'];

const COLUMN_ALIASES: Record<string, (keyof Order)[]> = {
  'senderName': ['发件人', '发件人姓名', '寄件人', '寄件人姓名', 'sender', 'senderName'],
  'senderPhone': ['发件人电话', '发件人手机', '寄件人电话', '寄件人手机', 'senderPhone'],
  'senderAddress': ['发件人地址', '寄件人地址', 'senderAddress'],
  'receiverName': ['收件人', '收件人姓名', '收货人', '收货人姓名', 'receiver', 'receiverName'],
  'receiverPhone': ['收件人电话', '收件人手机', '收货人电话', '收货人手机', 'receiverPhone'],
  'receiverAddress': ['收件人地址', '收货人地址', 'receiverAddress'],
  'weight': ['重量', '重量(kg)', 'weight', 'Weight'],
  'pieces': ['件数', '包裹数', '数量', 'pieces', 'Pieces'],
  'temperature': ['温层', '温度', 'temperature', 'Temperature'],
  'externalCode': ['外部编码', '订单号', '单号', 'externalCode'],
  'remark': ['备注', '说明', 'remark', 'Remark']
};

export function parseExcel(file: File): Promise<{ headers: string[], rows: string[][] }> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        
        if (!sheetName) {
          reject(new Error('Excel文件中没有工作表'));
          return;
        }
        
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        if (jsonData.length === 0) {
          reject(new Error('Excel文件为空'));
          return;
        }
        
        const headers = jsonData[0] as string[];
        const rows = jsonData.slice(1) as string[][];
        
        resolve({ headers, rows });
      } catch (error) {
        reject(new Error('解析Excel文件失败: ' + (error as Error).message));
      }
    };
    
    reader.onerror = () => reject(new Error('读取文件失败'));
    reader.readAsArrayBuffer(file);
  });
}

export function autoDetectColumnMapping(headers: string[]): Record<string, keyof Order | null> {
  const mapping: Record<string, keyof Order | null> = {};
  
  for (const header of headers) {
    const trimmedHeader = header.trim();
    let matchedField: keyof Order | null = null;
    
    for (const [field, aliases] of Object.entries(COLUMN_ALIASES)) {
      if (aliases.some(alias => 
        trimmedHeader.includes(alias) || alias.includes(trimmedHeader) ||
        trimmedHeader.toLowerCase() === alias.toLowerCase()
      )) {
        matchedField = field as keyof Order;
        break;
      }
    }
    
    mapping[header] = matchedField;
  }
  
  return mapping;
}

export function validateRow(row: Record<string, any>, rowIndex: number): ParsedRow {
  const errors: RowError[] = [];
  const data: Partial<Order> = {};
  
  for (const field of REQUIRED_FIELDS) {
    const value = row[field];
    
    if (value === undefined || value === null || value === '') {
      errors.push({
        field: field,
        message: `${getFieldDisplayName(field)}不能为空`
      });
      continue;
    }
    
    switch (field) {
      case 'senderPhone':
      case 'receiverPhone':
        if (!/^1[3-9]\d{9}$/.test(String(value))) {
          errors.push({
            field: field,
            message: `${getFieldDisplayName(field)}格式错误`
          });
        } else {
          data[field] = String(value);
        }
        break;
        
      case 'weight':
        const weight = parseFloat(String(value));
        if (isNaN(weight) || weight <= 0) {
          errors.push({
            field: field,
            message: `${getFieldDisplayName(field)}必须为正数`
          });
        } else {
          data[field] = weight;
        }
        break;
        
      case 'pieces':
        const pieces = parseInt(String(value));
        if (isNaN(pieces) || pieces <= 0 || !Number.isInteger(pieces)) {
          errors.push({
            field: field,
            message: `${getFieldDisplayName(field)}必须为正整数`
          });
        } else {
          data[field] = pieces;
        }
        break;
        
      case 'temperature':
        const temp = String(value);
        if (!TEMPERATURE_OPTIONS.includes(temp)) {
          errors.push({
            field: field,
            message: `${getFieldDisplayName(field)}必须是常温/冷藏/冷冻之一`
          });
        } else {
          data[field] = temp as Order['temperature'];
        }
        break;
        
      default:
        data[field] = String(value);
    }
  }
  
  if (row.externalCode) {
    data.externalCode = String(row.externalCode);
  }
  if (row.remark) {
    data.remark = String(row.remark);
  }
  
  return {
    rowIndex,
    data,
    errors
  };
}

export function getFieldDisplayName(field: keyof Order): string {
  const displayNames: Record<keyof Order, string> = {
    id: 'ID',
    externalCode: '外部编码',
    senderName: '发件人姓名',
    senderPhone: '发件人电话',
    senderAddress: '发件人地址',
    receiverName: '收件人姓名',
    receiverPhone: '收件人电话',
    receiverAddress: '收件人地址',
    weight: '重量(kg)',
    pieces: '件数',
    temperature: '温层',
    remark: '备注',
    status: '状态',
    createdAt: '创建时间',
    updatedAt: '更新时间'
  };
  return displayNames[field];
}

export function exportToExcel(orders: Order[]): Blob {
  const headers = ['外部编码', '发件人姓名', '发件人电话', '发件人地址', 
                   '收件人姓名', '收件人电话', '收件人地址', '重量(kg)', 
                   '件数', '温层', '备注'];
  
  const data = orders.map(order => [
    order.externalCode || '',
    order.senderName,
    order.senderPhone,
    order.senderAddress,
    order.receiverName,
    order.receiverPhone,
    order.receiverAddress,
    order.weight,
    order.pieces,
    order.temperature,
    order.remark || ''
  ]);
  
  const worksheet = XLSX.utils.aoa_to_sheet([headers, ...data]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, '订单数据');
  
  return XLSX.write(workbook, { type: 'blob', bookType: 'xlsx' });
}