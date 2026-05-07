'use client';

import { useState, useEffect, useCallback } from 'react';
import {
  Upload,
  FileText,
  Table,
  Plus,
  Save,
  X,
  AlertCircle,
  CheckCircle,
  RefreshCw,
  ChevronRight,
  Download,
  Send,
  Search
} from 'lucide-react';
import type { Order, ParsedRow, ImportProgress } from '@/types';
import {
  parseExcel,
  autoDetectColumnMapping,
  validateRow,
  exportToExcel
} from '@/utils/excelParser';
import {
  getTemplates,
  saveTemplate,
  deleteTemplate,
  findMatchingTemplate,
  createTemplateFromMapping
} from '@/utils/templateManager';
import {
  getOrders,
  saveOrders,
  createOrder,
  searchOrders
} from '@/utils/orderStorage';

type TabType = 'upload' | 'preview' | 'submitted';

export default function Home() {
  const [activeTab, setActiveTab] = useState<TabType>('upload');
  const [templates, setTemplates] = useState(getTemplates());
  const [selectedTemplate, setSelectedTemplate] = useState<string | null>(null);
  const [uploadedFile, setUploadedFile] = useState<File | null>(null);
  const [headers, setHeaders] = useState<string[]>([]);
  const [rawRows, setRawRows] = useState<string[][]>([]);
  const [columnMapping, setColumnMapping] = useState<Record<string, any>>({});
  const [parsedRows, setParsedRows] = useState<ParsedRow[]>([]);
  const [importProgress, setImportProgress] = useState<ImportProgress>({
    totalRows: 0,
    processedRows: 0,
    currentFile: '',
    status: 'idle'
  });
  const [submittedOrders, setSubmittedOrders] = useState<Order[]>([]);
  const [searchKeyword, setSearchKeyword] = useState('');
  const [showTemplateModal, setShowTemplateModal] = useState(false);
  const [newTemplateName, setNewTemplateName] = useState('');
  const [editingCell, setEditingCell] = useState<{ row: number; field: string } | null>(null);
  const [cellValue, setCellValue] = useState('');
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [toastType, setToastType] = useState<'success' | 'error'>('success');

  const showToast = useCallback((message: string, type: 'success' | 'error' = 'success') => {
    setToastMessage(message);
    setToastType(type);
    setTimeout(() => setToastMessage(null), 3000);
  }, []);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setUploadedFile(file);
    setImportProgress({
      totalRows: 0,
      processedRows: 0,
      currentFile: file.name,
      status: 'parsing'
    });

    try {
      const { headers: excelHeaders, rows } = await parseExcel(file);
      setHeaders(excelHeaders);
      setRawRows(rows);
      
      const matchedTemplate = findMatchingTemplate(excelHeaders);
      if (matchedTemplate) {
        const mapping: Record<string, any> = {};
        matchedTemplate.columnMappings.forEach(m => {
          mapping[m.excelColumn] = m.systemField;
        });
        setColumnMapping(mapping);
        setSelectedTemplate(matchedTemplate.id);
        showToast(`已自动应用模板: ${matchedTemplate.name}`, 'success');
      } else {
        const autoMapping = autoDetectColumnMapping(excelHeaders);
        setColumnMapping(autoMapping);
        setSelectedTemplate(null);
      }

      setImportProgress(prev => ({ ...prev, status: 'mapping' }));
    } catch (error) {
      showToast((error as Error).message, 'error');
      setImportProgress({
        totalRows: 0,
        processedRows: 0,
        currentFile: '',
        status: 'error'
      });
    }
  };

  const handleMappingChange = (excelColumn: string, systemField: string | null) => {
    setColumnMapping(prev => ({
      ...prev,
      [excelColumn]: systemField
    }));
    setSelectedTemplate(null);
  };

  const applyTemplate = (templateId: string) => {
    const template = templates.find(t => t.id === templateId);
    if (!template) return;

    const mapping: Record<string, any> = {};
    template.columnMappings.forEach(m => {
      mapping[m.excelColumn] = m.systemField;
    });
    setColumnMapping(mapping);
    setSelectedTemplate(templateId);
    showToast(`已应用模板: ${template.name}`, 'success');
  };

  const saveCurrentMappingAsTemplate = () => {
    if (!newTemplateName.trim()) {
      showToast('请输入模板名称', 'error');
      return;
    }

    const template = createTemplateFromMapping(newTemplateName.trim(), columnMapping);
    saveTemplate(template);
    setTemplates(getTemplates());
    setShowTemplateModal(false);
    setNewTemplateName('');
    showToast('模板保存成功', 'success');
  };

  const handleDeleteTemplate = (id: string) => {
    deleteTemplate(id);
    setTemplates(getTemplates());
    if (selectedTemplate === id) {
      setSelectedTemplate(null);
    }
    showToast('模板已删除', 'success');
  };

  const previewData = () => {
    const data: ParsedRow[] = [];
    
    for (let i = 0; i < rawRows.length; i++) {
      const row = rawRows[i];
      const mappedRow: Record<string, any> = {};
      
      for (let j = 0; j < headers.length; j++) {
        const header = headers[j];
        const field = columnMapping[header];
        if (field) {
          mappedRow[field] = row[j];
        }
      }
      
      const parsed = validateRow(mappedRow, i + 2);
      data.push(parsed);
    }
    
    setParsedRows(data);
    setActiveTab('preview');
  };

  const handleCellEdit = (rowIndex: number, field: string, value: string) => {
    setParsedRows(prev => prev.map((row, idx) => {
      if (idx === rowIndex) {
        return {
          ...row,
          data: { ...row.data, [field]: value }
        };
      }
      return row;
    }));
  };

  const startCellEdit = (rowIndex: number, field: string) => {
    const row = parsedRows[rowIndex];
    const value = row.data[field as keyof Order];
    setCellValue(String(value ?? ''));
    setEditingCell({ row: rowIndex, field });
  };

  const finishCellEdit = () => {
    if (editingCell) {
      handleCellEdit(editingCell.row, editingCell.field, cellValue);
    }
    setEditingCell(null);
    setCellValue('');
  };

  const validateAllData = () => {
    const validated = parsedRows.map(row => validateRow(row.data, row.rowIndex));
    setParsedRows(validated);
    
    const hasErrors = validated.some(r => r.errors.length > 0);
    if (hasErrors) {
      showToast('请先修正所有错误', 'error');
    } else {
      submitOrders(validated);
    }
  };

  const submitOrders = async (validatedRows: ParsedRow[]) => {
    const orders: Order[] = validatedRows
      .filter(r => r.errors.length === 0)
      .map(r => createOrder(r.data));

    saveOrders(orders);
    setSubmittedOrders(getOrders());
    setActiveTab('submitted');
    showToast(`成功提交 ${orders.length} 条订单`, 'success');
  };

  const exportData = () => {
    const validRows = parsedRows.filter(r => r.errors.length === 0);
    const orders = validRows.map(r => createOrder(r.data));
    const blob = exportToExcel(orders);
    
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `订单数据_${Date.now()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const filteredOrders = searchKeyword 
    ? searchOrders(searchKeyword) 
    : submittedOrders;

  useEffect(() => {
    setSubmittedOrders(getOrders());
  }, []);

  const renderUploadTab = () => (
    <div className="max-w-4xl mx-auto">
      <div className="bg-white rounded-xl shadow-lg p-8">
        <div className="flex items-center gap-3 mb-6">
          <div className="p-3 bg-blue-100 rounded-lg">
            <Upload className="w-6 h-6 text-blue-600" />
          </div>
          <div>
            <h2 className="text-xl font-semibold text-gray-800">上传Excel文件</h2>
            <p className="text-gray-500 text-sm">支持 .xlsx / .xls 格式文件</p>
          </div>
        </div>

        <div 
          className={`border-2 border-dashed rounded-xl p-12 text-center transition-all cursor-pointer ${
            uploadedFile 
              ? 'border-green-500 bg-green-50' 
              : 'border-gray-300 hover:border-blue-500 hover:bg-blue-50'
          }`}
          onClick={() => document.getElementById('file-input')?.click()}
        >
          <input
            id="file-input"
            type="file"
            accept=".xlsx,.xls"
            onChange={handleFileUpload}
            className="hidden"
          />
          {uploadedFile ? (
            <div className="flex items-center justify-center gap-3">
              <CheckCircle className="w-12 h-12 text-green-500" />
              <div className="text-left">
                <p className="font-medium text-gray-800">{uploadedFile.name}</p>
                <p className="text-sm text-gray-500">{(uploadedFile.size / 1024).toFixed(1)} KB</p>
              </div>
            </div>
          ) : (
            <div>
              <FileText className="w-16 h-16 text-gray-400 mx-auto mb-4" />
              <p className="text-gray-600 mb-2">点击或拖拽文件到此处上传</p>
              <p className="text-sm text-gray-400">支持 .xlsx / .xls 格式</p>
            </div>
          )}
        </div>

        {headers.length > 0 && (
          <div className="mt-8">
            <h3 className="text-lg font-medium text-gray-800 mb-4">选择模板或调整列映射</h3>
            
            {templates.length > 0 && (
              <div className="mb-4">
                <p className="text-sm text-gray-600 mb-2">已保存的模板:</p>
                <div className="flex flex-wrap gap-2">
                  {templates.map(template => (
                    <button
                      key={template.id}
                      onClick={() => applyTemplate(template.id)}
                      className={`px-4 py-2 rounded-lg text-sm font-medium transition-all flex items-center gap-2 ${
                        selectedTemplate === template.id
                          ? 'bg-blue-500 text-white'
                          : 'bg-gray-100 text-gray-700 hover:bg-gray-200'
                      }`}
                    >
                      <FileText className="w-4 h-4" />
                      {template.name}
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          handleDeleteTemplate(template.id);
                        }}
                        className="ml-1 hover:text-red-500"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </button>
                  ))}
                </div>
              </div>
            )}

            <div className="bg-gray-50 rounded-lg p-4 overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="border-b border-gray-200">
                    <th className="text-left py-3 px-4 font-medium text-gray-700">Excel列名</th>
                    <th className="text-left py-3 px-4 font-medium text-gray-700">系统字段</th>
                    <th className="text-left py-3 px-4 font-medium text-gray-700">必填</th>
                  </tr>
                </thead>
                <tbody>
                  {headers.map(header => (
                    <tr key={header} className="border-b border-gray-100 hover:bg-gray-100">
                      <td className="py-3 px-4 text-gray-800">{header}</td>
                      <td className="py-3 px-4">
                        <select
                          value={columnMapping[header] || ''}
                          onChange={(e) => handleMappingChange(header, e.target.value || null)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                        >
                          <option value="">不映射</option>
                          <option value="externalCode">外部编码</option>
                          <option value="senderName">发件人姓名 *</option>
                          <option value="senderPhone">发件人电话 *</option>
                          <option value="senderAddress">发件人地址 *</option>
                          <option value="receiverName">收件人姓名 *</option>
                          <option value="receiverPhone">收件人电话 *</option>
                          <option value="receiverAddress">收件人地址 *</option>
                          <option value="weight">重量(kg) *</option>
                          <option value="pieces">件数 *</option>
                          <option value="temperature">温层 *</option>
                          <option value="remark">备注</option>
                        </select>
                      </td>
                      <td className="py-3 px-4">
                        {['senderName', 'senderPhone', 'senderAddress', 'receiverName', 
                          'receiverPhone', 'receiverAddress', 'weight', 'pieces', 'temperature'].includes(columnMapping[header]) && (
                          <span className="text-red-500 text-sm">*</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-6 flex justify-between items-center">
              <button
                onClick={() => setShowTemplateModal(true)}
                className="flex items-center gap-2 px-4 py-2 bg-gray-100 text-gray-700 rounded-lg hover:bg-gray-200 transition-colors"
              >
                <Save className="w-4 h-4" />
                保存映射为模板
              </button>
              <button
                onClick={previewData}
                className="flex items-center gap-2 px-6 py-2 bg-blue-500 text-white rounded-lg hover:bg-blue-600 transition-colors"
              >
                <Table className="w-4 h-4" />
                预览数据
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );

  const renderPreviewTab = () => {
    const hasErrors = parsedRows.some(r => r.errors.length > 0);
    const validRowCount = parsedRows.filter(r => r.errors.length === 0).length;

    return (
      <div className="max-w-6xl mx-auto">
        <div className="bg-white rounded-xl shadow-lg overflow-hidden">
          <div className="px-6 py-4 border-b border-gray-200 flex justify-between items-center">
            <div>
              <h2 className="text-xl font-semibold text-gray-800">数据预览与编辑</h2>
              <p className="text-gray-500 text-sm">
                共 {parsedRows.length} 条数据，有效 {validRowCount} 条，错误 {parsedRows.length - validRowCount} 条
              </p>
            </div>
            <div className="flex gap-3">
              <button
                onClick={() => setActiveTab('upload')}
                className="flex items-center gap-2 px-4 py-2 border border-gray-300 text-gray-700 rounded-lg hover:bg-gray-50 transition-colors"
              >
                <RefreshCw className="w-4 h-4" />
                返回调整
              </button>
              <button
                onClick={exportData}
                className="flex items-center gap-2 px-4 py-2 border border-green-500 text-green-600 rounded-lg hover:bg-green-50 transition-colors"
              >
                <Download className="w-4 h-4" />
                导出有效数据
              </button>
              <button
                onClick={validateAllData}
                disabled={hasErrors}
                className={`flex items-center gap-2 px-6 py-2 rounded-lg font-medium transition-colors ${
                  hasErrors 
                    ? 'bg-gray-200 text-gray-400 cursor-not-allowed' 
                    : 'bg-blue-500 text-white hover:bg-blue-600'
                }`}
              >
                <Send className="w-4 h-4" />
                提交下单
              </button>
            </div>
          </div>

          <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
            <table className="w-full excel-table">
              <thead>
                <tr>
                  <th className="sticky left-0 z-20">行号</th>
                  <th>外部编码</th>
                  <th>发件人姓名</th>
                  <th>发件人电话</th>
                  <th>发件人地址</th>
                  <th>收件人姓名</th>
                  <th>收件人电话</th>
                  <th>收件人地址</th>
                  <th>重量(kg)</th>
                  <th>件数</th>
                  <th>温层</th>
                  <th>备注</th>
                  <th className="sticky right-0 z-20">状态</th>
                </tr>
              </thead>
              <tbody>
                {parsedRows.map((row, idx) => (
                  <tr key={idx} className={row.errors.length > 0 ? 'error' : ''}>
                    <td className="sticky left-0 bg-inherit z-10">{row.rowIndex}</td>
                    {(['externalCode', 'senderName', 'senderPhone', 'senderAddress', 
                      'receiverName', 'receiverPhone', 'receiverAddress', 'weight', 
                      'pieces', 'temperature', 'remark'] as const).map(field => {
                      const cellError = row.errors.find(e => e.field === field);
                      const isEditing = editingCell?.row === idx && editingCell?.field === field;
                      
                      return (
                        <td 
                          key={field} 
                          className={cellError ? 'error' : ''}
                          onDoubleClick={() => startCellEdit(idx, field)}
                        >
                          {isEditing ? (
                            <input
                              type="text"
                              value={cellValue}
                              onChange={(e) => setCellValue(e.target.value)}
                              onBlur={finishCellEdit}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') finishCellEdit();
                              }}
                              className="cell-editor"
                              autoFocus
                            />
                          ) : (
                            <div className="relative">
                              <span>{String(row.data[field] ?? '')}</span>
                              {cellError && (
                                <div className="absolute left-full ml-2 top-0 bg-red-500 text-white text-xs px-2 py-1 rounded whitespace-nowrap z-30">
                                  {cellError.message}
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                      );
                    })}
                    <td className="sticky right-0 bg-inherit z-10">
                      {row.errors.length > 0 ? (
                        <span className="flex items-center gap-1 text-red-500 text-sm">
                          <AlertCircle className="w-4 h-4" />
                          {row.errors.length} 个错误
                        </span>
                      ) : (
                        <span className="flex items-center gap-1 text-green-500 text-sm">
                          <CheckCircle className="w-4 h-4" />
                          有效
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  };

  const renderSubmittedTab = () => (
    <div className="max-w-6xl mx-auto">
      <div className="bg-white rounded-xl shadow-lg overflow-hidden">
        <div className="px-6 py-4 border-b border-gray-200 flex justify-between items-center">
          <div>
            <h2 className="text-xl font-semibold text-gray-800">已导入订单列表</h2>
            <p className="text-gray-500 text-sm">共 {filteredOrders.length} 条订单</p>
          </div>
          <div className="flex gap-3">
            <div className="relative">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-gray-400" />
              <input
                type="text"
                placeholder="搜索订单..."
                value={searchKeyword}
                onChange={(e) => setSearchKeyword(e.target.value)}
                className="pl-10 pr-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent w-64"
              />
            </div>
            <button
              onClick={() => setActiveTab('upload')}
              className="flex items-center gap-2 px-4 py-2 bg-blue-500 text-white rounded-lg hover:bg-blue-600 transition-colors"
            >
              <Plus className="w-4 h-4" />
              导入新订单
            </button>
          </div>
        </div>

        <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
          <table className="w-full excel-table">
            <thead>
              <tr>
                <th className="sticky left-0 z-20">ID</th>
                <th>外部编码</th>
                <th>发件人姓名</th>
                <th>发件人电话</th>
                <th>发件人地址</th>
                <th>收件人姓名</th>
                <th>收件人电话</th>
                <th>收件人地址</th>
                <th>重量(kg)</th>
                <th>件数</th>
                <th>温层</th>
                <th>备注</th>
                <th className="sticky right-0 z-20">创建时间</th>
              </tr>
            </thead>
            <tbody>
              {filteredOrders.map(order => (
                <tr key={order.id}>
                  <td className="sticky left-0 bg-inherit z-10 font-mono text-sm">{order.id.slice(0, 8)}</td>
                  <td>{order.externalCode || '-'}</td>
                  <td>{order.senderName}</td>
                  <td>{order.senderPhone}</td>
                  <td>{order.senderAddress}</td>
                  <td>{order.receiverName}</td>
                  <td>{order.receiverPhone}</td>
                  <td>{order.receiverAddress}</td>
                  <td>{order.weight}</td>
                  <td>{order.pieces}</td>
                  <td>{order.temperature}</td>
                  <td>{order.remark || '-'}</td>
                  <td className="sticky right-0 bg-inherit z-10">
                    {new Date(order.createdAt).toLocaleString('zh-CN')}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {filteredOrders.length === 0 && (
          <div className="py-16 text-center text-gray-500">
            <FileText className="w-16 h-16 mx-auto mb-4 text-gray-300" />
            <p>暂无订单数据</p>
            <button
              onClick={() => setActiveTab('upload')}
              className="mt-4 text-blue-500 hover:text-blue-600"
            >
              立即导入订单
            </button>
          </div>
        )}
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-gray-100">
      <header className="bg-white shadow-sm sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex justify-between items-center h-16">
            <div className="flex items-center gap-3">
              <div className="p-2 bg-blue-500 rounded-lg">
                <FileText className="w-6 h-6 text-white" />
              </div>
              <div>
                <h1 className="text-xl font-bold text-gray-800">万能导入系统</h1>
                <p className="text-xs text-gray-500">多模板自动导入下单系统</p>
              </div>
            </div>
            
            <nav className="flex bg-gray-100 rounded-lg p-1">
              {[
                { key: 'upload' as const, label: '上传导入', icon: Upload },
                { key: 'preview' as const, label: '数据预览', icon: Table },
                { key: 'submitted' as const, label: '已导入订单', icon: FileText }
              ].map(tab => {
                const Icon = tab.icon;
                return (
                  <button
                    key={tab.key}
                    onClick={() => setActiveTab(tab.key)}
                    disabled={tab.key === 'preview' && headers.length === 0}
                    className={`flex items-center gap-2 px-4 py-2 rounded-md text-sm font-medium transition-all ${
                      activeTab === tab.key
                        ? 'bg-white text-blue-600 shadow-sm'
                        : 'text-gray-600 hover:text-gray-900 disabled:opacity-50 disabled:cursor-not-allowed'
                    }`}
                  >
                    <Icon className="w-4 h-4" />
                    {tab.label}
                  </button>
                );
              })}
            </nav>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {activeTab === 'upload' && renderUploadTab()}
        {activeTab === 'preview' && renderPreviewTab()}
        {activeTab === 'submitted' && renderSubmittedTab()}
      </main>

      {toastMessage && (
        <div className={`fixed bottom-6 right-6 px-6 py-3 rounded-lg shadow-lg flex items-center gap-3 z-50 transition-all ${
          toastType === 'success' ? 'bg-green-500 text-white' : 'bg-red-500 text-white'
        }`}>
          {toastType === 'success' ? (
            <CheckCircle className="w-5 h-5" />
          ) : (
            <AlertCircle className="w-5 h-5" />
          )}
          {toastMessage}
        </div>
      )}

      {showTemplateModal && (
        <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
          <div className="bg-white rounded-xl p-6 w-full max-w-md">
            <div className="flex justify-between items-center mb-4">
              <h3 className="text-lg font-semibold text-gray-800">保存模板</h3>
              <button
                onClick={() => setShowTemplateModal(false)}
                className="text-gray-400 hover:text-gray-600"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <input
              type="text"
              placeholder="输入模板名称"
              value={newTemplateName}
              onChange={(e) => setNewTemplateName(e.target.value)}
              className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent mb-4"
            />
            <div className="flex gap-3">
              <button
                onClick={() => setShowTemplateModal(false)}
                className="flex-1 px-4 py-2 border border-gray-300 text-gray-700 rounded-lg hover:bg-gray-50"
              >
                取消
              </button>
              <button
                onClick={saveCurrentMappingAsTemplate}
                className="flex-1 px-4 py-2 bg-blue-500 text-white rounded-lg hover:bg-blue-600"
              >
                保存
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}