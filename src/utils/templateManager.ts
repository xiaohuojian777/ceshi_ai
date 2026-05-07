import type { Template, ColumnMapping } from '@/types';

const STORAGE_KEY = 'excel_templates';

export function getTemplates(): Template[] {
  try {
    const data = localStorage.getItem(STORAGE_KEY);
    return data ? JSON.parse(data) : [];
  } catch {
    return [];
  }
}

export function saveTemplate(template: Template): void {
  const templates = getTemplates();
  const index = templates.findIndex(t => t.id === template.id);
  
  if (index >= 0) {
    templates[index] = template;
  } else {
    templates.push(template);
  }
  
  localStorage.setItem(STORAGE_KEY, JSON.stringify(templates));
}

export function deleteTemplate(id: string): void {
  const templates = getTemplates().filter(t => t.id !== id);
  localStorage.setItem(STORAGE_KEY, JSON.stringify(templates));
}

export function generateId(): string {
  return Date.now().toString(36) + Math.random().toString(36).substr(2);
}

export function findMatchingTemplate(headers: string[]): Template | null {
  const templates = getTemplates();
  
  for (const template of templates) {
    const mappedHeaders = template.columnMappings.map(m => m.excelColumn);
    const matchCount = headers.filter(h => mappedHeaders.includes(h)).length;
    
    if (matchCount / mappedHeaders.length >= 0.8) {
      return template;
    }
  }
  
  return null;
}

export function createTemplateFromMapping(name: string, mapping: Record<string, any>): Template {
  const columnMappings: ColumnMapping[] = [];
  
  for (const [excelColumn, systemField] of Object.entries(mapping)) {
    if (systemField) {
      columnMappings.push({
        id: generateId(),
        excelColumn,
        systemField: systemField as ColumnMapping['systemField'],
        createdAt: new Date()
      });
    }
  }
  
  return {
    id: generateId(),
    name,
    columnMappings,
    createdAt: new Date(),
    updatedAt: new Date()
  };
}