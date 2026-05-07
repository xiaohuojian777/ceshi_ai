import type { Order } from '@/types';
import { generateId } from './templateManager';

const STORAGE_KEY = 'orders';

export function getOrders(): Order[] {
  try {
    const data = localStorage.getItem(STORAGE_KEY);
    return data ? JSON.parse(data) : [];
  } catch {
    return [];
  }
}

export function saveOrders(orders: Order[]): void {
  const existingOrders = getOrders();
  
  for (const order of orders) {
    const index = existingOrders.findIndex(o => o.id === order.id);
    if (index >= 0) {
      existingOrders[index] = { ...order, updatedAt: new Date() };
    } else {
      existingOrders.push(order);
    }
  }
  
  localStorage.setItem(STORAGE_KEY, JSON.stringify(existingOrders));
}

export function createOrder(data: Partial<Order>): Order {
  const now = new Date();
  return {
    id: generateId(),
    externalCode: data.externalCode,
    senderName: data.senderName || '',
    senderPhone: data.senderPhone || '',
    senderAddress: data.senderAddress || '',
    receiverName: data.receiverName || '',
    receiverPhone: data.receiverPhone || '',
    receiverAddress: data.receiverAddress || '',
    weight: data.weight || 0,
    pieces: data.pieces || 1,
    temperature: data.temperature || '常温',
    remark: data.remark,
    status: 'pending',
    createdAt: now,
    updatedAt: now
  };
}

export function searchOrders(keyword: string): Order[] {
  const orders = getOrders();
  const lowerKeyword = keyword.toLowerCase();
  
  return orders.filter(order => 
    order.externalCode?.toLowerCase().includes(lowerKeyword) ||
    order.senderName.toLowerCase().includes(lowerKeyword) ||
    order.receiverName.toLowerCase().includes(lowerKeyword) ||
    order.receiverPhone.includes(keyword) ||
    new Date(order.createdAt).toLocaleString().includes(keyword)
  );
}