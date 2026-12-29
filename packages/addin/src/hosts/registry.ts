import type { OfficeHostType } from '@gemini-office/shared';
import type { HostAdapter } from '../core/hostAdapter';
import { BrowserPreviewAdapter } from './browserAdapter';

export function resolveHostType(officeHost?: Office.HostType | null): OfficeHostType {
  if (typeof window !== 'undefined') {
    const hostParam = new URLSearchParams(window.location.search).get('host')?.toLowerCase();
    if (hostParam === 'pdf') return 'pdf';
  }
  if (typeof Office !== 'undefined' && Office.HostType) {
    if (officeHost === Office.HostType.Word) return 'word';
    if (officeHost === Office.HostType.Excel) return 'excel';
    if (officeHost === Office.HostType.PowerPoint) return 'powerpoint';
  }
  return 'browser';
}

export type HostFactory = () => HostAdapter | Promise<HostAdapter>;

const hostFactories: Partial<Record<OfficeHostType, HostFactory>> = {
  browser: () => new BrowserPreviewAdapter(),
  word: async () => {
    const { WordHostAdapter } = await import('./word/wordAdapter');
    return new WordHostAdapter();
  },
  excel: async () => {
    const { ExcelHostAdapter } = await import('./excel/excelAdapter');
    return new ExcelHostAdapter();
  },
  powerpoint: async () => {
    const { PowerPointHostAdapter } = await import('./powerpoint/pptAdapter');
    return new PowerPointHostAdapter();
  },
  pdf: async () => {
    const { PdfHostAdapter } = await import('./pdf/pdfAdapter');
    return new PdfHostAdapter();
  },
};

export function registerHostAdapter(host: OfficeHostType, factory: HostFactory): void {
  hostFactories[host] = factory;
}

export async function createHostAdapter(host: OfficeHostType): Promise<HostAdapter> {
  const factory = hostFactories[host] || hostFactories.browser;
  return factory ? await factory() : new BrowserPreviewAdapter();
}
