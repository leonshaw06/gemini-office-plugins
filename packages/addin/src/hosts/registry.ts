import type { OfficeHostType } from '@gemini-office/shared';
import type { HostAdapter } from '../core/hostAdapter';
import { BrowserPreviewAdapter } from './browserAdapter';
import { WordHostAdapter } from './word/wordAdapter';
import { ExcelHostAdapter } from './excel/excelAdapter';
import { PowerPointHostAdapter } from './powerpoint/pptAdapter';

export function resolveHostType(officeHost?: Office.HostType | null): OfficeHostType {
  if (typeof Office !== 'undefined' && Office.HostType) {
    if (officeHost === Office.HostType.Word) return 'word';
    if (officeHost === Office.HostType.Excel) return 'excel';
    if (officeHost === Office.HostType.PowerPoint) return 'powerpoint';
  }
  return 'browser';
}

export type HostFactory = () => HostAdapter;

const hostFactories: Partial<Record<OfficeHostType, HostFactory>> = {
  browser: () => new BrowserPreviewAdapter(),
  word: () => new WordHostAdapter(),
  excel: () => new ExcelHostAdapter(),
  powerpoint: () => new PowerPointHostAdapter(),
};

export function registerHostAdapter(host: OfficeHostType, factory: HostFactory): void {
  hostFactories[host] = factory;
}

export function createHostAdapter(host: OfficeHostType): HostAdapter {
  const factory = hostFactories[host] || hostFactories.browser;
  return factory ? factory() : new BrowserPreviewAdapter();
}
