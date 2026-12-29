import React from 'react';
import ReactDOM from 'react-dom/client';
import type { OfficeHostType } from '@gemini-office/shared';
import { createHostAdapter, resolveHostType } from './hosts/registry';
import { App } from './ui/App';
import 'katex/dist/katex.min.css';
import './ui/index.css';

let root: ReactDOM.Root | null = null;
let mountedHost: OfficeHostType | null = null;
let mountSeq = 0;

function mountApp(host: OfficeHostType) {
  const rootEl = document.getElementById('root');
  if (!rootEl) return;
  if (mountedHost === host) return;
  mountedHost = host;
  const seq = ++mountSeq;
  if (!root) {
    root = ReactDOM.createRoot(rootEl);
  }
  void createHostAdapter(host).then((adapter) => {
    if (seq !== mountSeq || !root) return;
    root.render(
      <React.StrictMode>
        <App key={host} adapter={adapter} />
      </React.StrictMode>,
    );
  });
}

// Wait for Office.onReady when running inside Word / Excel / PowerPoint,
// with immediate mount when opened as Adobe Acrobat PDF companion sidebar (?host=pdf).
const explicitHostParam =
  typeof window !== 'undefined'
    ? new URLSearchParams(window.location.search).get('host')?.toLowerCase()
    : '';

if (explicitHostParam === 'pdf') {
  document.title = 'Gemini Office · PDF';
  mountApp('pdf');
} else if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
  const isOfficeTaskpane = /(?:[?&])_host_Info=/i.test(window.location.search);
  const fallbackDelayMs = isOfficeTaskpane ? 6000 : 2500;
  const fallbackTimer = window.setTimeout(() => {
    if (!mountedHost) {
      mountApp('browser');
    }
  }, fallbackDelayMs);

  Office.onReady((info) => {
    window.clearTimeout(fallbackTimer);
    const resolvedHost = resolveHostType(info?.host);
    // Even if the fallback temporarily mounted 'browser', upgrade to the real Office host
    // once Office.onReady resolves so host-specific tools and history filtering stay accurate.
    if (!mountedHost || (mountedHost === 'browser' && resolvedHost !== 'browser')) {
      mountApp(resolvedHost);
    }
  });
} else {
  mountApp('browser');
}
