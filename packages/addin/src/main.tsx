import React from 'react';
import ReactDOM from 'react-dom/client';
import type { OfficeHostType } from '@gemini-office/shared';
import { createHostAdapter, resolveHostType } from './hosts/registry';
import { App } from './ui/App';
import './ui/index.css';

function mountApp(host: OfficeHostType) {
  const rootEl = document.getElementById('root');
  if (!rootEl) return;
  const adapter = createHostAdapter(host);
  ReactDOM.createRoot(rootEl).render(
    <React.StrictMode>
      <App adapter={adapter} />
    </React.StrictMode>,
  );
}

// Wait for Office.onReady when running inside Word / Excel / PowerPoint,
// with a clean fallback so standalone browser preview also renders immediately.
if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
  let mounted = false;
  const fallbackTimer = window.setTimeout(() => {
    if (!mounted) {
      mounted = true;
      mountApp('browser');
    }
  }, 2500);

  Office.onReady((info) => {
    if (mounted) return;
    mounted = true;
    window.clearTimeout(fallbackTimer);
    mountApp(resolveHostType(info?.host));
  });
} else {
  mountApp('browser');
}
