import React from 'react';
import { createRoot } from 'react-dom/client';
import '@fontsource/dm-sans/400.css';
import '@fontsource/dm-sans/500.css';
import '@fontsource/dm-sans/600.css';
import '@fontsource/dm-sans/700.css';
import { initializeTheme } from './theme';

initializeTheme();
const root = createRoot(document.getElementById('root')!);
const excel = new URLSearchParams(location.search).get('host') === 'excel';
const demo = /^\/demo\/?$/.test(location.pathname);

async function renderPage() {
  if (excel || demo) {
    const { App } = await import('./App');
    document.title = excel ? 'Gemini for Excel' : 'Sample workbook · Gemini for Excel';
    root.render(<React.StrictMode><App /></React.StrictMode>);
  } else {
    const { LandingPage } = await import('./landing/LandingPage');
    root.render(<React.StrictMode><LandingPage /></React.StrictMode>);
  }
}

void renderPage();
