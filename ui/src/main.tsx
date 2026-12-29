import React from 'react';
import { createRoot } from 'react-dom/client';
import './preflight.css';
import '@eigenpal/docx-editor-react/styles.css';
import './styles.css';
import App from './App';

createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
);
