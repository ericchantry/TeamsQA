import React from 'react';
import ReactDOM from 'react-dom/client';
import './index.css';
import App from './App';
import { FluentProvider, webDarkTheme } from '@fluentui/react-components';

const root = ReactDOM.createRoot(
  document.getElementById('root') as HTMLElement
);

// We use webDarkTheme as requested
root.render(
  <FluentProvider theme={webDarkTheme} style={{ height: '100vh', backgroundColor: '#1f1f1f', overflowY: 'auto' }}>
    <App />
  </FluentProvider>
);
