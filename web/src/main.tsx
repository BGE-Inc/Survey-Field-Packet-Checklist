import React from 'react';
import { createRoot } from 'react-dom/client';
import { BgeProvider } from '@bge-inc/ui';
import App from './App';
import './styles.css';
createRoot(document.getElementById('root')!).render(<React.StrictMode><BgeProvider><App /></BgeProvider></React.StrictMode>);
