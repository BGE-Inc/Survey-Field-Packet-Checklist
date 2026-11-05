import React from 'react';
import { createRoot } from 'react-dom/client';
import { MsalProvider } from '@azure/msal-react';
import { msal } from './auth';
import App from './App';
import './styles.css';

async function start() {
  await msal.initialize();
  await msal.handleRedirectPromise();
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode><MsalProvider instance={msal}><App /></MsalProvider></React.StrictMode>
  );
}
start().catch(console.error);
