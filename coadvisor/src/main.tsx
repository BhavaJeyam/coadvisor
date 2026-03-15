import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import { PublicClientApplication, EventType } from '@azure/msal-browser'
import { msalConfig } from './config/authConfig'
import './index.css'
import App from './App.tsx'

const msalInstance = new PublicClientApplication(msalConfig);

msalInstance.initialize().then(() => {
  // Handle the popup/redirect response before doing anything else
  return msalInstance.handleRedirectPromise();
}).then(() => {
  // Set the first account as active if available
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    msalInstance.setActiveAccount(accounts[0]);
  }

  msalInstance.addEventCallback((event) => {
    if (event.eventType === EventType.LOGIN_SUCCESS && event.payload) {
      const payload = event.payload as { account: { homeAccountId: string } };
      const account = msalInstance.getAllAccounts().find(
        (a) => a.homeAccountId === payload.account.homeAccountId
      );
      if (account) msalInstance.setActiveAccount(account);
    }
  });

  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <App msalInstance={msalInstance} />
    </StrictMode>,
  );
}).catch((error) => {
  console.error('MSAL initialization failed:', error);
  createRoot(document.getElementById('root')!).render(
    <div style={{ padding: '2rem', color: 'red' }}>
      MSAL initialization failed. Check console for details.
    </div>,
  );
});
