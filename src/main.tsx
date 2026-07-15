import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.tsx'
import { MsalProvider } from '@azure/msal-react'
import { PublicClientApplication } from '@azure/msal-browser'
import { msalConfig } from './authConfig'

const msalInstance = new PublicClientApplication(msalConfig);

// Initialize and handle redirects
msalInstance.initialize().then(() => {
    // Handle redirect promise
    msalInstance.handleRedirectPromise().then(tokenResponse => {
        if (tokenResponse) {
            console.log('Login successful', tokenResponse);
        }
    }).catch(err => {
        console.error('Redirect error:', err);
    });

    // Render app after MSAL is ready
    createRoot(document.getElementById('root')!).render(
        <StrictMode>
            <MsalProvider instance={msalInstance}>
                <App />
            </MsalProvider>
        </StrictMode>,
    );
});
