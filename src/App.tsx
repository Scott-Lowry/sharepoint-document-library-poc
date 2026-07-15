import { useEffect } from 'react'
import './App.css'
import { SharePointDocumentList } from './components/SharePointDocumentList'
import { useMsal, useIsAuthenticated } from '@azure/msal-react'
import { loginRequest } from './authConfig'

function App() {
    const { instance } = useMsal();
    const isAuthenticated = useIsAuthenticated();

    useEffect(() => {
        // Handle redirect promise on page load
        instance.handleRedirectPromise().catch(e => {
            console.error('Redirect error:', e);
        });
    }, [instance]);

    const handleLogin = () => {
        instance.loginRedirect(loginRequest).catch(e => {
            console.error('Login error:', e);
        });
    };

    const handleLogout = () => {
        instance.logoutRedirect().catch(e => {
            console.error('Logout error:', e);
        });
    };

    return (
        <>
            <div className="App">
                <h1>SharePoint Document Library</h1>

                {!isAuthenticated ? (
                    <button onClick={handleLogin}>Sign In with Microsoft</button>
                ) : (
                    <>
                        <p>Welcome!</p>
                        <button onClick={handleLogout}>Sign Out</button>
                        <SharePointDocumentList />
                    </>
                )}
            </div>
        </>
    )
}

export default App
