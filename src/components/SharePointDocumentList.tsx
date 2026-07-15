import { useState, useEffect } from 'react';
import { Client } from '@microsoft/microsoft-graph-client';
import { useMsal } from '@azure/msal-react';
import './SharePointDocumentList.css';

interface DriveItem {
    id: string;
    name: string;
    webUrl: string;
    size: number;
    createdDateTime: string;
    lastModifiedDateTime: string;
    folder?: { childCount: number };
    file?: {
        mimeType: string;
        hashes?: {
            quickXorHash?: string;
        };
    };
    createdBy?: {
        user?: {
            displayName: string;
            email: string;
        };
    };
    lastModifiedBy?: {
        user?: {
            displayName: string;
            email: string;
        };
    };
}

export const SharePointDocumentList = () => {
    const { instance, accounts } = useMsal();
    const [items, setItems] = useState<DriveItem[]>([]);
    const [loading, setLoading] = useState(false);
    const [error, setError] = useState<string>('');
    const [selectedItems, setSelectedItems] = useState<Set<string>>(new Set());
    const [uploading, setUploading] = useState(false);
    const [deleting, setDeleting] = useState(false);

    const getAccessToken = async () => {
        const request = {
            scopes: ['Sites.Read.All', 'Files.Read.All', 'Sites.ReadWrite.All', 'Files.ReadWrite.All'],
            account: accounts[0]
        };
        const response = await instance.acquireTokenSilent(request);
        return response.accessToken;
    };

    const formatFileSize = (bytes: number): string => {
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
    };

    const formatDate = (dateString: string): string => {
        const date = new Date(dateString);
        return date.toLocaleDateString() + ' ' + date.toLocaleTimeString();
    };

    const fetchDocuments = async () => {
        setLoading(true);
        setError('');
        try {
            const token = await getAccessToken();

            const client = Client.init({
                authProvider: (done) => done(null, token)
            });

            // TODO: Replace with your SharePoint site ID (get from Graph API or Graph Explorer)
            const siteId = 'YOUR_SITE_ID_HERE';
            // TODO: Replace with your SharePoint drive ID (get from Graph API or Graph Explorer)
            const driveId = 'YOUR_DRIVE_ID_HERE';
            // TODO: Replace with your SharePoint folder path (e.g., '/YourFolder' or '/Documents/YourSubfolder')
            const folderPath = '/YOUR_FOLDER_PATH_HERE';

            // Request additional metadata using $select
            const response = await client
                .api(`/sites/${siteId}/drives/${driveId}/root:${folderPath}:/children`)
                .select('id,name,webUrl,size,createdDateTime,lastModifiedDateTime,folder,file,createdBy,lastModifiedBy')
                .get();
            setItems(response.value);
        } catch (error: any) {
            console.error('Error fetching documents:', error);
            setError(error.message || 'Failed to fetch documents');
        } finally {
            setLoading(false);
        }
    };

    const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
        const files = event.target.files;
        if (!files || files.length === 0) return;

        setUploading(true);
        setError('');

        try {
            const token = await getAccessToken();
            const client = Client.init({
                authProvider: (done) => done(null, token)
            });

            // TODO: Replace with your SharePoint site ID
            const siteId = 'YOUR_SITE_ID_HERE';
            // TODO: Replace with your SharePoint drive ID
            const driveId = 'YOUR_DRIVE_ID_HERE';
            // TODO: Replace with your SharePoint folder path
            const folderPath = '/YOUR_FOLDER_PATH_HERE';

            // Upload each file
            for (const file of Array.from(files)) {
                await client
                    .api(`/sites/${siteId}/drives/${driveId}/root:${folderPath}/${file.name}:/content`)
                    .put(file);
            }

            // Refresh the list
            await fetchDocuments();
            // Reset file input
            event.target.value = '';
        } catch (error: any) {
            console.error('Error uploading files:', error);
            setError(error.message || 'Failed to upload files');
        } finally {
            setUploading(false);
        }
    };

    const handleDeleteSelected = async () => {
        if (selectedItems.size === 0) {
            alert('Please select at least one file to delete');
            return;
        }

        if (!confirm(`Are you sure you want to delete ${selectedItems.size} file(s)?`)) {
            return;
        }

        setDeleting(true);
        setError('');

        try {
            const token = await getAccessToken();
            const client = Client.init({
                authProvider: (done) => done(null, token)
            });

            // TODO: Replace with your SharePoint site ID
            const siteId = 'YOUR_SITE_ID_HERE';
            // TODO: Replace with your SharePoint drive ID
            const driveId = 'YOUR_DRIVE_ID_HERE';

            // Delete each selected item
            for (const itemId of Array.from(selectedItems)) {
                await client
                    .api(`/sites/${siteId}/drives/${driveId}/items/${itemId}`)
                    .delete();
            }

            // Clear selection and refresh
            setSelectedItems(new Set());
            await fetchDocuments();
        } catch (error: any) {
            console.error('Error deleting files:', error);
            setError(error.message || 'Failed to delete files');
        } finally {
            setDeleting(false);
        }
    };

    const toggleItemSelection = (itemId: string) => {
        const newSelection = new Set(selectedItems);
        if (newSelection.has(itemId)) {
            newSelection.delete(itemId);
        } else {
            newSelection.add(itemId);
        }
        setSelectedItems(newSelection);
    };

    const toggleSelectAll = () => {
        if (selectedItems.size === items.length) {
            setSelectedItems(new Set());
        } else {
            setSelectedItems(new Set(items.map(item => item.id)));
        }
    };

    useEffect(() => {
        if (accounts.length > 0) {
            fetchDocuments();
        }
    }, [accounts]);

    if (loading) return <div className="loading">Loading documents...</div>;
    if (error) return <div className="error">Error: {error}</div>;

    return (
        <div className="document-list">
            <h2>SharePoint Documents</h2>
            <div className="actions-bar">
                <button onClick={fetchDocuments} className="refresh-btn" disabled={loading || uploading || deleting}>
                    Refresh
                </button>
                <label className="upload-btn" style={{ opacity: uploading || deleting ? 0.5 : 1 }}>
                    {uploading ? 'Uploading...' : 'Upload Files'}
                    <input
                        type="file"
                        multiple
                        onChange={handleFileUpload}
                        disabled={uploading || deleting}
                        style={{ display: 'none' }}
                    />
                </label>
                <button
                    onClick={handleDeleteSelected}
                    className="delete-btn"
                    disabled={selectedItems.size === 0 || deleting || uploading}
                >
                    {deleting ? 'Deleting...' : `Delete Selected (${selectedItems.size})`}
                </button>
            </div>

            {items.length === 0 ? (
                <p>No documents found in this folder.</p>
            ) : (
                <div className="table-container">
                    <table className="documents-table">
                        <thead>
                            <tr>
                                <th>
                                    <input
                                        type="checkbox"
                                        checked={items.length > 0 && selectedItems.size === items.length}
                                        onChange={toggleSelectAll}
                                        disabled={uploading || deleting}
                                    />
                                </th>
                                <th>Type</th>
                                <th>Name</th>
                                <th>Size</th>
                                <th>Modified</th>
                                <th>Modified By</th>
                                <th>Created</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody>
                            {items.map((item) => (
                                <tr key={item.id}>
                                    <td className="checkbox-cell">
                                        <input
                                            type="checkbox"
                                            checked={selectedItems.has(item.id)}
                                            onChange={() => toggleItemSelection(item.id)}
                                            disabled={uploading || deleting}
                                        />
                                    </td>
                                    <td className="icon-cell">
                                        {item.folder ? '📁' : '📄'}
                                    </td>
                                    <td className="name-cell">
                                        <a href={item.webUrl} target="_blank" rel="noopener noreferrer">
                                            {item.name}
                                        </a>
                                    </td>
                                    <td>{item.folder ? '-' : formatFileSize(item.size)}</td>
                                    <td>{formatDate(item.lastModifiedDateTime)}</td>
                                    <td>{item.lastModifiedBy?.user?.displayName || 'Unknown'}</td>
                                    <td>{formatDate(item.createdDateTime)}</td>
                                    <td>
                                        <a href={item.webUrl} target="_blank" rel="noopener noreferrer" className="view-link">
                                            View
                                        </a>
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            )}
        </div>
    );
};