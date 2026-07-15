# SharePoint Document Library POC

A React application for viewing, uploading, and deleting documents from a SharePoint document library using Microsoft Graph API and Azure AD authentication.

## Technology Stack

- **React 19** with TypeScript
- **Vite** - Build tool and development server
- **MSAL (Microsoft Authentication Library)** - Azure AD authentication
- **Microsoft Graph API** - SharePoint integration
- **Azure AD** - Identity and access management

## Prerequisites

Before you begin, ensure you have the following installed:

- **Node.js** (version 18 or higher)
- **npm** (comes with Node.js)
- An **Azure subscription** with permissions to create app registrations
- Access to a **SharePoint Online** site

## Azure App Registration Setup

### Step 1: Create an App Registration

1. Sign in to the [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** > **App registrations**
3. Click **+ New registration**
4. Configure the registration:
   - **Name**: `SharePoint Document Library POC` (or your preferred name)
   - **Supported account types**: Select the appropriate option (typically "Accounts in this organizational directory only")
   - **Redirect URI**: 
     - Platform: **Single-page application (SPA)**
     - URI: `http://localhost:52148`
5. Click **Register**

### Step 2: Note Your Application Details

After registration, you'll need two values from the **Overview** page:

- **Application (client) ID** - Example: `88ce6160-cd3c-4f9a-a238-cee56224e456`
- **Directory (tenant) ID** - Example: `1e3b86bc-c845-4986-bae5-a245cbc8b2a1`

### Step 3: Configure API Permissions

1. In your app registration, go to **API permissions**
2. Click **+ Add a permission**
3. Select **Microsoft Graph**
4. Choose **Delegated permissions**
5. Add the following permissions:
   - `Sites.Read.All` - Read items in all site collections
   - `Sites.ReadWrite.All` - Read and write items in all site collections
   - `Files.Read.All` - Read all files that user can access
   - `Files.ReadWrite.All` - Have full access to all files user can access

6. Click **Add permissions**
7. Click **Grant admin consent for [Your Organization]** (requires admin privileges)
   - If you don't have admin privileges, request an administrator to grant consent

### Step 4: Configure Authentication Settings

1. Go to **Authentication** in your app registration
2. Under **Single-page application**, verify `http://localhost:52148` is listed
3. Under **Implicit grant and hybrid flows**, ensure nothing is checked (not needed for SPA with MSAL 2.0+)
4. Under **Advanced settings**:
   - **Allow public client flows**: No
   - **Enable the following mobile and desktop flows**: No
5. Click **Save**

## Project Setup

### Step 1: Clone or Download the Repository

```bash
https://github.com/YOUR_USERNAME/sharepoint-document-library-poc
```

### Step 2: Install Dependencies

```bash
npm install
```

### Step 3: Configure Authentication

Update the `src/authConfig.ts` file with your Azure AD app registration details:

```typescript
export const msalConfig: Configuration = {
  auth: {
    clientId: 'YOUR_CLIENT_ID_HERE',           // Replace with your Application (client) ID
    authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID_HERE', // Replace with your Directory (tenant) ID
    redirectUri: 'http://localhost:52148',
    postLogoutRedirectUri: 'http://localhost:52148'
  },
  cache: {
    cacheLocation: 'localStorage'
  }
};
```

### Step 4: Configure SharePoint Site and Folder

Update the SharePoint site details in `src/components/SharePointDocumentList.tsx`:

Find the following variables in the `fetchDocuments`, `handleFileUpload`, and `handleDeleteSelected` functions:

```typescript
const siteId = 'YOUR_SITE_ID_HERE';
const driveId = 'YOUR_DRIVE_ID_HERE';
const folderPath = '/YOUR_FOLDER_PATH_HERE';  // e.g., '/Case-27513'
```

#### How to Find Your SharePoint Site ID and Drive ID:

1. **Using Graph Explorer** (https://developer.microsoft.com/graph/graph-explorer):

   ```
   # Get Site ID:
   GET https://graph.microsoft.com/v1.0/sites/{hostname}:/{site-path}
   Example: GET https://graph.microsoft.com/v1.0/sites/contoso.sharepoint.com:/sites/YourSite

   # Get Drive ID:
   GET https://graph.microsoft.com/v1.0/sites/{site-id}/drives
   ```

2. **Alternative Method** - Use the SharePoint site URL:
   - Navigate to your SharePoint site
   - Look at the URL structure
   - The site ID can be obtained through Graph API

## Running the Application

### Development Mode

Start the development server:

```bash
npm run dev
```

The application will be available at `http://localhost:52148`

### Build for Production

Create a production build:

```bash
npm run build
```

The build output will be in the `dist` folder.

### Preview Production Build

Preview the production build locally:

```bash
npm run preview
```

### Lint Code

Run the linter:

```bash
npm run lint
```

## Features

### 1. **Authentication**
- Sign in with Microsoft Account (Azure AD)
- Secure token-based authentication using MSAL
- Automatic token refresh

### 2. **View Documents**
- Display all files and folders in the configured SharePoint folder
- Show file metadata:
  - File type (icon)
  - File name (with link to SharePoint)
  - File size
  - Last modified date and user
  - Created date
- Refresh button to reload the document list

### 3. **Upload Files**
- Upload one or multiple files to SharePoint
- Files are uploaded to the configured folder path
- Automatic list refresh after upload
- Upload progress indication

### 4. **Delete Files**
- Select multiple files using checkboxes
- Delete selected files from SharePoint
- Select/deselect all files with header checkbox
- Confirmation prompt before deletion
- Automatic list refresh after deletion

## Application Structure

```
ICM-SP-POC/
├── src/
│   ├── components/
│   │   ├── SharePointDocumentList.tsx    # Main document list component
│   │   └── SharePointDocumentList.css    # Component styles
│   ├── App.tsx                           # Main app component
│   ├── App.css                           # App styles
│   ├── main.tsx                          # Application entry point
│   ├── authConfig.ts                     # MSAL configuration
│   └── index.css                         # Global styles
├── public/                               # Static assets
├── index.html                            # HTML template
├── package.json                          # Dependencies and scripts
├── tsconfig.json                         # TypeScript configuration
├── vite.config.ts                        # Vite configuration
└── README.md                             # This file
```

## Troubleshooting

### Authentication Issues

**Problem**: "AADSTS65001: The user or administrator has not consented to use the application"

**Solution**: Ensure admin consent is granted for the required API permissions in Azure AD.

---

**Problem**: Redirect loops or authentication not working

**Solution**: 
- Verify the redirect URI in Azure AD matches exactly: `http://localhost:52148`
- Check that the clientId and authority are correct in `authConfig.ts`
- Clear browser cache and localStorage

### API Permission Issues

**Problem**: "Access denied" or "Insufficient privileges"

**Solution**:
- Verify all required permissions are added and consented
- Ensure the user has access to the SharePoint site
- Check that the scopes in `SharePointDocumentList.tsx` match the granted permissions

### SharePoint Access Issues

**Problem**: "404 Not Found" or "Item not found"

**Solution**:
- Verify the siteId, driveId, and folderPath are correct
- Ensure the folder exists in SharePoint
- Check that the user has permissions to access the folder

### Upload/Delete Not Working

**Problem**: Upload or delete operations fail

**Solution**:
- Verify `Sites.ReadWrite.All` and `Files.ReadWrite.All` permissions are granted
- Check that the user has edit permissions on the SharePoint folder
- Review browser console for detailed error messages

## Security Considerations

1. **Never commit sensitive data**: The `authConfig.ts` file contains tenant and client IDs. While these are not secrets, consider using environment variables in production.

2. **Use HTTPS in production**: The redirect URI should use HTTPS for production deployments.

3. **Scope restrictions**: Only request the minimum required permissions for your use case.

4. **Token storage**: Tokens are stored in localStorage. For higher security requirements, consider using sessionStorage or secure HTTP-only cookies.

## Production Deployment Checklist

- [ ] Update redirect URIs in Azure AD to match production URLs
- [ ] Use HTTPS for all redirect URIs
- [ ] Update `authConfig.ts` with production values
- [ ] Configure environment variables for sensitive values
- [ ] Build the application: `npm run build`
- [ ] Deploy the `dist` folder to your web server
- [ ] Test authentication and all features in production environment
- [ ] Set up monitoring and error logging

## Additional Resources

- [Microsoft Graph API Documentation](https://docs.microsoft.com/graph/)
- [MSAL.js Documentation](https://github.com/AzureAD/microsoft-authentication-library-for-js)
- [SharePoint REST API](https://docs.microsoft.com/sharepoint/dev/sp-add-ins/get-to-know-the-sharepoint-rest-service)
- [Azure AD App Registration](https://docs.microsoft.com/azure/active-directory/develop/quickstart-register-app)
- [React Documentation](https://react.dev/)
- [Vite Documentation](https://vitejs.dev/)

## Support

For issues or questions:
1. Check the troubleshooting section above
2. Review the browser console for error messages
3. Check Azure AD sign-in logs for authentication issues
4. Review Microsoft Graph API error responses

## License

[Add your license information here]

---

**Version**: 0.1.0  
**Last Updated**: July 2026
