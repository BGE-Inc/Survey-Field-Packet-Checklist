# Survey Field Packet Checklist

React + TypeScript frontend and ASP.NET Core backend. This branch includes a **local functional preview** for user feedback. It does not connect to or modify SharePoint.

## Run the preview in VS Code

1. Install Node.js 20 or newer and Git.
2. Clone the repository, or run `git fetch origin` in an existing checkout.
3. Run `git switch feature/sharepoint-phase-reads` (or `git switch -c feature/sharepoint-phase-reads --track origin/feature/sharepoint-phase-reads` if the branch is not local).
4. In the VS Code terminal:

   ```powershell
   cd web
   npm install
   npm run dev
   ```
5. Open http://localhost:5173 in your browser.

No .NET backend, Azure configuration, Microsoft sign-in, or BGE package credentials are needed for the local preview. Use **New Field Packet**, filters, phases, survey types, and **Save Preview**. Data is saved in your browser's localStorage; **Reset Demo Data** restores the examples. This preview does not write to SharePoint or send approval notifications. For a production build run `npm run build` inside `web`.

## Future integration

The `api/` backend retains read-only Microsoft Graph endpoints for DEV SharePoint lists. It is not required for this preview. SharePoint writes and approvals remain disabled until field mapping and authorization are verified.

Development lists:
- https://bge.sharepoint.com/sites/DEV/Lists/Survey%20Field%20Packet%20Checklist/AllItems.aspx
- https://bge.sharepoint.com/sites/DEV/Lists/Survey%20Field%20Packet%20Phases/AllItems.aspx
