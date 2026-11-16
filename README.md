# Survey Field Packet Checklist

Custom React/TypeScript + ASP.NET Core migration of the BGE Power App.

## Branches
- `main`: production
- `dev`: integration
- `feature/*`: implementation

## BGE UI
The frontend uses `@bge-inc/ui@^0.4.0` from GitHub Packages. Authenticate npm securely; never commit tokens.

## Current milestone
Initial source structure, sample-data UI, and API safety scaffold. Live SharePoint writes are **disabled** pending verified list column schemas, person lookup mappings, Entra ID, and phase attachment handling.

Development lists:
- https://bge.sharepoint.com/sites/DEV/Lists/Survey%20Field%20Packet%20Checklist/AllItems.aspx
- https://bge.sharepoint.com/sites/DEV/Lists/Survey%20Field%20Packet%20Phases/AllItems.aspx

Run frontend: `cd web && npm install && npm run dev` (requires BGE package access).
The initial frontend runs against sample data and does not write to SharePoint.
