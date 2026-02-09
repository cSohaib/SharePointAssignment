# SharePoint Assignment

This repo contains the complete solution for the case study:

1. A C# console app that uses PnP Core SDK to create a SharePoint Online list and insert five items.
2. An Azure Function that receives a payload from the SPFx web part.
3. An SPFx web part that reads the third list item and sends it to the Azure Function.

The solution is designed to be completed using free tiers:
Microsoft 365 Developer Program, Azure Free Account, and VS Code or Visual Studio Community.

## Repository Structure

- `SharePointAssignment/`: C# console app (PnP Core SDK) and configuration in `SharePointAssignment/appsettings.json`
- `AzureFunction/`: HTTP-trigger Azure Function
- `spfx-web-part/`: SPFx web part that reads list data and calls the Azure Function
- `screenshots/`: `list.png`, `page.png`, `azure-function.png`

## Prerequisites

- Microsoft 365 Developer tenant (SharePoint Online enabled)
- Azure subscription (Free tier is enough)
- Node.js LTS + npm
- .NET SDK (for console app and Azure Function)
- Azure CLI and Azure Functions Core Tools (local function run/deploy)

## 1) Entra ID App Registration (Console App)

Create an App Registration in Entra ID for the console app.

1. Azure Portal -> Entra ID -> App registrations -> New registration
2. Accounts in this organizational directory only
3. Redirect URI: Public client (mobile & desktop)
4. Redirect URI value: `http://localhost`
5. Copy `ClientId` and `TenantId`
6. Manage -> API Permissions -> Add a permission -> Microsoft Graph -> Delegated
7. Add `Sites.FullControl.All`

Configuration is stored in:

- `SharePointAssignment/appsettings.json`

## 2) C# Console App (PnP Core SDK)

The console app:

1. Authenticates with the App Registration.
2. Creates a new SharePoint Online list.
3. Inserts five list items.

Run from `SharePointAssignment/`:

```bash
dotnet restore
dotnet run
```

## 3) Azure Function (HTTP Trigger)

Local creation (already done in this repo):

```bash
brew tap azure/functions
brew install azure-functions-core-tools@4
brew install azure-cli

func init . --worker-runtime dotnet-isolated
func new --name SayValue --template "HTTP trigger" --authlevel "anonymous"
```

Run locally from `AzureFunction/`:

```bash
func start
```

Deploy to Azure (example):

```bash
az login

RG="rg-say-value"
LOC="westeurope"
STORAGE="sayvaluestorage"
APP="say-value-func-$RANDOM"

az group create -n "$RG" -l "$LOC"
az storage account create -n "$STORAGE" -g "$RG" -l "$LOC" --sku Standard_LRS --min-tls-version TLS1_2
az functionapp create -g "$RG" -n "$APP" --storage-account "$STORAGE" --consumption-plan-location "$LOC" --runtime dotnet-isolated

func azure functionapp publish "$APP"
```

## 4) SPFx Web Part

Create/Run:

```bash
npm install -g yo @microsoft/generator-sharepoint

yo @microsoft/sharepoint

npm install
npm run start
```

Production build/package:

```bash
npx heft build --production
npx heft package-solution --production
```

Go -> https://<tenant>-admin.sharepoint.com/

More features -> Apps -> App Catalog -> Upload

Upload the `.sppkg` to the App Catalog and add the web part to a SharePoint page.

Important configuration is stored in:

- `spfx-web-part/src/webparts/thirdTask/ThirdTaskWebPart.manifest.json` (see the `properties` section)

## Screenshots

SharePoint list created by the console app:

![SharePoint list](screenshots/list.png)

SPFx web part on a SharePoint page:

![SPFx web part page](screenshots/page.png)

Azure Function in Azure Portal:

![Azure Function](screenshots/azure-function.png)

## Notes

SharePoint App Catalog warning observed during deployment:

Starting April 2, 2026, SharePoint add-ins will be retired for SharePoint in Microsoft 365 and users will no longer be able to use SharePoint add-ins. Installing SharePoint add-ins from the SharePoint Store will not be possible as of July 1, 2024.
