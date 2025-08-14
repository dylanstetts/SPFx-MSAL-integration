# SharePoint Framework (SPFx) Custom Header Extension

This project is a SharePoint Framework (SPFx) Application Customizer extension that adds a custom header to modern SharePoint pages. It demonstrates:
- Microsoft Graph API integration with MSAL authentication
- CAE (Continuous Access Evaluation) handling
- React component-based UI (with Fluent UI)
- Modern TypeScript and separation of concerns

## Features

- Displays current user info, groups, and recent items
- Handles group details with a Fluent UI Panel
- Robust MSAL authentication and token caching
- Works with custom lists and configurable item/group counts

## Getting Started

### Prerequisites

- Node.js (v16+ recommended)
- [SPFx Yeoman generator](https://docs.microsoft.com/sharepoint/dev/spfx/toolchain/scaffolding-projects-using-yeoman-sharepoint-generator)
- Office 365 tenant with app registration for Graph API

### Setup

1. Clone this repo:
   ```sh
   git clone https://github.com/YOUR-ORG/YOUR-REPO.git
   cd YOUR-REPO
   ```

2. Install dependencies:
   ```sh
   npm install
   ```

3. Update configuration in `config/package-solution.json` and `src/extensions/customHeader/CustomHeaderApplicationCustomizer.manifest.json` as needed.

4. Build and run locally:
   ```sh
   gulp serve --nobrowser
   ```

5. Package and deploy to SharePoint:
   ```sh
   gulp bundle --ship
   gulp package-solution --ship
   ```

## Project Structure

- `src/components/` - React UI components
- `src/extensions/customHeader/` - Application Customizer logic
- `src/services/` - Graph API, MSAL, and CAE handling
- `src/types/` - Shared TypeScript types

## Configuration

- Set your list ID, max items, and max groups in the extension properties or manifest.
- Update Azure AD app registration and permissions as needed for Graph API.

## License

MIT

---

**Contributions welcome!**