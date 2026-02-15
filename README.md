# Report Suspicious Email – Outlook Add-in

An Office Web Add-in for Outlook that adds a **"Report Suspicious Email"** ribbon button. One click forwards the currently open email as an attachment to the security team.

## Why Office Web Add-in?

This plugin uses the **Office Web Add-in** (Office.js) platform — Microsoft's strategic, future-proof add-in model. Here's how it compares to alternatives for Exchange on-premises:

| Approach | On-Prem | Future-Proof | Status |
|---|---|---|---|
| **Office Web Add-ins (this project)** | Exchange 2016+ | Yes | Actively developed |
| VSTO Add-ins | Classic Outlook only | No | Deprecated in VS 2026 |
| COM Add-ins | Classic Outlook only | No | Maintenance mode |
| Microsoft Graph | No | Cloud only | N/A for on-prem |

Key advantages:
- Works in both Classic Outlook and New Outlook
- Cross-platform (Windows, Mac, Web)
- Uses standard web technologies (HTML, CSS, JavaScript)
- EWS on Exchange on-prem has no announced deprecation

## Requirements

- **Exchange Server**: 2016 or later (on-premises)
- **Outlook**: 2016 or later (Windows/Mac), or Outlook on the web
- **Mailbox Requirement Set**: 1.5
- **Permission**: ReadWriteMailbox (required for EWS operations)
- **HTTPS**: The add-in files must be served over HTTPS
- **Node.js**: 16+ (for local development server)

## Project Structure

```
├── manifest.xml              # Office Add-in manifest (ribbon button, permissions)
├── package.json              # Dev dependencies and scripts
├── Dockerfile                # Container image for the HTTPS server
├── docker-compose.yml        # Docker Compose service definition
├── generate-icons.js         # Script to generate placeholder icons
├── src/
│   ├── config.js             # Security team email address (org-wide)
│   └── commands/
│       ├── commands.html     # Function command host page
│       └── commands.js       # Ribbon button handler (EWS forward logic)
├── certs/                    # TLS certificates (bind-mounted, not committed)
│   ├── cert.pem
│   └── key.pem
└── assets/
    ├── icon-16.png           # Ribbon button icons
    ├── icon-32.png
    ├── icon-64.png
    └── icon-80.png
```

## How It Works

1. User opens a suspicious email in Outlook
2. User clicks **"Report Suspicious Email"** on the ribbon
3. The add-in executes a three-step EWS operation via `makeEwsRequestAsync`:
   - **Step 1**: Creates a draft message addressed to the security team
   - **Step 2**: Attaches the original email as an `ItemAttachment` (.eml)
   - **Step 3**: Sends the draft and saves to Sent Items
4. A notification banner confirms: *"Suspicious email reported to the security team."*

The recipient address is configured centrally in `src/config.js` — the same for all users.

## Setup

### 1. Configure the Security Team Address

Edit `src/config.js` and set the security team email:

```javascript
var ForwardConfig = {
  FORWARD_TO_EMAIL: "security@yourcompany.com",
  SUBJECT_PREFIX: "[Suspicious] "
};
```

### 2. Update the Manifest URLs

In `manifest.xml`, replace all `https://localhost:3000` URLs with your production server URL:

```xml
<bt:Url id="functionFile" DefaultValue="https://your-server.com/src/commands/commands.html"/>
```

Also update `<IconUrl>`, `<HighResolutionIconUrl>`, `<AppDomains>`, and the `<bt:Image>` entries.

### 3. Generate a Unique Add-in ID

Replace the `<Id>` in `manifest.xml` with a new GUID for your organization:

```powershell
[guid]::NewGuid().ToString()
```

### 4. Replace Placeholder Icons

The generated icons are functional placeholders. Replace the files in `assets/` with your organization's branded icons at sizes 16x16, 32x32, 64x64, and 80x80 pixels (PNG format).

## Deployment with Docker

### 1. Place TLS Certificates

Copy your TLS certificate and private key into the `certs/` directory:

```bash
mkdir -p certs
cp /path/to/your/cert.pem certs/cert.pem
cp /path/to/your/key.pem  certs/key.pem
```

For local development you can generate a self-signed pair:

```bash
mkdir -p certs
openssl req -x509 -newkey rsa:2048 \
  -keyout certs/key.pem -out certs/cert.pem \
  -days 365 -nodes -subj '/CN=localhost'
```

### 2. Start the Server

```bash
docker compose up -d
```

The add-in will be served at `https://localhost:3000`. The `certs/` directory is bind-mounted read-only into the container — replace the files and restart to rotate certificates.

### 3. Stop the Server

```bash
docker compose down
```

## Development (without Docker)

### Local Development Server

```bash
# Install dev dependencies
npm install

# Generate self-signed certificates for HTTPS
npm run generate-certs

# Start the local HTTPS server
npm start
```

The add-in files will be served at `https://localhost:3000`.

### Sideloading for Testing

**Windows (Classic Outlook):**
1. Open Outlook
2. Go to **File > Manage Add-ins** (opens in browser)
3. Click **+ Add a custom add-in > Add from file**
4. Select `manifest.xml`

**Outlook on the Web:**
1. Go to **Settings (gear) > Manage Integrations > My add-ins**
2. Click **Add a custom add-in > Add from file**
3. Upload `manifest.xml`

## Production Deployment

### Exchange Admin Center (Centralized Deployment)

For organization-wide deployment on Exchange on-premises:

1. Open **Exchange Admin Center** (EAC)
2. Navigate to **Organization > Add-ins**
3. Click **+** > **Add from file**
4. Upload `manifest.xml`
5. Configure availability (all users, specific groups, or optional)

### Prerequisites for Production

- Host the add-in files on an internal HTTPS web server accessible to Outlook clients
- Ensure the Exchange server has EWS enabled
- The hosting server must have a valid SSL/TLS certificate
- Add the hosting domain to the Exchange trusted add-in domains if required

## Limitations

- **EWS size limit**: `makeEwsRequestAsync` has a 1-5 MB response limit depending on the Outlook version. Very large emails may fail to forward.
- **Mobile**: Outlook mobile apps do not support add-ins with on-premises Exchange accounts.
- **Offline**: The add-in requires network connectivity to the Exchange server.
- **New Outlook + On-Prem**: The New Outlook for Windows does not yet support on-premises Exchange accounts (as of early 2026). Classic Outlook is required for on-prem users.

## License

MIT
