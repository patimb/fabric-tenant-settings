# Regenerate the Microsoft Fabric tenant settings inventory

`regenerate_inventory.py` creates a local Excel workbook with the category, display name, and public description of each setting returned by Fabric Admin.

**Requires only the Python standard library and Azure CLI. No intermediate server or LLM.**

## Security & Privacy

- Your credentials stay within your local Azure CLI environment. Microsoft Entra ID handles authentication directly.
- The script requires no third-party app registration, client secret, or external backend.
- The script holds the Fabric access token in process memory and sends it only to the official Microsoft Fabric API at `api.fabric.microsoft.com`.
- Every Fabric API request is a read-only `GET`.
- The exported workbook excludes tenant identifiers, security groups, and setting activation states.
- The script sends no telemetry, uses no LLM, and requires only the Python standard library.

Azure CLI manages its own authentication cache according to Microsoft's security policies. The script disables Azure CLI command-file logging when it requests the Fabric access token.

## Requirements and permissions

- Python 3.10 or later and a current Azure CLI on `PATH`.
- HTTPS access to Microsoft Entra sign-in, `api.fabric.microsoft.com`, and `learn.microsoft.com`.
- A Microsoft Entra user with the **Fabric Administrator** role in the target tenant. The [Fabric Admin API reference](https://learn.microsoft.com/en-us/rest/api/fabric/admin/tenants/list-tenant-settings) documents `Tenant.Read.All` and `Tenant.ReadWrite.All` as accepted delegated scopes. The export only needs read access.

The script uses the existing Azure CLI session and obtains a Fabric access token with `az account get-access-token --resource https://api.fabric.microsoft.com`. This exact flow returned HTTP 200 in the live test on December 3, 2026, using the existing user session. Token issuance and API authorization depend on the tenant's permissions and sign-in policies. The tested run required no new Entra app registration, client secret, or certificate.

## Run locally

From this directory, sign in if an authorized Azure CLI session is unavailable, then run the export.

```powershell
az login --allow-no-subscriptions
python regenerate_inventory.py
```

In a multi-tenant setup, sign in with `az login --tenant <tenant-id> --allow-no-subscriptions` and pass `--tenant <tenant-id>` to the script. The default output is `Fabric-Tenant-Settings-Regenerated.xlsx` in the current directory. Use a new path with `--output <path.xlsx>` for another run. Existing files are protected from overwrite. To compare against your own previous export, add `--compare <previous.xlsx>`.

For a disposable Windows CLI session, use a temporary PowerShell session with an isolated profile and the Windows broker disabled for that process. Replace `<tenant-id>` with your tenant GUID before running this example.

```powershell
$fabricCliProfile = Join-Path ([System.IO.Path]::GetTempPath()) ('fabric-az-' + [guid]::NewGuid())
New-Item -ItemType Directory -Path $fabricCliProfile | Out-Null
$previousFabricCliConfig = $env:AZURE_CONFIG_DIR
$previousFabricCliBroker = $env:AZURE_CORE_ENABLE_BROKER_ON_WINDOWS
try {
    $env:AZURE_CONFIG_DIR = $fabricCliProfile
    $env:AZURE_CORE_ENABLE_BROKER_ON_WINDOWS = 'false'
    az login --tenant '<tenant-id>' --allow-no-subscriptions
    if ($LASTEXITCODE -ne 0) { throw 'Azure CLI sign-in failed.' }
    python regenerate_inventory.py --tenant '<tenant-id>'
    if ($LASTEXITCODE -ne 0) { throw 'Inventory export failed.' }
} finally {
    $env:AZURE_CONFIG_DIR = $previousFabricCliConfig
    $env:AZURE_CORE_ENABLE_BROKER_ON_WINDOWS = $previousFabricCliBroker
    Remove-Item -LiteralPath $fabricCliProfile -Recurse -Force
}
```

## Sources and export boundaries

- [Fabric Admin tenant settings API](https://learn.microsoft.com/en-us/rest/api/fabric/admin/tenants/list-tenant-settings). The script uses GET and follows continuation tokens. It exports only the category and display title from each response item. Enabled states, security groups, tenant IDs, settings overrides, and credentials are excluded.
- [Microsoft Learn tenant settings index](https://learn.microsoft.com/en-us/fabric/admin/tenant-settings-index). The script retrieves the English index without a token and matches its descriptions by title. The workbook marks missing or ambiguous matches explicitly.

## Validation and limitations

- Counts and descriptions may change as Microsoft updates the API and documentation. The comparison reports differences and leaves both workbooks in place. It compares catalog content and ignores workbook styling.
- HTTP 401 or 403 requires checking the active tenant, administrator role, delegated permissions, and tenant sign-in policy. HTTP 429 reports the retry interval when the API supplies one. The script does not retry automatically.

## License and permitted use

The Python generator is available under the [MIT License](LICENSE). Microsoft documentation remains subject to its own terms. The public Fabric documentation source is licensed under [CC BY 4.0](https://github.com/MicrosoftDocs/fabric-docs/blob/main/LICENSE).

Use the generator with an authorized account and comply with the [Microsoft APIs Terms of Use](https://learn.microsoft.com/en-us/legal/microsoft-apis/terms-of-use). Keep exports local and do not redistribute API-derived data without Microsoft's authorization. The MIT license for the generator does not grant redistribution rights for exported content.
