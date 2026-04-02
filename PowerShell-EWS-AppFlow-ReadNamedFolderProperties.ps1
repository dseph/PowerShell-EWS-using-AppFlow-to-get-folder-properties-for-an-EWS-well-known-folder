# PowerShell-EWS-AppFlow-ReadNamedFolderProperties.ps1

<#
.SYNOPSIS
  Uses EWS SOAP + OAuth client-credentials to return folder properties for the distinguished folder "recoverableitemsroot" in a target mailbox. 
  You can change the $NamedFolder variable to target other distinguished folders as needed.

.NOTES
  - Token scope for EWS app-only is typically: https://outlook.office365.com/.default
  - EWS endpoint: https://outlook.office365.com/EWS/Exchange.asmx
  - Keep X-AnchorMailbox aligned with the impersonated SMTP address.
  - Distinguished folder names: https://learn.microsoft.com/en-us/exchange/client-developer/exchange-web-services/ews-distinguished-folders
  - This sample returns the raw EWS response content. You can parse the XML to extract specific properties as needed.
  - For information on setting-up oAuth permissions for EWS in Azure AD, see:https://learn.microsoft.com/en-us/exchange/client-developer/exchange-web-services/how-to-authenticate-an-ews-application-by-using-oauth
  - Please note that .com endpoints may need to be chanted to .us, .de, .cn, etc. for sovereign clouds.
#>

# ==================================================
# 1) CONFIG for Authentication (fill these in)
# ==================================================
# You can specify the credentials directly in code here and comment out the injection line below for 
# PowerShell-EWS-AppFlow-ReadNamedFolderProperties_Credentials.ps1 or uncomment and set the three values below.
# This allows you to directly set the values here OR use the crentials from the seperate file. 
# Sometimes it helps to not show others your credentials while showing others your main code.
#$TenantId     = "YOUR_TENANT_ID"                # TODO - set if not using the injected credentials file
#$ClientId     = "YOUR_CLIENT_ID"                # TODO - set if not using the injected credentials file
#$ClientSecret = "YOUR_CLIENT_SECRET"            # TODO - set if not using the injected credentials file
. "$PSScriptRoot\PowerShell-EWS-AppFlow-ReadNamedFolderProperties_Credentials.ps1" 

# ============================================================
# 2) CONFIG for to point to the target mailbox + EWS endpoint
# ============================================================
$MailboxSmtpAddress = "user@contoso.com"   # TODO - set the target mailbox SMTP address
$EwsUrl = "https://outlook.office365.com/EWS/Exchange.asmx" # default EWS endpoint for O365 - change if needed for sovereign clouds or on-prem
$NamedFolder = "recoverableitemsroot" # TODO - set the distinguished folder name you want to target (e.g., "inbox", "calendar", "recoverableitemsroot", etc.)

# ============================================================================
# 3) Get the token, call EWS, and display the raw response content
# ============================================================================

# ---- TLS (common in older PowerShell hosts) ----
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

function Get-EwsAppOnlyToken {
  param(
    [Parameter(Mandatory=$true)][string]$TenantId,
    [Parameter(Mandatory=$true)][string]$ClientId,
    [Parameter(Mandatory=$true)][string]$ClientSecret
  )

  # Token endpoint (v2)
  $tokenUri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"

  # For EWS app-only, use the Outlook resource scope:
  # https://outlook.office365.com/.default
  $body = @{
    client_id     = $ClientId
    client_secret = $ClientSecret
    grant_type    = "client_credentials"
    scope         = "https://outlook.office365.com/.default"
  }

  $tokenResponse = Invoke-RestMethod -Method Post -Uri $tokenUri -ContentType "application/x-www-form-urlencoded" -Body $body
  return $tokenResponse.access_token
}

 
function Invoke-EwsGetNamedFolderProperties {
  param(
    [Parameter(Mandatory=$true)][string]$EwsUrl,
    [Parameter(Mandatory=$true)][string]$AccessToken,
    [Parameter(Mandatory=$true)][string]$MailboxSmtpAddress,
    [Parameter(Mandatory=$true)][string]$NamedFolder
  )

  # SOAP for GetFolder(recoverableitemsroot)
  # BaseShape = AllProperties to return the full folder property bag EWS exposes.
  $soap = @"
<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"
  xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"
  xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/">
  <soap:Header>
    <t:RequestServerVersion Version="Exchange2016" />
    <t:ExchangeImpersonation>
      <t:ConnectingSID>
        <t:SmtpAddress>$MailboxSmtpAddress</t:SmtpAddress>
      </t:ConnectingSID>
    </t:ExchangeImpersonation>
  </soap:Header>
  <soap:Body>
    <m:GetFolder>
      <m:FolderShape>
        <t:BaseShape>AllProperties</t:BaseShape>
      </m:FolderShape>
      <m:FolderIds>
        <t:DistinguishedFolderId Id="$NamedFolder">
          <t:Mailbox>
            <t:EmailAddress>$MailboxSmtpAddress</t:EmailAddress>
          </t:Mailbox>
        </t:DistinguishedFolderId>
      </m:FolderIds>
    </m:GetFolder>
  </soap:Body>
</soap:Envelope>
"@

  # Headers:
  # - Authorization: Bearer <token>
  # - X-AnchorMailbox: MUST align with the mailbox being targeted (best practice for EXO routing).
  # - SOAPAction: GetFolder (some HTTP stacks require it)
  $headers = @{
    "Authorization" = "Bearer $AccessToken"
    "Accept"        = "text/xml"
    "X-AnchorMailbox" = $MailboxSmtpAddress
    "SOAPAction"    = "http://schemas.microsoft.com/exchange/services/2006/messages/GetFolder"
  }

  $resp = Invoke-WebRequest -Method Post -Uri $EwsUrl -Headers $headers -ContentType "text/xml; charset=utf-8" -Body $soap
  return $resp 

}
 
# ======================================
# ---------------- MAIN ----------------
# ======================================
write-host "Running..." -ForegroundColor Green
write-host "----------------------------------------" -ForegroundColor Yellow
write-host "Getting the auth token..." -ForegroundColor Yellow
$token = Get-EwsAppOnlyToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
# Note: If you uncomment the line below then it will show the token. If you copy it into https://jwt.ms/ you can see the decoded token claims which is useful for troubleshooting.
#$token
# If Application permissions were granted then you should see "full_access_as_app", if you see "access_as_user" then it means Delegated permissions were granted 
# which won't work with this sample and you'll need to update the permissions in Azure AD and get admin consent for the app. Keep in mind that an Admin consent is required for Application permissions afer
# the permisisons were added via the manifest modifications in Azure.  
# For information on setting-up oAuth permissions for EWS in Azure AD, see:https://learn.microsoft.com/en-us/exchange/client-developer/exchange-web-services/how-to-authenticate-an-ews-application-by-using-oauth
write-host "----------------------------------------" -ForegroundColor Yellow
write-host "Calling EWS to get the folder properties..." -ForegroundColor Yellow
$ewsResponse = Invoke-EwsGetNamedFolderProperties -EwsUrl $EwsUrl -AccessToken $token -MailboxSmtpAddress $MailboxSmtpAddress -NamedFolder $NamedFolder
write-host "----------------------------------------" -ForegroundColor Yellow
write-host "Raw EWS response content:" -ForegroundColor Yellow
$ewsResponse.RawContent
write-host "Finished" -ForegroundColor Green
 
