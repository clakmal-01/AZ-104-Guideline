# entra-id.ps1
# AZ-104 Lab Series, Part 1b: onboarding as an automated task.
# Runs all four steps and pauses after each one so you can take
# a screenshot. Press Enter to move to the next step.

$ErrorActionPreference = 'Stop'   # stop at the first real error

$PauseBetweenSteps = $true        # $false = run straight through

function Wait-ForScreenshot {
    if ($PauseBetweenSteps) {
        Read-Host "`nTake your screenshot, then press Enter" |
            Out-Null
        Clear-Host
    } else {
        Write-Host ''
    }
}

# Load the modules this script needs (Az first, then Graph).
$modules = 'Az.Accounts', 'Az.Resources',
           'Microsoft.Graph.Users',
           'Microsoft.Graph.Groups',
           'Microsoft.Graph.Identity.SignIns'
foreach ($m in $modules) {
    if (-not (Get-Module -ListAvailable -Name $m)) {
        throw "Module $m is missing. Install it with: " +
              "Install-PSResource $m -Repository PSGallery " +
              '-Scope CurrentUser -TrustRepository'
    }
    Import-Module $m
}

Clear-Host
Write-Host '=== PRE-FLIGHT CHECKS ===' `
    -ForegroundColor Cyan

$TenantId   = '96a0f98b-1905-4e80-8407-8e85af026067'
$GuestEmail = 'chathural055@gmail.com'

$PSVersionTable.PSVersion

# Sign in only if not already signed in to this tenant.
# Personal Microsoft accounts get sent to the wrong tenant by
# the Windows sign-in box, so Azure uses the browser instead
# and Entra ID uses a device code.
$az = Get-AzContext
if (-not $az -or $az.Tenant.Id -ne $TenantId) {
    Update-AzConfig -EnableLoginByWam $false | Out-Null
    Connect-AzAccount -TenantId $TenantId | Out-Null
}

$mg = Get-MgContext
if (-not $mg -or $mg.TenantId -ne $TenantId) {
    Write-Host 'Entra ID sign-in: open microsoft.com/devicelogin' `
        -ForegroundColor Yellow
    Write-Host 'and enter the code shown below.' `
        -ForegroundColor Yellow
    $connect = @{
        TenantId                = $TenantId
        Scopes                  = 'User.ReadWrite.All',
                                  'Group.ReadWrite.All',
                                  'User.Invite.All'
        UseDeviceAuthentication = $true
        NoWelcome               = $true
    }
    Connect-MgGraph @connect
}

# The guest must be someone other than you.
if ($GuestEmail -eq (Get-MgContext).Account) {
    throw "$GuestEmail is your own sign-in account. " +
          'Use a different inbox for Olivia.'
}

Get-AzContext |
    Format-List Account, Subscription, Tenant
Get-MgContext |
    Format-List Account, TenantId, Scopes

# Wait-ForScreenshot

Write-Host '=== STEP 1: CREATE ETHAN ===' `
    -ForegroundColor Cyan

$me = Invoke-MgGraphRequest -Method GET `
    -Uri 'v1.0/me?$select=userPrincipalName'
$Domain   = ($me.userPrincipalName -split '@')[-1]
$EthanUpn = "ethan.anderson@$Domain"

$ethan = Get-MgUser `
    -Filter "userPrincipalName eq '$EthanUpn'"

$ethanCreated = $false
if (-not $ethan) {
    $guid = [guid]::NewGuid().ToString('N')
    $TempPassword = 'Az!' + $guid.Substring(0,12) + 'Q7'

    $newUser = @{
        DisplayName       = 'Ethan Anderson'
        UserPrincipalName = $EthanUpn
        MailNickname      = 'ethan.anderson'
        JobTitle          = 'Cloud Engineer'
        AccountEnabled    = $true
        PasswordProfile   = @{
            Password = $TempPassword
            ForceChangePasswordNextSignIn = $true
        }
    }
    $ethan = New-MgUser @newUser
    $ethanCreated = $true
}

$ethan |
    Format-List DisplayName, UserPrincipalName,
                JobTitle, Id

#Wait-ForScreenshot

Write-Host '=== STEP 2: INVITE OLIVIA ===' `
    -ForegroundColor Cyan

$olivia = Get-MgUser -Filter "mail eq '$GuestEmail'"

if (-not $olivia) {
    $invite = @{
        InvitedUserEmailAddress = $GuestEmail
        InvitedUserDisplayName  = 'Olivia Bennethe'
        InviteRedirectUrl       = 'https://myapps.microsoft.com'
        SendInvitationMessage   = $true
    }
    $result = New-MgInvitation @invite
    $olivia = Get-MgUser -UserId $result.InvitedUser.Id
}

Get-MgUser -UserId $olivia.Id `
    -Property DisplayName, Mail, UserType,
              ExternalUserState |
    Format-List DisplayName, Mail, UserType,
                ExternalUserState

#Wait-ForScreenshot

Write-Host '=== STEP 3: GROUP AND MEMBERS ===' `
    -ForegroundColor Cyan

$GroupName = 'Cloud Administrators'

$group = Get-MgGroup `
    -Filter "displayName eq '$GroupName'"

if (-not $group) {
    $newGroup = @{
        DisplayName     = $GroupName
        Description     = 'Access to pre-production'
        MailEnabled     = $false
        MailNickname    = 'CloudAdministrators'
        SecurityEnabled = $true
    }
    $group = New-MgGroup @newGroup
}

$members = (Get-MgGroupMember -GroupId $group.Id -All).Id
foreach ($person in $ethan, $olivia) {
    if ($members -notcontains $person.Id) {
        New-MgGroupMember -GroupId $group.Id `
            -DirectoryObjectId $person.Id
    }
}

Get-MgGroupMember -GroupId $group.Id -All |
    ForEach-Object {
        [pscustomobject]@{
            Name = $_.AdditionalProperties.displayName
            UPN  = $_.AdditionalProperties.userPrincipalName
        }
    } |
    Format-List Name, UPN

#Wait-ForScreenshot

Write-Host '=== STEP 4: CONTRIBUTOR ROLE ===' `
    -ForegroundColor Cyan

$rg = 'rg-preprod'

$exists = Get-AzResourceGroup -Name $rg `
    -ErrorAction SilentlyContinue
if (-not $exists) {
    New-AzResourceGroup -Name $rg `
        -Location 'southeastasia' | Out-Null
}

$role = @{
    ObjectId           = $group.Id
    RoleDefinitionName = 'Contributor'
    ResourceGroupName  = $rg
}

$already = Get-AzRoleAssignment @role `
    -ErrorAction SilentlyContinue
if (-not $already) {
    # A brand-new group can take a few seconds to reach Azure.
    for ($try = 1; $try -le 6; $try++) {
        try {
            New-AzRoleAssignment @role | Out-Null
            break
        } catch {
            if ($try -eq 6) { throw }
            Write-Host 'Waiting for the group to reach Azure...'
            Start-Sleep -Seconds 10
        }
    }
}

Get-AzRoleAssignment @role |
    Format-List DisplayName, RoleDefinitionName,
                ObjectType, Scope

#Wait-ForScreenshot

Write-Host '=== DONE ===' -ForegroundColor Green
if ($ethanCreated) {
    Write-Host "Ethan's temporary password: $TempPassword" `
        -ForegroundColor Yellow
    Write-Host "(Keep this out of your screenshots.)"
}