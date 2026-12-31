<#
.SYNOPSIS
    Diagnostic croisé AD on-premises / Entra ID / Intune pour un device qui se désactive
    spontanément après réactivation manuelle dans Entra ID.

.DESCRIPTION
    Ce script interroge dans l'ordre :
      1. L'objet ordinateur dans Active Directory on-prem (Enabled, OU, dernière synchro)
      2. L'objet device dans Entra ID (AccountEnabled, TrustType, DirSyncEnabled, dates)
      3. Le statut de conformité et le dernier check-in dans Intune (si le device y est géré)
      4. Détection de doublons (plusieurs objets device Entra ID pour le même nom de machine)

    Il croise ensuite ces informations pour indiquer la cause la plus probable de la
    désactivation en boucle :
      - Objet AD on-prem désactivé -> AAD Connect réécrase la réactivation à chaque sync
      - Device non conforme Intune -> policy de conformité qui redésactive
      - Doublon d'objet device -> conflit entre ancien et nouvel enregistrement
      - Device obsolète -> nettoyage automatique Entra ID (stale device cleanup)

.PARAMETER ComputerName
    Nom NetBIOS ou hostname du poste à diagnostiquer (ex: PC-AMBOISE01)

.PARAMETER UserPrincipalName
    UPN de l'utilisateur concerné, utilisé si ComputerName n'est pas connu
    (le script tentera de retrouver le/les devices possédés/enregistrés par cet utilisateur)

.EXAMPLE
    .\Diagnose-DeviceDisabledLoop.ps1 -ComputerName "PC-AMBOISE01"

.EXAMPLE
    .\Diagnose-DeviceDisabledLoop.ps1 -UserPrincipalName "amboise@domitys.fr"

.NOTES
    Prérequis :
      - Module ActiveDirectory (RSAT) pour la partie on-prem
      - Module Microsoft.Graph (Install-Module Microsoft.Graph -Scope CurrentUser)
      - Scopes Graph : Device.Read.All, User.Read.All, DeviceManagementManagedDevices.Read.All
      - Droits de lecture sur l'OU des ordinateurs côté AD
#>

[CmdletBinding()]
param(
    [Parameter(ParameterSetName = 'ByComputer')]
    [string]$ComputerName,

    [Parameter(ParameterSetName = 'ByUser')]
    [string]$UserPrincipalName
)

$ErrorActionPreference = 'Stop'

function Write-Section {
    param([string]$Title)
    Write-Host ""
    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host " $Title" -ForegroundColor Cyan
    Write-Host ("=" * 80) -ForegroundColor Cyan
}

function Write-Finding {
    param(
        [string]$Text,
        [ValidateSet('OK','WARN','CAUSE')]
        [string]$Level = 'OK'
    )
    switch ($Level) {
        'OK'    { Write-Host "  [OK]    $Text" -ForegroundColor Green }
        'WARN'  { Write-Host "  [ATTN]  $Text" -ForegroundColor Yellow }
        'CAUSE' { Write-Host "  [CAUSE PROBABLE] $Text" -ForegroundColor Red }
    }
}

$findings = New-Object System.Collections.Generic.List[string]

# ---------------------------------------------------------------------------
# 0. Connexions
# ---------------------------------------------------------------------------
Write-Section "Connexion aux services"

$hasAD = $null -ne (Get-Module -ListAvailable -Name ActiveDirectory)
if ($hasAD) {
    Import-Module ActiveDirectory -ErrorAction SilentlyContinue
    Write-Host "  Module ActiveDirectory : disponible" -ForegroundColor Green
} else {
    Write-Host "  Module ActiveDirectory : ABSENT - la partie on-prem sera ignorée" -ForegroundColor Yellow
}

try {
    $ctx = Get-MgContext
    if (-not $ctx) {
        Connect-MgGraph -Scopes "Device.Read.All","User.Read.All","DeviceManagementManagedDevices.Read.All" | Out-Null
    }
    Write-Host "  Connexion Microsoft Graph : OK" -ForegroundColor Green
} catch {
    Write-Host "  Connexion Microsoft Graph : ECHEC - $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# ---------------------------------------------------------------------------
# 1. Résolution du/des device(s) cible(s)
# ---------------------------------------------------------------------------
Write-Section "Résolution du device cible"

$targetDeviceNames = @()

if ($ComputerName) {
    $targetDeviceNames += $ComputerName
}
elseif ($UserPrincipalName) {
    $user = Get-MgUser -Filter "userPrincipalName eq '$UserPrincipalName'" -Property Id,DisplayName,UserPrincipalName -ErrorAction SilentlyContinue
    if (-not $user) {
        Write-Host "  Utilisateur introuvable : $UserPrincipalName" -ForegroundColor Red
        exit 1
    }
    Write-Host "  Utilisateur trouvé : $($user.DisplayName) ($($user.UserPrincipalName))"

    $owned = Get-MgUserOwnedDevice -UserId $user.Id -ErrorAction SilentlyContinue
    $registered = Get-MgUserRegisteredDevice -UserId $user.Id -ErrorAction SilentlyContinue

    $allRefs = @($owned) + @($registered) | Where-Object { $_ } | Sort-Object Id -Unique
    foreach ($ref in $allRefs) {
        $d = Get-MgDevice -DeviceId $ref.Id -ErrorAction SilentlyContinue
        if ($d) { $targetDeviceNames += $d.DisplayName }
    }
    $targetDeviceNames = $targetDeviceNames | Sort-Object -Unique

    if (-not $targetDeviceNames) {
        Write-Host "  Aucun device possédé/enregistré trouvé pour cet utilisateur." -ForegroundColor Yellow
        exit 0
    }
    Write-Host "  Device(s) associé(s) : $($targetDeviceNames -join ', ')"
}
else {
    Write-Host "  Merci de fournir -ComputerName ou -UserPrincipalName" -ForegroundColor Red
    exit 1
}

# ---------------------------------------------------------------------------
# Boucle de diagnostic par device
# ---------------------------------------------------------------------------
foreach ($devName in $targetDeviceNames) {

    Write-Section "DIAGNOSTIC : $devName"
    $causeCount = 0

    # -----------------------------------------------------------------
    # 2. Côté AD on-prem
    # -----------------------------------------------------------------
    Write-Host ""
    Write-Host "--- Active Directory on-prem ---" -ForegroundColor Magenta

    $adComputer = $null
    if ($hasAD) {
        try {
            $adComputer = Get-ADComputer -Identity $devName -Properties Enabled,DistinguishedName,whenChanged,PasswordLastSet -ErrorAction Stop
        } catch {
            Write-Finding "Objet ordinateur '$devName' introuvable dans AD on-prem (pas Hybrid Join, ou nom différent)." -Level WARN
        }
    } else {
        Write-Finding "Vérification AD ignorée (module ActiveDirectory absent sur ce poste)." -Level WARN
    }

    if ($adComputer) {
        Write-Host "  Nom              : $($adComputer.Name)"
        Write-Host "  DN               : $($adComputer.DistinguishedName)"
        Write-Host "  Enabled          : $($adComputer.Enabled)"
        Write-Host "  Dernière modif   : $($adComputer.whenChanged)"
        Write-Host "  PasswordLastSet  : $($adComputer.PasswordLastSet)"

        if ($adComputer.Enabled -eq $false) {
            Write-Finding "L'objet ordinateur est DESACTIVE côté AD on-prem. Azure AD Connect va réécraser toute réactivation faite côté Entra ID à chaque cycle de synchro." -Level CAUSE
            $causeCount++
        } else {
            Write-Finding "Objet AD on-prem actif, ce n'est probablement pas la source du problème." -Level OK
        }
    }

    # -----------------------------------------------------------------
    # 3. Côté Entra ID
    # -----------------------------------------------------------------
    Write-Host ""
    Write-Host "--- Entra ID ---" -ForegroundColor Magenta

    $entraDevices = Get-MgDevice -Filter "displayName eq '$devName'" -All -ErrorAction SilentlyContinue

    if (-not $entraDevices -or $entraDevices.Count -eq 0) {
        Write-Finding "Aucun objet device trouvé dans Entra ID pour '$devName'." -Level WARN
        continue
    }

    if ($entraDevices.Count -gt 1) {
        Write-Finding "$($entraDevices.Count) objets device trouvés pour le même nom '$devName' -> DOUBLON probable. Un ancien objet obsolète peut entrer en conflit avec le nouveau à chaque ré-enregistrement." -Level CAUSE
        $causeCount++
    }

    foreach ($d in $entraDevices) {
        Write-Host ""
        Write-Host "  DeviceId (objectId)         : $($d.Id)"
        Write-Host "  DeviceId (physique)         : $($d.DeviceId)"
        Write-Host "  AccountEnabled              : $($d.AccountEnabled)"
        Write-Host "  TrustType                   : $($d.TrustType)"
        Write-Host "  OperatingSystem              : $($d.OperatingSystem) $($d.OperatingSystemVersion)"
        Write-Host "  ApproximateLastSignInDateTime: $($d.ApproximateLastSignInDateTime)"
        Write-Host "  RegistrationDateTime         : $($d.RegistrationDateTime)"

        $onPremSync = $d.AdditionalProperties['onPremisesSyncEnabled']
        Write-Host "  OnPremisesSyncEnabled        : $onPremSync"

        if ($onPremSync -eq $true) {
            Write-Finding "Ce device est synchronisé depuis AD on-prem (onPremisesSyncEnabled=true). Son état AccountEnabled est piloté par l'objet AD local, pas par le portail Entra ID directement." -Level WARN
        }

        if ($d.ApproximateLastSignInDateTime) {
            $daysSinceSignIn = (Get-Date) - $d.ApproximateLastSignInDateTime
            if ($daysSinceSignIn.TotalDays -gt 90) {
                Write-Finding "Dernier sign-in il y a $([int]$daysSinceSignIn.TotalDays) jours (>90j). Peut déclencher le nettoyage automatique des devices obsolètes ('stale device cleanup') d'Entra ID." -Level CAUSE
                $causeCount++
            }
        } else {
            Write-Finding "Aucune date de dernier sign-in enregistrée. Le device n'a jamais complété d'authentification valide -> boucle possible entre désactivation et tentative d'obtention de PRT." -Level WARN
        }
    }

    # -----------------------------------------------------------------
    # 4. Côté Intune (si géré)
    # -----------------------------------------------------------------
    Write-Host ""
    Write-Host "--- Intune / Conformité ---" -ForegroundColor Magenta

    try {
        $managedDevices = Get-MgDeviceManagementManagedDevice -Filter "deviceName eq '$devName'" -ErrorAction Stop
    } catch {
        $managedDevices = $null
        Write-Finding "Impossible d'interroger Intune (scope DeviceManagementManagedDevices.Read.All manquant ou device non géré)." -Level WARN
    }

    if ($managedDevices) {
        foreach ($md in $managedDevices) {
            Write-Host "  ComplianceState        : $($md.ComplianceState)"
            Write-Host "  LastSyncDateTime        : $($md.LastSyncDateTime)"
            Write-Host "  ManagementState         : $($md.ManagementState)"

            if ($md.ComplianceState -ne 'compliant') {
                Write-Finding "Device NON CONFORME dans Intune (état: $($md.ComplianceState)). Une policy de conformité liée à Conditional Access peut redésactiver l'objet device en Entra ID à chaque évaluation." -Level CAUSE
                $causeCount++
            }
            if ($md.LastSyncDateTime -and ((Get-Date) - $md.LastSyncDateTime).TotalDays -gt 7) {
                Write-Finding "Dernier check-in Intune il y a plus de 7 jours -> agent MDM potentiellement en échec sur ce poste." -Level WARN
            }
        }
    } else {
        Write-Host "  Pas de correspondance dans Intune (device non géré ou nom différent)." -ForegroundColor Gray
    }

    # -----------------------------------------------------------------
    # 5. Synthèse
    # -----------------------------------------------------------------
    Write-Host ""
    Write-Host "--- Synthèse pour $devName ---" -ForegroundColor Cyan
    if ($causeCount -eq 0) {
        Write-Host "  Aucune cause évidente détectée automatiquement. Vérifier manuellement :" -ForegroundColor Yellow
        Write-Host "    - Paramètres de nettoyage des devices obsolètes (Entra ID > Identité > Appareils > Paramètres des appareils)"
        Write-Host "    - Logs d'audit Entra ID sur l'objet device (Identité > Appareils > Audit logs, filtrer sur le DeviceId)"
    } else {
        Write-Host "  $causeCount cause(s) probable(s) identifiée(s) ci-dessus (marquées [CAUSE PROBABLE])." -ForegroundColor Red
    }
}

Write-Section "Terminé"
Write-Host "Astuce : pour confirmer la cause exacte, consultez les logs d'audit Entra ID"
Write-Host "filtrés sur le DeviceId, colonne 'Activity' = 'Disable device' ou 'Update device',"
Write-Host "et regardez la colonne 'Initiated by' (utilisateur, application, ou 'Azure AD Connect')."
