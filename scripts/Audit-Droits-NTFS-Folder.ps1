<#
.SYNOPSIS
    Audit NTFS v4 - Console graphique WPF (portage de la version WinForms), meme
    moteur d'audit integre, execute en runspace d'arriere-plan.

.DESCRIPTION
    Application autonome (un seul fichier). Aucune modification d'ACL, de fichier,
    de dossier ou d'objet AD -- audit strictement en lecture seule.

    Meme moteur que Audit-NTFS-Console-v4.ps1 (WinForms) : resolution des SID via
    -Filter { ObjectSID -eq $Sid } (et non -LDAPFilter, qui ne matche jamais un SID
    en texte SDDL contre l'attribut binaire objectSid), expansion des groupes par
    requete LDAP "in-chain".

    Le passage a WPF permet des coins arrondis, des ombres portees et un
    interrupteur (toggle) natif pour "Inclure les droits herites", que WinForms ne
    peut pas reproduire aussi fidelement.

.NOTES
    Windows PowerShell 5.1. Necessite un thread STA (relance automatique si besoin).
    Prerequis : module ActiveDirectory (RSAT), module ImportExcel.
#>

[CmdletBinding()]
param()

#region Garantie du mode STA

if (-not $PSCommandPath) {
    Add-Type -AssemblyName PresentationFramework
    [System.Windows.MessageBox]::Show("Ce script doit etre enregistre puis execute depuis un fichier .ps1.", 'Audit NTFS', 'OK', 'Error') | Out-Null
    return
}
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', $PSCommandPath)
    return
}

#endregion

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Data

#region Moteur d'audit NTFS (identique a la version WinForms, independant de l'UI)

$AuditCode = @'
param(
    [string]$RootPath,
    [string]$OutputPath,
    [int]$Depth = 2,
    [bool]$IncludeInherited = $true,
    [string]$Server
)

function Write-AuditLog {
    param([string]$Message, [ValidateSet('INFO','WARN','ERROR','OK')][string]$Level = 'INFO')
    $ts = Get-Date -Format 'HH:mm:ss'
    $line = "[$ts] [$Level] $Message`r`n"
    if ($SharedState -and $SharedState.OutputLock) {
        [System.Threading.Monitor]::Enter($SharedState.OutputLock)
        try { [void]$SharedState.Output.Append($line) }
        finally { [System.Threading.Monitor]::Exit($SharedState.OutputLock) }
    }
}

$ErrorActionPreference = 'Stop'
$sw = [System.Diagnostics.Stopwatch]::StartNew()
$SharedState.Progress = 0

foreach ($m in 'ActiveDirectory', 'ImportExcel') {
    try { Import-Module $m -ErrorAction Stop }
    catch {
        Write-AuditLog -Level ERROR -Message "Module '$m' requis introuvable : $($_.Exception.Message)"
        $SharedState.ExitCode = 1
        return 1
    }
}
if (-not (Test-Path -LiteralPath $RootPath -PathType Container)) {
    Write-AuditLog -Level ERROR -Message "Chemin racine introuvable : '$RootPath'"
    $SharedState.ExitCode = 1
    return 1
}

$AD = @{}
if ($Server) {
    $AD['Server'] = $Server
    Write-AuditLog -Level INFO -Message "Serveur AD force : $Server"
}
else {
    try {
        $gc = (Get-ADDomainController -Discover -Service GlobalCatalog -ErrorAction Stop).HostName[0]
        $AD['Server'] = "${gc}:3268"
        Write-AuditLog -Level INFO -Message "Catalogue global detecte automatiquement : $($AD['Server'])"
    }
    catch {
        Write-AuditLog -Level WARN -Message "Aucun catalogue global detecte automatiquement ($($_.Exception.Message)) -- interrogation du domaine par defaut du poste local."
    }
}

$SidCache        = @{}
$UserInfoCache   = @{}
$GroupUsersCache = @{}
$Erreurs         = New-Object System.Collections.Generic.List[object]
$ErreursVues     = New-Object System.Collections.Generic.HashSet[string]

$BuiltInPrefixes = @('S-1-0', 'S-1-1', 'S-1-2', 'S-1-3', 'S-1-5-32', 'S-1-15', 'S-1-16')
$BuiltInExact    = @('S-1-5-4', 'S-1-5-6', 'S-1-5-7', 'S-1-5-9', 'S-1-5-11', 'S-1-5-13', 'S-1-5-15', 'S-1-5-17', 'S-1-5-18', 'S-1-5-19', 'S-1-5-20')

function Add-Erreur {
    param([string]$Type, [string]$Detail, [string]$Message)
    $key = "$Type|$Detail"
    if (-not $ErreursVues.Add($key)) { return }
    $Erreurs.Add([pscustomobject]@{ Type = $Type; Detail = $Detail; Erreur = $Message })
}

function Test-BuiltInSid {
    param([string]$Sid)
    if ($BuiltInExact -contains $Sid) { return $true }
    foreach ($p in $BuiltInPrefixes) { if ($Sid.StartsWith("$p-") -or $Sid -eq $p) { return $true } }
    return $false
}

function Resolve-Sid {
    <#
        -Filter { ObjectSID -eq $Sid } convertit automatiquement le SID (texte SDDL)
        vers sa forme binaire. NE PAS remplacer par -LDAPFilter avec le SID en texte
        brut : ca ne matche jamais rien contre l'attribut binaire objectSid.
    #>
    param([string]$Sid)
    if ($SidCache.ContainsKey($Sid)) { return $SidCache[$Sid] }
    if (Test-BuiltInSid -Sid $Sid) { $SidCache[$Sid] = $null; return $null }

    $obj = $null
    try {
        $obj = Get-ADObject -Filter { ObjectSID -eq $Sid } -Properties objectClass, sAMAccountName, name, distinguishedName @AD -ErrorAction Stop |
               Select-Object -First 1
        if (-not $obj) {
            Add-Erreur -Type 'SID non resolu' -Detail $Sid -Message 'Aucun objet AD correspondant (SID orphelin ou principal hors domaine).'
        }
    }
    catch { Add-Erreur -Type 'SID non resolu' -Detail $Sid -Message $_.Exception.Message }
    $SidCache[$Sid] = $obj
    return $obj
}

function Get-GroupUsers {
    param([string]$GroupDN)
    if ($GroupUsersCache.ContainsKey($GroupDN)) { return $GroupUsersCache[$GroupDN] }
    $users = New-Object System.Collections.Generic.List[object]
    try {
        $escaped = $GroupDN -replace '\\', '\5c' -replace '\(', '\28' -replace '\)', '\29' -replace '\*', '\2a'
        $filter = "(&(objectCategory=person)(objectClass=user)(memberOf:1.2.840.113556.1.4.1941:=$escaped))"
        Get-ADUser -LDAPFilter $filter -Properties name, sAMAccountName @AD -ErrorAction Stop |
            ForEach-Object { $users.Add([pscustomobject]@{ Sam = $_.sAMAccountName; Name = $_.name; DN = $_.DistinguishedName }) }
    }
    catch { Add-Erreur -Type 'Groupe AD non enumere' -Detail $GroupDN -Message $_.Exception.Message }

    # .ToArray() (methode native de List[object]) remplace @($users) : conversion
    # sans ambiguite, contrairement a l'operateur @() qui provoquait une
    # ArgumentException sur ce cas precis (ex. Domain Admins, groupe volumineux).
    # Filet de securite supplementaire : meme si cela echouait encore, la fonction
    # degrade proprement (liste vide) plutot que de faire echouer l'ACE en cours et,
    # pire, ne jamais alimenter le cache -- ce qui faisait rejouer et rater la meme
    # requete sur CHAQUE dossier heritant du groupe.
    $arr = $null
    try { $arr = $users.ToArray() }
    catch {
        Add-Erreur -Type 'Conversion liste membres echouee' -Detail $GroupDN -Message $_.Exception.Message
        $arr = @()
    }

    $GroupUsersCache[$GroupDN] = $arr
    return $arr
}

function Get-UserGroupsLabel {
    param([string]$UserDN)
    try {
        $tokenGroups = (Get-ADUser -Identity $UserDN -Properties tokenGroups @AD -ErrorAction Stop).tokenGroups
        $names = foreach ($sid in $tokenGroups) {
            try { (Get-ADGroup -Identity $sid @AD -ErrorAction Stop).Name } catch { }
        }
        return (@($names | Where-Object { $_ } | Sort-Object -Unique) -join ', ')
    }
    catch { return '' }
}

function Get-UserInfo {
    param([string]$Sam, [string]$Name, [string]$DN)
    if ($UserInfoCache.ContainsKey($DN)) { return $UserInfoCache[$DN] }
    $info = [pscustomobject]@{ Sam = $Sam; NomComplet = $Name; Groupes = (Get-UserGroupsLabel -UserDN $DN) }
    $UserInfoCache[$DN] = $info
    return $info
}

$FSR             = [System.Security.AccessControl.FileSystemRights]
$MaskFullControl = [int]$FSR::FullControl
$MaskModify      = [int]$FSR::Modify
$MaskLecture     = [int]($FSR::ReadData -bor $FSR::ReadAttributes -bor $FSR::ReadExtendedAttributes -bor $FSR::ReadPermissions -bor $FSR::ExecuteFile)
$MaskEcriture    = [int]($FSR::WriteData -bor $FSR::AppendData -bor $FSR::WriteAttributes -bor $FSR::WriteExtendedAttributes)
$MaskSuppression = [int]($FSR::Delete -bor $FSR::DeleteSubdirectoriesAndFiles)

function Get-Flags {
    param([int]$Rights)
    if (($Rights -band $MaskFullControl) -eq $MaskFullControl) { return @(1, 1, 1, 1, 1) }
    @(
        [int](($Rights -band $MaskLecture) -ne 0)
        [int](($Rights -band $MaskEcriture) -ne 0)
        [int](($Rights -band $MaskModify) -eq $MaskModify)
        [int](($Rights -band $MaskSuppression) -ne 0)
        0
    )
}
function OuiNon { param($v) if ($v) { 'Oui' } else { 'Non' } }

function Format-EffectifLabel {
    <#
        Traduit un jeu de droits EFFECTIFS (net d'un eventuel Deny) en libelle
        lisible pour la colonne "Acces effectif". Contrairement aux colonnes
        Lecture/Ecriture/etc. (qui affichent les Allow bruts), cette fonction
        reflete le resultat reel apres application des refus explicites.
    #>
    param([int[]]$Effective)
    if ($Effective[4]) { return 'Controle total' }
    $l = @()
    if ($Effective[0]) { $l += 'Lecture' }
    if ($Effective[1]) { $l += 'Ecriture' }
    if ($Effective[2]) { $l += 'Modification' }
    if ($Effective[3]) { $l += 'Suppression' }
    if ($l.Count -eq 0) { return 'Aucun acces' }
    return ($l -join ', ')
}

Write-AuditLog -Level INFO -Message "Analyse de '$RootPath' (profondeur N$Depth)$(if($Server){" via $Server"})"

$folders = New-Object System.Collections.Generic.List[string]
$folders.Add((Get-Item -LiteralPath $RootPath).FullName)
$gciErr = $null
Get-ChildItem -LiteralPath $RootPath -Directory -Recurse -Depth ([Math]::Max($Depth - 1, 0)) -Force -ErrorAction SilentlyContinue -ErrorVariable gciErr |
    ForEach-Object { $folders.Add($_.FullName) }
foreach ($e in $gciErr) { Add-Erreur -Type 'Dossier inaccessible' -Detail "$($e.TargetObject)" -Message $e.Exception.Message }

Write-AuditLog -Level INFO -Message "$($folders.Count) dossier(s) a analyser."

$Access = @{}
function Add-Access {
    param([string]$DN, $Info, [string]$Folder, [string]$Source, $Flags, [string]$Type = 'Allow')
    $key = "$DN|$Folder"
    $row = $Access[$key]
    if (-not $row) {
        $row = [pscustomobject]@{
            Info = $Info; Folder = $Folder
            Sources     = New-Object System.Collections.Generic.HashSet[string]
            F           = @(0, 0, 0, 0, 0)
            DenySources = New-Object System.Collections.Generic.HashSet[string]
            DenyF       = @(0, 0, 0, 0, 0)
        }
        $Access[$key] = $row
    }
    if ($Type -eq 'Deny') {
        [void]$row.DenySources.Add($Source)
        for ($i = 0; $i -lt 5; $i++) { if ($Flags[$i]) { $row.DenyF[$i] = 1 } }
    }
    else {
        [void]$row.Sources.Add($Source)
        for ($i = 0; $i -lt 5; $i++) { if ($Flags[$i]) { $row.F[$i] = 1 } }
    }
}

$total = $folders.Count
$analyzed = 0

foreach ($path in $folders) {
    $analyzed++
    if ($SharedState.CancelToken.IsCancellationRequested) {
        Write-AuditLog -Level WARN -Message "Audit annule par l'utilisateur."
        $SharedState.ExitCode = 99
        return 99
    }
    $SharedState.Progress = [int](80 * $analyzed / [Math]::Max($total, 1))
    if ($total -gt 10 -and ($analyzed % 5 -eq 0 -or $analyzed -eq $total)) {
        Write-AuditLog -Level INFO -Message "ACL : $analyzed / $total -- $path"
    }

    $acl = $null
    try {
        $acl = (New-Object System.IO.DirectoryInfo($path)).GetAccessControl('Access')
        $aces = $acl.GetAccessRules($true, $IncludeInherited, [System.Security.Principal.SecurityIdentifier])
    }
    catch { Add-Erreur -Type 'ACL illisible' -Detail $path -Message $_.Exception.Message; continue }

    foreach ($ace in $aces) {
        $sid = $null
        try {
            # Allow ET Deny sont desormais traites (avant, seules les Allow etaient
            # lues -- toute ACE Deny etait silencieusement ignoree).
            if ($ace.AccessControlType -notin @('Allow', 'Deny')) { continue }
            $aceType = [string]$ace.AccessControlType
            $sid = $ace.IdentityReference.Value
            $obj = Resolve-Sid -Sid $sid
            if (-not $obj) { continue }
            $flags = Get-Flags -Rights ([int]$ace.FileSystemRights)

            # objectClass est un attribut AD MULTIVALUE (ex: top, person,
            # organizationalPerson, user) -- Get-ADObject le renvoie comme tableau,
            # pas comme chaine simple. -contains est le test correct et sans ambiguite
            # (contrairement a -eq sur un tableau, qui filtre et peut se comporter de
            # facon inattendue selon le contenu).
            if ($obj.objectClass -contains 'user') {
                $info = Get-UserInfo -Sam $obj.sAMAccountName -Name $obj.name -DN $obj.distinguishedName
                Add-Access -DN $obj.distinguishedName -Info $info -Folder $path -Source 'Direct' -Flags $flags -Type $aceType
            }
            elseif ($obj.objectClass -contains 'group') {
                foreach ($u in (Get-GroupUsers -GroupDN $obj.distinguishedName)) {
                    $info = Get-UserInfo -Sam $u.Sam -Name $u.Name -DN $u.DN
                    Add-Access -DN $u.DN -Info $info -Folder $path -Source $obj.name -Flags $flags -Type $aceType
                }
            }
        }
        catch {
            # Une ACE isolee qui echoue (SID exotique, groupe corrompu, etc.) est
            # journalisee et sautee -- elle n'interrompt plus tout l'audit. Le SID et
            # la ligne de code exacte sont inclus pour un diagnostic direct, sans
            # avoir a deviner a partir d'un message .NET generique.
            $ligne = $_.InvocationInfo.Line.Trim()
            Add-Erreur -Type 'ACE non traitee' -Detail "$path :: SID=$sid" -Message "$($_.Exception.GetType().Name): $($_.Exception.Message) [Ligne: $ligne]"
        }
    }
}

Write-AuditLog -Level OK -Message "Lecture ACL terminee : $($Access.Count) ligne(s)."
if ($Erreurs.Count -gt 0) {
    foreach ($grp in ($Erreurs | Group-Object Type | Sort-Object Count -Descending)) {
        Write-AuditLog -Level WARN -Message ("  {0,-25} {1}" -f $grp.Name, $grp.Count)
    }
    $premiere = $Erreurs[0]
    Write-AuditLog -Level WARN -Message "  Exemple : [$($premiere.Type)] $($premiere.Detail) -> $($premiere.Erreur)"
}
$SharedState.Progress = 85

$Rows = @(
    foreach ($r in $Access.Values) {
        # Calcul du resultat NET : pour Lecture/Ecriture/Modification/Suppression,
        # effectif = Allow ET NON Deny. Pour Controle total, effectif = Allow total
        # ET aucun Deny present sur la ligne (un Deny partiel, meme sur un seul droit,
        # casse le controle total).
        $effective = @(0, 0, 0, 0, 0)
        for ($i = 0; $i -lt 4; $i++) {
            $effective[$i] = [int](($r.F[$i] -eq 1) -and ($r.DenyF[$i] -ne 1))
        }
        $anyDeny = ($r.DenyF -contains 1)
        $effective[4] = [int](($r.F[4] -eq 1) -and (-not $anyDeny))

        [pscustomobject]@{
            Utilisateur      = $r.Info.Sam
            'Nom complet'    = $r.Info.NomComplet
            'Groupes AD'     = $r.Info.Groupes
            Dossier          = $r.Folder
            'Acces via'      = (($r.Sources | Sort-Object) -join ', ')
            Lecture          = OuiNon $r.F[0]
            'Ecriture'       = OuiNon $r.F[1]
            Modification     = OuiNon $r.F[2]
            Suppression      = OuiNon $r.F[3]
            'Controle total' = OuiNon $r.F[4]
            'Deny detecte'   = OuiNon $anyDeny
            'Deny via'       = (($r.DenySources | Sort-Object) -join ', ')
            'Acces effectif' = Format-EffectifLabel -Effective $effective
        }
    }
) | Sort-Object Utilisateur, Dossier

$Synthese = @(
    $Rows | Group-Object Utilisateur | ForEach-Object {
        $g = $_.Group
        [pscustomobject]@{
            Utilisateur      = $g[0].Utilisateur
            'Nom complet'    = $g[0].'Nom complet'
            'Groupes AD'     = $g[0].'Groupes AD'
            'Nb dossiers'    = $g.Count
            Lecture          = OuiNon ($g.Lecture -contains 'Oui')
            'Ecriture'       = OuiNon ($g.'Ecriture' -contains 'Oui')
            Modification     = OuiNon ($g.Modification -contains 'Oui')
            Suppression      = OuiNon ($g.Suppression -contains 'Oui')
            'Controle total' = OuiNon ($g.'Controle total' -contains 'Oui')
            'Deny sur >=1 dossier' = OuiNon ($g.'Deny detecte' -contains 'Oui')
        }
    } | Sort-Object Utilisateur
)

$SharedState.Rows     = $Rows
$SharedState.Synthese = $Synthese
$SharedState.Errors   = @($Erreurs)
$SharedState.Progress = 95

$dir = Split-Path -Path $OutputPath -Parent
if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
if (Test-Path -LiteralPath $OutputPath) { Remove-Item -LiteralPath $OutputPath -Force }

function New-Rules {
    <#
        IMPORTANT PERFORMANCE : les plages doivent etre bornees (ex. "F2:F1363"),
        jamais des colonnes entieres non bornees ("F:F", qui couvre plus d'un
        million de lignes Excel). Appliquer une regle de mise en forme conditionnelle
        sur une colonne entiere force EPPlus a generer la XML correspondante pour
        toute la plage theorique au lieu des quelques centaines/milliers de lignes
        reelles -- ce qui peut prendre plusieurs minutes et donner l'impression d'un
        blocage total sur un jeu de donnees de taille pourtant modeste.
    #>
    param([string[]]$Columns, [int]$RowCount)
    $styles = @(
        @{ c = 'DarkGreen'; b = 'LightGreen' }, @{ c = '#7F6000'; b = 'LightYellow' },
        @{ c = 'White'; b = 'Orange' }, @{ c = 'White'; b = '#E06C00' }, @{ c = 'White'; b = 'Red' }
    )
    $lastRow = [Math]::Max($RowCount + 1, 2)   # +1 pour l'en-tete (donnees a partir de la ligne 2)
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        $range = "$($Columns[$i])2:$($Columns[$i])$lastRow"
        New-ConditionalText -Text 'Oui' -ConditionalTextColor $styles[$i].c -BackgroundColor $styles[$i].b -Range $range
    }
}

$common = @{ AutoSize = $true; FreezeTopRow = $true; AutoFilter = $true; BoldTopRow = $true; ClearSheet = $true }
$pkg = $null
try {
    Write-AuditLog -Level INFO -Message "Export Excel : feuille Permissions ($($Rows.Count) ligne(s))..."
    $sheet1 = if ($Rows.Count) { $Rows } else { [pscustomobject]@{ Info = 'Aucune permission utilisateur resolue. Voir la feuille Erreurs.' } }
    $pkg = if ($Rows.Count) { $sheet1 | Export-Excel -Path $OutputPath -WorksheetName 'Permissions' @common -ConditionalText (New-Rules -Columns 'F', 'G', 'H', 'I', 'J' -RowCount $Rows.Count) -PassThru }
           else { $sheet1 | Export-Excel -Path $OutputPath -WorksheetName 'Permissions' @common -PassThru }
    $SharedState.Progress = 90

    Write-AuditLog -Level INFO -Message "Export Excel : feuille Synthese ($($Synthese.Count) ligne(s))..."
    $sheet2 = if ($Synthese.Count) { $Synthese } else { [pscustomobject]@{ Info = 'Aucune donnee.' } }
    $pkg = if ($Synthese.Count) { $sheet2 | Export-Excel -ExcelPackage $pkg -WorksheetName 'Synthese' @common -ConditionalText (New-Rules -Columns 'E', 'F', 'G', 'H', 'I' -RowCount $Synthese.Count) -PassThru }
           else { $sheet2 | Export-Excel -ExcelPackage $pkg -WorksheetName 'Synthese' @common -PassThru }
    $SharedState.Progress = 95

    Write-AuditLog -Level INFO -Message "Export Excel : feuille Erreurs ($($Erreurs.Count) ligne(s))..."
    $errSheet = if ($Erreurs.Count) { $Erreurs } else { [pscustomobject]@{ Info = 'Aucune erreur rencontree.' } }
    $pkg = $errSheet | Export-Excel -ExcelPackage $pkg -WorksheetName 'Erreurs' @common -PassThru

    Write-AuditLog -Level INFO -Message "Enregistrement du fichier..."
    Close-ExcelPackage $pkg
    $pkg = $null
    Write-AuditLog -Level OK -Message "Fichier Excel enregistre : $OutputPath"
}
catch {
    Write-AuditLog -Level ERROR -Message "Erreur export Excel : $($_.Exception.Message)"
    if ($pkg) { try { Close-ExcelPackage $pkg -NoSave } catch { } }
    $SharedState.ExitCode = 1
    return 1
}
finally {
    if ($pkg) { try { Close-ExcelPackage $pkg -NoSave } catch { } }
}

$sw.Stop()
$SharedState.Progress = 100
Write-AuditLog -Level OK -Message ("=== Termine : {0} dossier(s), {1} utilisateur(s), {2} ligne(s), {3} erreur(s), duree {4:hh\:mm\:ss} ===" -f $analyzed, $Synthese.Count, $Rows.Count, $Erreurs.Count, $sw.Elapsed)
$SharedState.ExitCode = 0
return 0
'@

#endregion

#region Conversion PSObject[] -> DataTable

function ConvertTo-DataTable {
    param([object[]]$InputObject)
    $table = New-Object System.Data.DataTable
    if (-not $InputObject -or $InputObject.Count -eq 0) { return $table }
    foreach ($prop in $InputObject[0].PSObject.Properties) { [void]$table.Columns.Add($prop.Name, [string]) }
    foreach ($item in $InputObject) {
        $row = $table.NewRow()
        foreach ($prop in $item.PSObject.Properties) {
            $val = $item.$($prop.Name)
            $row[$prop.Name] = if ($null -eq $val) { '' } else { [string]$val }
        }
        $table.Rows.Add($row)
    }
    return $table
}

#endregion

#region XAML

[xml]$Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Audit NTFS v4 - Console (WPF)" Height="860" Width="1080" MinHeight="680" MinWidth="920"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" Background="#F4F5F8">
    <Window.Resources>

        <Style x:Key="Watermark" TargetType="TextBox">
            <Style.Triggers>
                <Trigger Property="Text" Value="">
                    <Setter Property="Background">
                        <Setter.Value>
                            <VisualBrush AlignmentX="Left" AlignmentY="Center" Stretch="None">
                                <VisualBrush.Visual>
                                    <TextBlock Text="{Binding RelativeSource={RelativeSource AncestorType=TextBox}, Path=Tag}" Foreground="#9AA0AC" Margin="6,0,0,0" FontStyle="Italic" FontSize="12"/>
                                </VisualBrush.Visual>
                            </VisualBrush>
                        </Setter.Value>
                    </Setter>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style x:Key="FieldLabel" TargetType="TextBlock">
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Foreground" Value="#171A1F"/>
            <Setter Property="Margin" Value="0,0,0,4"/>
        </Style>

        <Style x:Key="CardBorder" TargetType="Border">
            <Setter Property="Background" Value="White"/>
            <Setter Property="BorderBrush" Value="#E2E5EA"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="10"/>
            <Setter Property="Padding" Value="20"/>
            <Setter Property="Effect">
                <Setter.Value>
                    <DropShadowEffect Color="#B0B0B0" Direction="270" ShadowDepth="1.5" BlurRadius="8" Opacity="0.25"/>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="PrimaryButton" TargetType="Button">
            <Setter Property="Background" Value="#0078D7"/>
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="10,6"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#0060AD"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="#A9C7E8"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="SecondaryButton" TargetType="Button">
            <Setter Property="Background" Value="White"/>
            <Setter Property="Foreground" Value="#171A1F"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="#D6D9DE" BorderThickness="1" CornerRadius="6">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="10,6"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F4F5F8"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="#F4F5F8"/><Setter TargetName="Bd" Property="BorderBrush" Value="#E2E5EA"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="ToggleSwitch" TargetType="CheckBox">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <StackPanel Orientation="Horizontal">
                            <Border x:Name="Track" Width="38" Height="20" CornerRadius="10" Background="#CCCED4">
                                <Ellipse x:Name="Thumb" Width="16" Height="16" Fill="White" HorizontalAlignment="Left" Margin="2,0,0,0"/>
                            </Border>
                            <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="Track" Property="Background" Value="#0078D7"/>
                                <Setter TargetName="Thumb" Property="HorizontalAlignment" Value="Right"/>
                                <Setter TargetName="Thumb" Property="Margin" Value="0,0,2,0"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="#F4F5F8"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="BorderBrush" Value="#E2E5EA"/>
            <Setter Property="BorderThickness" Value="0,0,1,1"/>
        </Style>
    </Window.Resources>

    <DockPanel>
        <Menu DockPanel.Dock="Top" Background="White">
            <MenuItem Header="_Fichier">
                <MenuItem x:Name="MenuFileNew" Header="_Nouveau parametrage"/>
                <Separator/>
                <MenuItem x:Name="MenuFileQuit" Header="_Quitter"/>
            </MenuItem>
            <MenuItem Header="_Edition">
                <MenuItem x:Name="MenuEditCopy" Header="_Copier les resultats visibles"/>
            </MenuItem>
            <MenuItem Header="_Affichage">
                <MenuItem x:Name="MenuViewRefresh" Header="_Actualiser le filtre"/>
                <MenuItem x:Name="MenuViewTop" Header="_Toujours au premier plan" IsCheckable="True"/>
            </MenuItem>
            <MenuItem Header="_Aide">
                <MenuItem x:Name="MenuHelpAbout" Header="A _propos"/>
            </MenuItem>
        </Menu>

        <Grid Margin="24,16,24,20">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <!-- En-tete -->
            <Grid Grid.Row="0" Margin="0,0,0,16">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0">
                    <TextBlock Text="CONTROLE DES ACCES . LECTURE SEULE" FontWeight="SemiBold" FontSize="11" Foreground="#0078D7"/>
                    <TextBlock Text="Audit des permissions NTFS" FontWeight="SemiBold" FontSize="26" Foreground="#171A1F" Margin="0,4,0,0"/>
                    <TextBlock Text="Analysez les droits effectifs des utilisateurs et groupes sur vos dossiers partages." FontSize="13" Foreground="#6B7280" Margin="0,4,0,0"/>
                </StackPanel>
                <Border Grid.Column="1" x:Name="PillBorder" CornerRadius="12" Background="#E0F6E9" Padding="12,6" VerticalAlignment="Top">
                    <TextBlock x:Name="PillText" Text="Pret a analyser" FontWeight="SemiBold" FontSize="12" Foreground="#168241"/>
                </Border>
            </Grid>

            <!-- Carte Parametres -->
            <Border Grid.Row="1" Style="{StaticResource CardBorder}" Margin="0,0,0,16">
                <StackPanel>
                    <Grid Margin="0,0,0,4">
                        <TextBlock Text="Parametres de l'audit" FontWeight="SemiBold" FontSize="14"/>
                        <TextBlock Text="PowerShell . Moteur integre (v4)" FontSize="11" Foreground="#9AA0AC" HorizontalAlignment="Right"/>
                    </Grid>
                    <Grid Margin="0,16,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="16"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="Dossier racine (RootPath)" Style="{StaticResource FieldLabel}"/>
                            <DockPanel Margin="0,0,0,14">
                                <Button x:Name="BtnBrowseRoot" Content="Parcourir..." Width="100" DockPanel.Dock="Right" Margin="8,0,0,0" Style="{StaticResource SecondaryButton}"/>
                                <TextBox x:Name="TxtRoot" Padding="6,4"/>
                            </DockPanel>
                            <TextBlock Text="Fichier Excel (OutputPath)" Style="{StaticResource FieldLabel}"/>
                            <DockPanel>
                                <Button x:Name="BtnBrowseOutput" Content="Parcourir..." Width="100" DockPanel.Dock="Right" Margin="8,0,0,0" Style="{StaticResource SecondaryButton}"/>
                                <TextBox x:Name="TxtOutput" Padding="6,4"/>
                            </DockPanel>
                        </StackPanel>
                        <StackPanel Grid.Column="2">
                            <Grid>
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="16"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <StackPanel Grid.Column="0">
                                    <TextBlock Text="Profondeur (Depth)" Style="{StaticResource FieldLabel}"/>
                                    <ComboBox x:Name="CmbDepth" Padding="6,4"/>
                                </StackPanel>
                                <StackPanel Grid.Column="2">
                                    <TextBlock Text="Serveur AD (optionnel)" Style="{StaticResource FieldLabel}"/>
                                    <TextBox x:Name="TxtServer" Padding="6,4" Style="{StaticResource Watermark}" Tag="auto-detection (catalogue global)"/>
                                </StackPanel>
                            </Grid>
                            <CheckBox x:Name="ChkInherited" Content="Inclure les droits herites" Style="{StaticResource ToggleSwitch}" Margin="0,20,0,0" IsChecked="True"/>
                        </StackPanel>
                    </Grid>
                </StackPanel>
            </Border>

            <!-- Carte Execution -->
            <Border Grid.Row="2" Style="{StaticResource CardBorder}" Margin="0,0,0,16">
                <StackPanel>
                    <Grid Margin="0,0,0,4">
                        <TextBlock Text="Execution" FontWeight="SemiBold" FontSize="14"/>
                        <TextBlock Text="Aucune ecriture sur les ACL" FontSize="11" Foreground="#9AA0AC" HorizontalAlignment="Right"/>
                    </Grid>
                    <Grid Margin="0,16,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0" VerticalAlignment="Center" Margin="0,0,16,0">
                            <Grid>
                                <ProgressBar x:Name="Progress" Height="18" Minimum="0" Maximum="100"/>
                                <TextBlock x:Name="LblPercent" Text="0%" HorizontalAlignment="Center" VerticalAlignment="Center" FontSize="10" FontWeight="SemiBold"/>
                            </Grid>
                            <TextBlock x:Name="LblRunStatus" Text="En attente de lancement" Foreground="#6B7280" Margin="0,8,0,0"/>
                        </StackPanel>
                        <StackPanel Grid.Column="1" Orientation="Horizontal">
                            <Button x:Name="BtnRun" Content="Lancer l'audit" Width="140" Height="36" Style="{StaticResource PrimaryButton}"/>
                            <Button x:Name="BtnCancel" Content="Annuler" Width="90" Height="36" Margin="8,0,0,0" IsEnabled="False" Style="{StaticResource SecondaryButton}"/>
                            <Button x:Name="BtnExport" Content="Exporter" Width="110" Height="36" Margin="8,0,0,0" IsEnabled="False" Style="{StaticResource SecondaryButton}"/>
                            <Button x:Name="BtnOpenFolder" Content="Dossier" Width="90" Height="36" Margin="8,0,0,0" IsEnabled="False" Style="{StaticResource SecondaryButton}"/>
                        </StackPanel>
                    </Grid>
                </StackPanel>
            </Border>

            <!-- Resultats -->
            <Border Grid.Row="3" Style="{StaticResource CardBorder}" Padding="16">
                <DockPanel>
                    <Grid DockPanel.Dock="Top" Margin="4,0,4,10">
                        <TextBlock Text="Resultats" FontWeight="SemiBold" FontSize="14" VerticalAlignment="Center"/>
                        <TextBox x:Name="TxtSearch" Width="260" Padding="6,4" HorizontalAlignment="Right" Style="{StaticResource Watermark}" Tag="Filtrer les resultats..."/>
                    </Grid>
                    <TabControl x:Name="ResultsTabs" BorderThickness="0" Background="Transparent">
                        <TabItem x:Name="TabPermissions" Header="Permissions">
                            <DataGrid x:Name="GridPermissions" AutoGenerateColumns="True" IsReadOnly="True" CanUserAddRows="False"
                                      HeadersVisibility="Column" GridLinesVisibility="Horizontal" RowBackground="White" AlternatingRowBackground="#F8F9FB"
                                      BorderThickness="0" Margin="0,4,0,0"/>
                        </TabItem>
                        <TabItem x:Name="TabSynthese" Header="Synthese">
                            <DataGrid x:Name="GridSynthese" AutoGenerateColumns="True" IsReadOnly="True" CanUserAddRows="False"
                                      HeadersVisibility="Column" GridLinesVisibility="Horizontal" RowBackground="White" AlternatingRowBackground="#F8F9FB"
                                      BorderThickness="0" Margin="0,4,0,0"/>
                        </TabItem>
                        <TabItem x:Name="TabErreurs" Header="Erreurs">
                            <DataGrid x:Name="GridErreurs" AutoGenerateColumns="True" IsReadOnly="True" CanUserAddRows="False"
                                      HeadersVisibility="Column" GridLinesVisibility="Horizontal" RowBackground="White" AlternatingRowBackground="#F8F9FB"
                                      BorderThickness="0" Margin="0,4,0,0"/>
                        </TabItem>
                        <TabItem x:Name="TabJournal" Header="Journal">
                            <Border Background="#14161A" CornerRadius="6" Margin="0,4,0,0">
                                <RichTextBox x:Name="RichJournal" IsReadOnly="True" Background="Transparent" Foreground="Gainsboro"
                                             FontFamily="Consolas" FontSize="12" BorderThickness="0"
                                             VerticalScrollBarVisibility="Auto"/>
                            </Border>
                        </TabItem>
                    </TabControl>
                </DockPanel>
            </Border>
        </Grid>
    </DockPanel>
</Window>
'@

#endregion

#region Chargement de la fenetre

$reader = New-Object System.Xml.XmlNodeReader $Xaml
$window = [System.Windows.Markup.XamlReader]::Load($reader)
function Get-Ctrl { param([string]$Name) return $window.FindName($Name) }

$MenuFileNew     = Get-Ctrl 'MenuFileNew'
$MenuFileQuit    = Get-Ctrl 'MenuFileQuit'
$MenuEditCopy    = Get-Ctrl 'MenuEditCopy'
$MenuViewRefresh = Get-Ctrl 'MenuViewRefresh'
$MenuViewTop     = Get-Ctrl 'MenuViewTop'
$MenuHelpAbout   = Get-Ctrl 'MenuHelpAbout'

$PillBorder   = Get-Ctrl 'PillBorder'
$PillText     = Get-Ctrl 'PillText'

$TxtRoot         = Get-Ctrl 'TxtRoot'
$BtnBrowseRoot   = Get-Ctrl 'BtnBrowseRoot'
$TxtOutput       = Get-Ctrl 'TxtOutput'
$BtnBrowseOutput = Get-Ctrl 'BtnBrowseOutput'
$CmbDepth        = Get-Ctrl 'CmbDepth'
$TxtServer       = Get-Ctrl 'TxtServer'
$ChkInherited    = Get-Ctrl 'ChkInherited'

$Progress      = Get-Ctrl 'Progress'
$LblPercent    = Get-Ctrl 'LblPercent'
$LblRunStatus  = Get-Ctrl 'LblRunStatus'
$BtnRun        = Get-Ctrl 'BtnRun'
$BtnCancel     = Get-Ctrl 'BtnCancel'
$BtnExport     = Get-Ctrl 'BtnExport'
$BtnOpenFolder = Get-Ctrl 'BtnOpenFolder'

$ResultsTabs     = Get-Ctrl 'ResultsTabs'
$TabPermissions  = Get-Ctrl 'TabPermissions'
$TabSynthese     = Get-Ctrl 'TabSynthese'
$TabErreurs      = Get-Ctrl 'TabErreurs'
$TabJournal      = Get-Ctrl 'TabJournal'
$GridPermissions = Get-Ctrl 'GridPermissions'
$GridSynthese    = Get-Ctrl 'GridSynthese'
$GridErreurs     = Get-Ctrl 'GridErreurs'
$RichJournal     = Get-Ctrl 'RichJournal'
$TxtSearch       = Get-Ctrl 'TxtSearch'

for ($n = 0; $n -le 10; $n++) {
    [void]$CmbDepth.Items.Add($(if ($n -eq 0) { 'N0 (racine seule)' } else { "N$n (+$n niveaux)" }))
}
$CmbDepth.SelectedIndex = 2

$RichJournal.Document = New-Object System.Windows.Documents.FlowDocument
$RichJournal.Document.PagePadding = New-Object System.Windows.Thickness(6)

#endregion

#region Etat partage

$script:SharedState = [hashtable]::Synchronized(@{
    Output      = New-Object System.Text.StringBuilder
    OutputLock  = New-Object Object
    CancelToken = New-Object System.Threading.CancellationTokenSource
    IsRunning   = $false
    ExitCode    = $null
    Progress    = 0
    Rows        = $null
    Synthese    = $null
    Errors      = $null
})

$script:Runspace       = $null
$script:PowerShell     = $null
$script:AsyncHandle    = $null
$script:AuditStart     = $null
$script:ConsoleReadLen = 0
$script:LastOutput     = $null

#endregion

#region Fonctions utilitaires

function Add-ConsoleText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return }
    $paragraph = $RichJournal.Document.Blocks.LastBlock
    if (-not $paragraph -or $paragraph -isnot [System.Windows.Documents.Paragraph]) {
        $paragraph = New-Object System.Windows.Documents.Paragraph
        $paragraph.Margin = New-Object System.Windows.Thickness(0)
        $RichJournal.Document.Blocks.Add($paragraph)
    }
    foreach ($line in ($Text -split "`n")) {
        $clean = $line.TrimEnd("`r")
        $brush = [System.Windows.Media.Brushes]::Gainsboro
        if ($clean -match '\[ERROR\]') { $brush = [System.Windows.Media.Brushes]::OrangeRed }
        elseif ($clean -match '\[WARN\]') { $brush = [System.Windows.Media.Brushes]::Orange }
        elseif ($clean -match '\[OK\]') { $brush = [System.Windows.Media.Brushes]::LightGreen }
        $run = New-Object System.Windows.Documents.Run($clean)
        $run.Foreground = $brush
        $paragraph.Inlines.Add($run)
        $paragraph.Inlines.Add((New-Object System.Windows.Documents.LineBreak))
    }
    $RichJournal.ScrollToEnd()
}

function Set-StatusPill {
    param([string]$Text, [string]$Kind)
    $PillText.Text = $Text
    switch ($Kind) {
        'ok'   { $PillBorder.Background = '#E0F6E9'; $PillText.Foreground = '#168241' }
        'warn' { $PillBorder.Background = '#FFF4D6'; $PillText.Foreground = '#B47800' }
        'err'  { $PillBorder.Background = '#FCE2E2'; $PillText.Foreground = '#B22222' }
    }
}

function Get-ActiveGrid {
    switch ($ResultsTabs.SelectedIndex) {
        0 { return $GridPermissions }
        1 { return $GridSynthese }
        2 { return $GridErreurs }
        default { return $null }
    }
}

function Apply-Filter {
    $grid = Get-ActiveGrid
    $TxtSearch.IsEnabled = [bool]$grid
    if (-not $grid -or -not $grid.ItemsSource) { return }
    $dv = $grid.ItemsSource -as [System.Data.DataView]
    if (-not $dv) { return }
    $term = $TxtSearch.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($term)) { $dv.RowFilter = ''; return }
    $escaped = $term -replace "'", "''"
    $clauses = foreach ($col in $dv.Table.Columns) { "[$($col.ColumnName)] LIKE '%$escaped%'" }
    try { $dv.RowFilter = ($clauses -join ' OR ') } catch { }
}

$TxtSearch.Add_TextChanged({ Apply-Filter })
$ResultsTabs.Add_SelectionChanged({ Apply-Filter })

#endregion

#region Timer de suivi

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(300)

$timer.Add_Tick({
    if (-not $script:AsyncHandle) { return }

    $newText = $null
    [System.Threading.Monitor]::Enter($script:SharedState.OutputLock)
    try {
        $sb = $script:SharedState.Output
        if ($sb.Length -gt $script:ConsoleReadLen) {
            $newText = $sb.ToString($script:ConsoleReadLen, $sb.Length - $script:ConsoleReadLen)
            $script:ConsoleReadLen = $sb.Length
        }
    } finally { [System.Threading.Monitor]::Exit($script:SharedState.OutputLock) }
    if ($newText) { Add-ConsoleText -Text $newText }

    $pct = [Math]::Min([Math]::Max([int]$script:SharedState.Progress, 0), 100)
    $Progress.Value = $pct
    $LblPercent.Text = "$pct%"

    if ($script:SharedState.IsRunning) {
        $elapsed = (Get-Date) - $script:AuditStart
        $LblRunStatus.Text = "Analyse en cours... ({0:hh\:mm\:ss})" -f $elapsed
        Set-StatusPill -Text 'Analyse en cours' -Kind 'warn'
    }

    if ($script:AsyncHandle.IsCompleted) {
        # EndInvoke() ne sert ici qu'a liberer les ressources associees a l'appel
        # asynchrone -- sa reussite ou son echec n'a aucune incidence sur la suite :
        # le vrai resultat (succes/erreur/annulation) est deja dans SharedState.ExitCode,
        # positionne explicitement par le moteur a chaque point de sortie. On journalise
        # aussi les erreurs eventuellement restees dans le flux natif du pipeline.
        try { $script:PowerShell.EndInvoke([System.IAsyncResult]$script:AsyncHandle) | Out-Null } catch { }
        if ($script:PowerShell.Streams.Error.Count -gt 0) {
            foreach ($errRec in $script:PowerShell.Streams.Error) {
                Add-ConsoleText -Text "Erreur pipeline : $($errRec.ToString())`r`n"
            }
        }

        $exitCode = if ($null -ne $script:SharedState.ExitCode) { [int]$script:SharedState.ExitCode }
                    elseif ($script:PowerShell.Streams.Error.Count -gt 0) { 1 }
                    else { 1 }
        $script:AsyncHandle = $null
        $script:SharedState.IsRunning = $false
        $timer.Stop()

        [System.Threading.Monitor]::Enter($script:SharedState.OutputLock)
        try {
            $sb = $script:SharedState.Output
            if ($sb.Length -gt $script:ConsoleReadLen) {
                Add-ConsoleText -Text $sb.ToString($script:ConsoleReadLen, $sb.Length - $script:ConsoleReadLen)
                $script:ConsoleReadLen = $sb.Length
            }
        } finally { [System.Threading.Monitor]::Exit($script:SharedState.OutputLock) }

        $rows = @($script:SharedState.Rows)
        $syn  = @($script:SharedState.Synthese)
        $errs = @($script:SharedState.Errors)

        $dtRows = ConvertTo-DataTable -InputObject $rows
        $dtSyn  = ConvertTo-DataTable -InputObject $syn
        $dtErr  = ConvertTo-DataTable -InputObject $errs
        $GridPermissions.ItemsSource = $dtRows.DefaultView
        $GridSynthese.ItemsSource    = $dtSyn.DefaultView
        $GridErreurs.ItemsSource     = $dtErr.DefaultView

        $TabPermissions.Header = "Permissions ($($dtRows.Rows.Count))"
        $TabSynthese.Header    = "Synthese ($($dtSyn.Rows.Count))"
        $TabErreurs.Header     = "Erreurs ($($dtErr.Rows.Count))"

        $Progress.Value = 100
        $LblPercent.Text = '100%'
        $BtnRun.IsEnabled = $true
        $BtnCancel.IsEnabled = $false
        $BtnExport.IsEnabled = (Test-Path -LiteralPath $script:LastOutput)
        $BtnOpenFolder.IsEnabled = $true
        $TxtRoot.IsEnabled = $true; $TxtOutput.IsEnabled = $true; $CmbDepth.IsEnabled = $true
        $TxtServer.IsEnabled = $true; $ChkInherited.IsEnabled = $true

        if ($exitCode -eq 0) {
            $LblRunStatus.Text = 'Termine avec succes.'
            Set-StatusPill -Text 'Termine' -Kind 'ok'
        }
        elseif ($exitCode -eq 99) {
            $LblRunStatus.Text = 'Annule.'
            Set-StatusPill -Text 'Annule' -Kind 'warn'
        }
        else {
            $LblRunStatus.Text = "Termine avec erreur (code $exitCode)."
            Set-StatusPill -Text 'Erreur' -Kind 'err'
        }

        if ($script:PowerShell) { $script:PowerShell.Dispose(); $script:PowerShell = $null }
        if ($script:Runspace)   { $script:Runspace.Close(); $script:Runspace = $null }
    }
})

#endregion

#region Handlers

$BtnBrowseRoot.Add_Click({
    Add-Type -AssemblyName System.Windows.Forms
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Selectionner le dossier racine a analyser'
    if ($dlg.ShowDialog() -eq 'OK') { $TxtRoot.Text = $dlg.SelectedPath }
})

$BtnBrowseOutput.Add_Click({
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'Classeur Excel (*.xlsx)|*.xlsx'
    $dlg.FileName = 'Audit-NTFS.xlsx'
    if ($dlg.ShowDialog()) { $TxtOutput.Text = $dlg.FileName }
})

$BtnRun.Add_Click({
    $rootPath   = $TxtRoot.Text.Trim()
    $outputPath = $TxtOutput.Text.Trim()
    $server     = $TxtServer.Text.Trim()

    if (-not $rootPath -or -not (Test-Path -LiteralPath $rootPath)) {
        [System.Windows.MessageBox]::Show('Dossier racine vide ou introuvable.', 'Parametre invalide', 'OK', 'Error') | Out-Null
        return
    }
    if (-not $outputPath) {
        [System.Windows.MessageBox]::Show('Merci de choisir un fichier Excel de sortie.', 'Parametre invalide', 'OK', 'Error') | Out-Null
        return
    }

    $depthValue = $CmbDepth.SelectedIndex
    $includeInherited = [bool]$ChkInherited.IsChecked

    $script:SharedState.Output.Clear()
    $script:ConsoleReadLen = 0
    $script:SharedState.CancelToken = New-Object System.Threading.CancellationTokenSource
    $script:SharedState.IsRunning = $true
    $script:SharedState.ExitCode = $null
    $script:SharedState.Progress = 0
    $script:LastOutput = $outputPath

    $RichJournal.Document.Blocks.Clear()
    $GridPermissions.ItemsSource = $null
    $GridSynthese.ItemsSource = $null
    $GridErreurs.ItemsSource = $null
    $TabPermissions.Header = 'Permissions'
    $TabSynthese.Header = 'Synthese'
    $TabErreurs.Header = 'Erreurs'

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('SharedState', $script:SharedState)

    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($AuditCode)
    [void]$ps.AddParameter('RootPath', $rootPath)
    [void]$ps.AddParameter('OutputPath', $outputPath)
    [void]$ps.AddParameter('Depth', $depthValue)
    [void]$ps.AddParameter('IncludeInherited', $includeInherited)
    [void]$ps.AddParameter('Server', $server)

    $script:Runspace = $rs
    $script:PowerShell = $ps
    $script:AsyncHandle = $ps.BeginInvoke()
    $script:AuditStart = Get-Date

    $BtnRun.IsEnabled = $false
    $BtnCancel.IsEnabled = $true
    $BtnExport.IsEnabled = $false
    $BtnOpenFolder.IsEnabled = $false
    $TxtRoot.IsEnabled = $false; $TxtOutput.IsEnabled = $false; $CmbDepth.IsEnabled = $false
    $TxtServer.IsEnabled = $false; $ChkInherited.IsEnabled = $false

    Set-StatusPill -Text 'Analyse en cours' -Kind 'warn'
    $ResultsTabs.SelectedIndex = 3
    $timer.Start()
})

$BtnCancel.Add_Click({
    if ($script:SharedState.IsRunning) {
        $script:SharedState.CancelToken.Cancel()
        if ($script:PowerShell) { try { [void]$script:PowerShell.BeginStop($null, $null) } catch { } }
        $LblRunStatus.Text = 'Annulation en cours...'
        $BtnCancel.IsEnabled = $false
    }
})

$BtnExport.Add_Click({
    try { Start-Process -FilePath $script:LastOutput }
    catch { [System.Windows.MessageBox]::Show("Impossible d'ouvrir le fichier :`n$($_.Exception.Message)", 'Erreur', 'OK', 'Error') | Out-Null }
})

$BtnOpenFolder.Add_Click({
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList "/select,`"$script:LastOutput`"" } catch { }
})

$MenuFileNew.Add_Click({
    $TxtRoot.Text = ''; $TxtOutput.Text = ''; $TxtServer.Text = ''
    $CmbDepth.SelectedIndex = 2; $ChkInherited.IsChecked = $true
})
$MenuFileQuit.Add_Click({ $window.Close() })

$MenuEditCopy.Add_Click({
    $grid = Get-ActiveGrid
    if (-not $grid -or -not $grid.ItemsSource) { return }
    $grid.SelectAllCells()
    [System.Windows.Input.ApplicationCommands]::Copy.Execute($null, $grid)
})

$MenuViewRefresh.Add_Click({ Apply-Filter })
$MenuViewTop.Add_Click({ $window.Topmost = [bool]$MenuViewTop.IsChecked })

$MenuHelpAbout.Add_Click({
    [System.Windows.MessageBox]::Show(
        "Audit NTFS v4 (WPF)`nConsole graphique + moteur d'audit integres dans un seul script.`nAudit strictement en lecture seule -- aucune ACL, fichier ou objet AD modifie.",
        'A propos', 'OK', 'Information') | Out-Null
})

$window.Add_Closing({
    if ($script:SharedState.IsRunning) {
        $r = [System.Windows.MessageBox]::Show("Un audit est en cours. Annuler et quitter ?", 'Audit en cours', 'YesNo', 'Warning')
        if ($r -eq 'No') { $_.Cancel = $true; return }
        $script:SharedState.CancelToken.Cancel()
        Start-Sleep -Milliseconds 400
    }
    $timer.Stop()
    if ($script:PowerShell) { try { $script:PowerShell.Stop() } catch { }; try { $script:PowerShell.Dispose() } catch { } }
    if ($script:Runspace)   { try { $script:Runspace.Close() } catch { } }
})

#endregion

[void]$window.ShowDialog()
