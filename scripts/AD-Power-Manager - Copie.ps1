#===============================================================================
# Gestion des Listes de Distribution Dynamiques Exchange Online
# Auteur    : Script genere par Claude (Anthropic) - Administrateur Systeme Senior
# Version   : 4.0
# Date      : 2025-12-10
# Fonctions : Affichage, Selection, Export Excel, Creation, Modification, Suppression
#===============================================================================
#Requires -Version 5.1

# ================================================================
#  ENCODAGE & ASSEMBLIES
# ================================================================
[Console]::OutputEncoding  = [Text.Encoding]::UTF8
[Console]::InputEncoding   = [Text.Encoding]::UTF8
$PSDefaultParameterValues['*:Encoding'] = 'utf8'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process -Force
$ErrorActionPreference = "Stop"

# ================================================================
#  VARIABLES GLOBALES
# ================================================================
$script:AllDDLs        = @()
$script:SelectedGroup  = $null
$script:MemberCounts   = [hashtable]::Synchronized(@{})
$script:CountPool      = $null
$script:CountJobs      = @()
$script:IsConnected    = $false

# ================================================================
#  PALETTE COULEURS & POLICES
# ================================================================
$CLR_BLUE       = [Drawing.Color]::FromArgb(46,  117, 182)
$CLR_BLUE_DARK  = [Drawing.Color]::FromArgb(31,   78, 121)
$CLR_GREEN      = [Drawing.Color]::FromArgb(46,  160,  80)
$CLR_RED        = [Drawing.Color]::FromArgb(192,  57,  43)
$CLR_ORANGE     = [Drawing.Color]::FromArgb(200, 100,  50)
$CLR_BG         = [Drawing.Color]::FromArgb(245, 247, 250)
$CLR_HEADER     = [Drawing.Color]::FromArgb(46,  117, 182)
$CLR_PANEL      = [Drawing.Color]::FromArgb(235, 240, 248)
$CLR_LOG_BG     = [Drawing.Color]::FromArgb(30,   30,  30)
$CLR_WHITE      = [Drawing.Color]::White
$CLR_LIGHTBLUE  = [Drawing.Color]::FromArgb(221, 235, 247)

$FONT_DEFAULT   = New-Object Drawing.Font("Segoe UI", 9)
$FONT_BOLD      = New-Object Drawing.Font("Segoe UI", 9,  [Drawing.FontStyle]::Bold)
$FONT_TITLE     = New-Object Drawing.Font("Segoe UI", 12, [Drawing.FontStyle]::Bold)
$FONT_CODE      = New-Object Drawing.Font("Consolas",  9)
$FONT_SMALL     = New-Object Drawing.Font("Segoe UI", 8)

# ================================================================
#  HELPERS UI
# ================================================================
function New-Label {
    param($Text, $X, $Y, $Width = 160, $Font = $FONT_BOLD)
    $l = New-Object Windows.Forms.Label
    $l.Location  = New-Object Drawing.Point($X, $Y)
    $l.Size      = New-Object Drawing.Size($Width, 24)
    $l.Text      = $Text
    $l.Font      = $Font
    $l.TextAlign = "MiddleLeft"
    return $l
}

function New-TextBox {
    param($X, $Y, $Width = 420, $Height = 26, [switch]$Multiline, [switch]$ReadOnly, $Font = $FONT_DEFAULT)
    $t = New-Object Windows.Forms.TextBox
    $t.Location  = New-Object Drawing.Point($X, $Y)
    $t.Size      = New-Object Drawing.Size($Width, $Height)
    $t.Font      = $Font
    $t.Multiline = $Multiline.IsPresent
    $t.ReadOnly  = $ReadOnly.IsPresent
    if ($Multiline) { $t.ScrollBars = "Vertical" }
    return $t
}

function New-StyledButton {
    param($Text, $X, $Y, $Width = 130, $Height = 34,
          $BgColor = $CLR_BLUE, $FgColor = $CLR_WHITE, $Font = $FONT_BOLD)
    $b = New-Object Windows.Forms.Button
    $b.Location   = New-Object Drawing.Point($X, $Y)
    $b.Size       = New-Object Drawing.Size($Width, $Height)
    $b.Text       = $Text
    $b.Font       = $Font
    $b.BackColor  = $BgColor
    $b.ForeColor  = $FgColor
    $b.FlatStyle  = "Flat"
    $b.FlatAppearance.BorderSize = 0
    $b.Cursor     = [Windows.Forms.Cursors]::Hand
    return $b
}

# ================================================================
#  JOURNALISATION
# ================================================================
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $ts    = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $entry = "[$ts] [$Level] $Message"
    $color = switch ($Level) {
        "ERROR"   { [Drawing.Color]::FromArgb(255, 100, 100) }
        "WARNING" { [Drawing.Color]::Orange }
        "SUCCESS" { [Drawing.Color]::FromArgb(80, 220, 100) }
        "DEBUG"   { [Drawing.Color]::FromArgb(150, 150, 255) }
        default   { [Drawing.Color]::FromArgb(200, 200, 200) }
    }

    $appendBlock = {
        $script:txtLog.SelectionStart  = $script:txtLog.TextLength
        $script:txtLog.SelectionLength = 0
        $script:txtLog.SelectionColor  = $color
        $script:txtLog.AppendText("$entry`r`n")
        $script:txtLog.ScrollToCaret()
    }

    if ($script:txtLog) {
        if ($script:txtLog.InvokeRequired) {
            $script:txtLog.Invoke([System.Windows.Forms.MethodInvoker]$appendBlock)
        } else {
            & $appendBlock
        }
    }
    Write-Host $entry
}

# ================================================================
#  EXCHANGE : MODULE & SESSION
# ================================================================
function Initialize-ExchangeModule {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        try {
            Write-Log "Installation du module ExchangeOnlineManagement..." "INFO"
            Install-Module -Name ExchangeOnlineManagement -Force -AllowClobber -Scope CurrentUser -SkipPublisherCheck -ErrorAction Stop
            Write-Log "Module installe avec succes." "SUCCESS"
        } catch {
            Write-Log "Echec installation module : $($_.Exception.Message)" "ERROR"
            Show-MsgBox "Echec de l'installation du module ExchangeOnlineManagement :`n$($_.Exception.Message)" "Erreur" "Error"
            return $false
        }
    }
    try { Import-Module ExchangeOnlineManagement -ErrorAction Stop } catch {}
    return $true
}

function Test-ExchangeSession {
    try { $null = Get-OrganizationConfig -ErrorAction Stop; return $true }
    catch { return $false }
}

function Connect-ExchangeSession {
    if (Test-ExchangeSession) { Write-Log "Session Exchange deja active." "INFO"; return $true }
    try {
        Write-Log "Connexion a Exchange Online..." "INFO"
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        Write-Log "Connexion etablie." "SUCCESS"
        return $true
    } catch {
        Write-Log "Echec connexion : $($_.Exception.Message)" "ERROR"
        Show-MsgBox "Echec de la connexion a Exchange Online :`n$($_.Exception.Message)" "Erreur de connexion" "Error"
        return $false
    }
}

# ================================================================
#  HELPER : MessageBox
# ================================================================
function Show-MsgBox {
    param([string]$Msg, [string]$Title = "Information",
          [string]$Icon = "Information", [string]$Buttons = "OK")
    $ic  = [System.Windows.Forms.MessageBoxIcon]::$Icon
    $btn = [System.Windows.Forms.MessageBoxButtons]::$Buttons
    return [System.Windows.Forms.MessageBox]::Show($Msg, $Title, $btn, $ic)
}

# ================================================================
#  FILTRE : EDITEUR & VALIDATEUR
# ================================================================
function Test-Filter {
    param([string]$Filter)
    $f = $Filter.Trim()
    if ([string]::IsNullOrWhiteSpace($f)) {
        return @{ IsValid=$false; Message="Le filtre ne peut pas etre vide."; Count=0; Recipients=@() }
    }
    try { $null = [scriptblock]::Create($f) }
    catch { return @{ IsValid=$false; Message="Syntaxe invalide : $($_.Exception.Message)"; Count=0; Recipients=@() } }

    try {
        $rcpts = Get-Recipient -ResultSize 500 -Filter $f -ErrorAction Stop |
                 Where-Object { $_.PrimarySmtpAddress } |
                 Select-Object DisplayName, PrimarySmtpAddress, RecipientType |
                 Sort-Object DisplayName
        return @{
            IsValid    = $true
            Count      = ($rcpts | Measure-Object).Count
            Recipients = $rcpts
            Message    = "Filtre valide - $(@($rcpts).Count) destinataire(s) trouve(s) (limite 500)."
        }
    } catch {
        return @{ IsValid=$false; Message="Erreur execution filtre : $($_.Exception.Message)"; Count=0; Recipients=@() }
    }
}

function Show-FilterEditor {
    param([string]$InitialFilter = "")

    $fe = New-Object Windows.Forms.Form
    $fe.Text            = "Editeur de filtre"
    $fe.Size            = New-Object Drawing.Size(920, 680)
    $fe.StartPosition   = "CenterParent"
    $fe.FormBorderStyle = "Sizable"
    $fe.MinimumSize     = New-Object Drawing.Size(700, 480)
    $fe.Font            = $FONT_DEFAULT

    # Toolbar
    $ts = New-Object Windows.Forms.ToolStrip
    $ts.Dock = "Top"

    $mkBtn = { param($t, $tip)
        $b = New-Object Windows.Forms.ToolStripButton
        $b.Text = $t; $b.ToolTipText = $tip; return $b
    }

    $btnHelp     = & $mkBtn "? Aide"     "Aide syntaxe filtres"
    $btnTest     = & $mkBtn "▶ Tester"   "Tester le filtre contre Exchange"
    $btnValidate = & $mkBtn "✔ Valider"  "Enregistrer ce filtre"
    $btnCancelFE = & $mkBtn "✖ Annuler"  "Fermer sans sauvegarder"

    $ts.Items.Add($btnHelp)     | Out-Null
    $ts.Items.Add((New-Object Windows.Forms.ToolStripSeparator)) | Out-Null
    $ts.Items.Add($btnTest)     | Out-Null
    $ts.Items.Add((New-Object Windows.Forms.ToolStripSeparator)) | Out-Null
    $ts.Items.Add($btnValidate) | Out-Null
    $ts.Items.Add($btnCancelFE) | Out-Null

    $rtf = New-Object Windows.Forms.RichTextBox
    $rtf.Dock       = "Fill"
    $rtf.Text       = $InitialFilter
    $rtf.Font       = $FONT_CODE
    $rtf.WordWrap   = $false
    $rtf.ScrollBars = "Both"
    $rtf.AcceptsTab = $true

    $fe.Controls.Add($rtf)
    $fe.Controls.Add($ts)

    $helpText = @"
SYNTAXE DES FILTRES EXCHANGE ONLINE
=====================================
Operateurs :
  -eq         Egal a          : (Department -eq 'Ventes')
  -ne         Different de    : (Department -ne 'IT')
  -like       Joker (*)       : (Title -like '*Manager*')
  -notlike    Exclusion       : (City -notlike 'Paris*')
  -and        ET logique      : (A -eq 'x') -and (B -eq 'y')
  -or         OU logique      : (A -eq 'x') -or (A -eq 'z')

Proprietes courantes :
  DisplayName, Alias, Department, City, Title, Company
  RecipientType, RecipientTypeDetails, Enabled
  CustomAttribute1 a CustomAttribute15
  WhenCreated, WhenChanged

Exemples :
  (Department -eq 'Ventes') -and (Enabled -eq `$true)
  (City -like 'Paris*') -or (City -like 'Lyon*')
  (RecipientType -eq 'UserMailbox') -and (Title -like '*Chef*')
"@

    $btnHelp.Add_Click({
        Show-MsgBox $helpText "Aide - Syntaxe des filtres" "Information"
    })

    $btnTest.Add_Click({
        $res = Test-Filter -Filter $rtf.Text
        $ico = if ($res.IsValid) { "Information" } else { "Error" }
        $details = "Statut : $(if ($res.IsValid) {'VALIDE'} else {'INVALIDE'})`n"
        $details += "Message : $($res.Message)`n"
        if ($res.IsValid -and $res.Count -gt 0) {
            $details += "`nExemples de destinataires :`n"
            $res.Recipients | Select-Object -First 8 | ForEach-Object {
                $details += "  - $($_.DisplayName) <$($_.PrimarySmtpAddress)>`n"
            }
        }
        Show-MsgBox $details "Resultat du test" $ico
    })

    $btnValidate.Add_Click({
        $fe.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $fe.Close()
    })
    $btnCancelFE.Add_Click({
        $fe.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $fe.Close()
    })

    $r = $fe.ShowDialog()
    if ($r -eq [System.Windows.Forms.DialogResult]::OK) { return $rtf.Text }
    return $null
}

# ================================================================
#  RECUPERATION & AFFICHAGE DES DDL
# ================================================================
function Get-AllDDLs {
    try {
        Set-UIBusy $true "Recuperation des listes..."
        Write-Log "Recuperation de toutes les DDL..." "INFO"

        $script:AllDDLs = @(Get-DynamicDistributionGroup -ResultSize Unlimited |
            Sort-Object Name)

        Refresh-ListView
        Write-Log "$($script:AllDDLs.Count) liste(s) recuperee(s)." "SUCCESS"

        # Lancer le comptage en arriere-plan
        Start-MemberCountBackground
    } catch {
        Write-Log "Erreur recuperation DDL : $($_.Exception.Message)" "ERROR"
    } finally {
        Set-UIBusy $false
    }
}

function Refresh-ListView {
    $script:lvDDL.BeginUpdate()
    $script:lvDDL.Items.Clear()

    $filter = $script:txtSearch.Text.Trim()
    $isPlaceholder = ($script:txtSearch.ForeColor -eq [Drawing.Color]::Gray)

    foreach ($ddl in $script:AllDDLs) {
        if (-not $isPlaceholder -and $filter -ne "") {
            if ($ddl.DisplayName        -notlike "*$filter*" -and
                $ddl.PrimarySmtpAddress -notlike "*$filter*" -and
                $ddl.Notes              -notlike "*$filter*") { continue }
        }

        $count = if ($script:MemberCounts.ContainsKey($ddl.DisplayName) -and
                     $null -ne $script:MemberCounts[$ddl.DisplayName]) {
                     "$($script:MemberCounts[$ddl.DisplayName])"
                 } else { "..." }

        $item = New-Object System.Windows.Forms.ListViewItem($ddl.DisplayName)
        [void]$item.SubItems.Add($ddl.PrimarySmtpAddress)
        [void]$item.SubItems.Add($(if ($ddl.Notes) { $ddl.Notes } else { "" }))
        [void]$item.SubItems.Add($count)
        [void]$script:lvDDL.Items.Add($item)
    }

    $script:lvDDL.EndUpdate()
    Update-StatusBar
}

function Update-StatusBar {
    $checked = ($script:lvDDL.Items | Where-Object { $_.Checked } | Measure-Object).Count
    $total   = $script:lvDDL.Items.Count
    $script:lblStatus.Text = "  $checked liste(s) selectionnee(s) sur $total affichee(s)"
}

# ================================================================
#  COMPTAGE MEMBRES EN ARRIERE-PLAN
# ================================================================
function Start-MemberCountBackground {
    # Arreter les jobs precedents si besoin
    Stop-MemberCountBackground

    foreach ($ddl in $script:AllDDLs) { $script:MemberCounts[$ddl.DisplayName] = $null }

    $maxThreads = [Math]::Max(1, [Math]::Min(6, $script:AllDDLs.Count))
    $script:CountPool = [runspacefactory]::CreateRunspacePool(1, $maxThreads)
    $script:CountPool.Open()

    $script:CountJobs = foreach ($ddl in $script:AllDDLs) {
        $ps = [powershell]::Create()
        $ps.RunspacePool = $script:CountPool
        [void]$ps.AddScript({
            param($Name, $Filter, $Hash)
            try {
                Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue
                $Hash[$Name] = (Get-Recipient -RecipientPreviewFilter $Filter -ResultSize Unlimited -ErrorAction Stop).Count
            } catch { $Hash[$Name] = "Err" }
        })
        [void]$ps.AddParameter("Name",   $ddl.DisplayName)
        [void]$ps.AddParameter("Filter", $ddl.RecipientFilter)
        [void]$ps.AddParameter("Hash",   $script:MemberCounts)
        [PSCustomObject]@{ PS = $ps; Handle = $ps.BeginInvoke() }
    }

    # Timer pour rafraichir l'affichage des compteurs
    $script:CountTimer.Start()
}

function Stop-MemberCountBackground {
    if ($script:CountTimer) { $script:CountTimer.Stop() }
    foreach ($j in $script:CountJobs) {
        try {
            if ($j.Handle.IsCompleted) { $j.PS.EndInvoke($j.Handle) | Out-Null }
            $j.PS.Dispose()
        } catch {}
    }
    $script:CountJobs = @()
    if ($script:CountPool) { try { $script:CountPool.Close(); $script:CountPool.Dispose() } catch {} }
    $script:CountPool = $null
}

# ================================================================
#  DETAIL D'UN GROUPE
# ================================================================
function Set-DetailsFields {
    param($g)
    $script:txtName.Text        = $g.Name
    $script:txtDisplayName.Text = $g.DisplayName
    $script:txtSmtp.Text        = $g.PrimarySmtpAddress.ToString()
    $aliases = $g.EmailAddresses |
               Where-Object { $_ -like "smtp:*" -and $_ -notmatch "^SMTP:" } |
               ForEach-Object { $_ -replace "^smtp:","" }
    $script:txtAliases.Text = $aliases -join ", "
    $script:txtNotes.Text   = if ($g.Notes) { $g.Notes } else { "" }
    $script:txtFilter.Text  = $g.RecipientFilter -replace "`r`n"," " -replace "`n"," "
    Set-ModifiedState $false
}

function Set-ModifiedState {
    param([bool]$Modified)
    $script:isModified = $Modified
    if ($Modified) {
        $script:lblModified.Visible   = $true
        $script:btnSave.BackColor     = [Drawing.Color]::FromArgb(0, 150, 50)
        $script:btnCancel.Enabled     = $true
    } else {
        $script:lblModified.Visible   = $false
        $script:btnSave.BackColor     = $CLR_BLUE
        $script:btnCancel.Enabled     = $false
    }
}

function Load-GroupDetails {
    $selected = $script:lvDDL.SelectedItems
    if ($selected.Count -eq 0) {
        $script:panelDetails.Visible = $false
        $script:SelectedGroup        = $null
        return
    }

    $name = $selected[0].Text
    try {
        Set-UIBusy $true "Chargement des details..."
        Write-Log "Chargement details : $name" "INFO"

        $g = Get-DynamicDistributionGroup -Identity $name -ErrorAction Stop
        $script:SelectedGroup = $g

        # Snapshot pour le bouton Annuler
        $script:Snapshot = @{
            Name        = $g.Name
            DisplayName = $g.DisplayName
            SMTP        = $g.PrimarySmtpAddress.ToString()
            Notes       = if ($g.Notes) { $g.Notes } else { "" }
            Filter      = ($g.RecipientFilter -replace "`r`n"," " -replace "`n"," ")
            Aliases     = @($g.EmailAddresses |
                           Where-Object { $_ -like "smtp:*" -and $_ -notmatch "^SMTP:" } |
                           ForEach-Object { $_ -replace "^smtp:","" }) -join ", "
        }

        Set-DetailsFields $g
        $script:panelDetails.Visible = $true
        Write-Log "Details charges pour '$name'." "SUCCESS"
    } catch {
        Write-Log "Erreur chargement details '$name' : $($_.Exception.Message)" "ERROR"
    } finally {
        Set-UIBusy $false
    }
}

# ================================================================
#  CREATION
# ================================================================
function Show-CreateForm {
    $f = New-Object Windows.Forms.Form
    $f.Text            = "Nouvelle liste de distribution dynamique"
    $f.Size            = New-Object Drawing.Size(860, 680)
    $f.StartPosition   = "CenterParent"
    $f.FormBorderStyle = "FixedDialog"
    $f.MaximizeBox     = $false
    $f.Font            = $FONT_DEFAULT

    $pan = New-Object Windows.Forms.Panel
    $pan.Dock      = "Fill"
    $pan.AutoScroll = $true
    $f.Controls.Add($pan)

    $y = 20
    $lw = 200; $tw = 520

    $fields = @(
        @{ Label="Nom *";                    Key="Name"        },
        @{ Label="Nom d'affichage";          Key="DisplayName" },
        @{ Label="Adresse SMTP principale *";Key="SMTP"        },
        @{ Label="Alias (virgule-separes)";  Key="Aliases"     }
    )

    $controls = @{}
    foreach ($fld in $fields) {
        $pan.Controls.Add((New-Label $fld.Label 20 $y $lw))
        $tb = New-TextBox (20 + $lw + 10) $y $tw
        $pan.Controls.Add($tb)
        $controls[$fld.Key] = $tb
        $y += 40
    }

    # Description
    $pan.Controls.Add((New-Label "Description" 20 $y $lw))
    $tbNotes = New-TextBox (20+$lw+10) $y $tw 80 -Multiline
    $pan.Controls.Add($tbNotes)
    $y += 95

    # Filtre
    $pan.Controls.Add((New-Label "Filtre destinataires" 20 $y $lw))
    $y += 28
    $btnFE = New-StyledButton "Editer le filtre" (20+$lw+10) $y 150 30 $CLR_BLUE_DARK
    $pan.Controls.Add($btnFE)
    $y += 40
    $tbFilter = New-TextBox 20 $y ($tw+$lw+10) 120 -Multiline -ReadOnly -Font $FONT_CODE
    $tbFilter.BackColor = [Drawing.Color]::FromArgb(248,248,248)
    $pan.Controls.Add($tbFilter)
    $y += 135

    # Boutons
    $btnCancel = New-StyledButton "Annuler" 580 $y 110 34 $CLR_RED
    $btnCreate = New-StyledButton "Creer"   700 $y 110 34 $CLR_GREEN
    $pan.Controls.Add($btnCancel)
    $pan.Controls.Add($btnCreate)

    $btnFE.Add_Click({
        $nf = Show-FilterEditor -InitialFilter $tbFilter.Text
        if ($null -ne $nf) { $tbFilter.Text = $nf }
    })
    $btnCancel.Add_Click({ $f.DialogResult = "Cancel"; $f.Close() })

    $btnCreate.Add_Click({
        $nm   = $controls["Name"].Text.Trim()
        $smtp = $controls["SMTP"].Text.Trim()

        if ([string]::IsNullOrWhiteSpace($nm)) {
            Show-MsgBox "Le nom est obligatoire." "Validation" "Warning"; return
        }
        if ($smtp -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            Show-MsgBox "Adresse SMTP invalide." "Validation" "Warning"; return
        }
        if ([string]::IsNullOrWhiteSpace($tbFilter.Text)) {
            $r = Show-MsgBox "Aucun filtre defini. La liste sera creee sans membres. Continuer ?" "Avertissement" "Warning" "YesNo"
            if ($r -ne "Yes") { return }
        }

        try {
            $f.Cursor = [Windows.Forms.Cursors]::WaitCursor
            $params = @{
                Name               = $nm
                PrimarySmtpAddress = $smtp
                Confirm            = $false
                ErrorAction        = "Stop"
            }
            $dn = $controls["DisplayName"].Text.Trim()
            if ($dn) { $params.DisplayName = $dn }
            if (-not [string]::IsNullOrWhiteSpace($tbFilter.Text)) {
                $params.RecipientFilter = $tbFilter.Text.Trim()
            }

            Write-Log "Creation DDL : $nm..." "INFO"
            $newDdg = New-DynamicDistributionGroup @params

            if (-not [string]::IsNullOrWhiteSpace($tbNotes.Text)) {
                Set-DynamicDistributionGroup -Identity $newDdg.Identity -Notes $tbNotes.Text.Trim() -ErrorAction SilentlyContinue
            }

            $aliasRaw = $controls["Aliases"].Text.Trim()
            if ($aliasRaw) {
                $al = $aliasRaw -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
                if ($al.Count -gt 0) {
                    $ea = @("smtp:$($newDdg.PrimarySmtpAddress)") + ($al | ForEach-Object { "smtp:$_" })
                    Set-DynamicDistributionGroup -Identity $newDdg.Identity -EmailAddresses $ea -ErrorAction SilentlyContinue
                }
            }

            Write-Log "DDL '$nm' creee avec succes." "SUCCESS"
            Show-MsgBox "Liste '$nm' creee avec succes !" "Succes" "Information"
            $f.DialogResult = "OK"
            $f.Close()
            Get-AllDDLs
        } catch {
            Write-Log "Erreur creation DDL : $($_.Exception.Message)" "ERROR"
            Show-MsgBox "Erreur lors de la creation :`n$($_.Exception.Message)" "Erreur" "Error"
        } finally {
            $f.Cursor = [Windows.Forms.Cursors]::Default
        }
    })

    [void]$f.ShowDialog()
}

# ================================================================
#  MODIFICATION
# ================================================================
function Save-Modifications {
    if (-not $script:SelectedGroup) {
        Show-MsgBox "Selectionnez d'abord une liste." "Avertissement" "Warning"
        return
    }

    $g    = $script:SelectedGroup
    $orig = @{
        Name        = $g.Name
        DisplayName = $g.DisplayName
        SMTP        = $g.PrimarySmtpAddress.ToString()
        Notes       = if ($g.Notes) { $g.Notes } else { "" }
        Filter      = ($g.RecipientFilter -replace "`r`n"," " -replace "`n"," ")
        Aliases     = @($g.EmailAddresses |
                        Where-Object { $_ -like "smtp:*" -and $_ -notmatch "^SMTP:" } |
                        ForEach-Object { $_ -replace "^smtp:",""  })
    }

    $changes = @()
    $params  = @{ Identity = $g.Identity; Confirm = $false; ErrorAction = "Stop" }

    if ($script:txtName.Text        -ne $orig.Name)        { $params.Name        = $script:txtName.Text.Trim();        $changes += "Nom" }
    if ($script:txtDisplayName.Text -ne $orig.DisplayName) { $params.DisplayName = $script:txtDisplayName.Text.Trim(); $changes += "Nom d'affichage" }
    if ($script:txtNotes.Text       -ne $orig.Notes)       { $params.Notes       = $script:txtNotes.Text.Trim();       $changes += "Description" }
    if ($script:txtFilter.Text      -ne $orig.Filter) {
        try { $null = [scriptblock]::Create($script:txtFilter.Text) }
        catch { Show-MsgBox "Syntaxe du filtre invalide :`n$($_.Exception.Message)" "Erreur" "Error"; return }
        $params.RecipientFilter = $script:txtFilter.Text.Trim()
        $changes += "Filtre"
    }

    # SMTP
    if ($script:txtSmtp.Text.Trim() -ne $orig.SMTP) {
        $params.PrimarySmtpAddress = $script:txtSmtp.Text.Trim()
        # Garder l'ancienne SMTP comme alias
        $params.EmailAddresses = @("smtp:$($script:txtSmtp.Text.Trim())", "smtp:$($orig.SMTP)")
        $changes += "Adresse SMTP principale (ancienne conservee en alias)"
    }

    # Alias
    $newAliases = $script:txtAliases.Text -split ',' |
                  ForEach-Object { $_.Trim() } | Where-Object { $_ }
    if (($newAliases -join ",") -ne ($orig.Aliases -join ",")) {
        $primarySmtp = if ($params.PrimarySmtpAddress) { $params.PrimarySmtpAddress } else { $orig.SMTP }
        $params.EmailAddresses = @("smtp:$primarySmtp") + ($newAliases | ForEach-Object { "smtp:$_" })
        $changes += "Alias"
    }

    if ($changes.Count -eq 0) {
        Show-MsgBox "Aucune modification detectee." "Information" "Information"
        return
    }

    $confirm = Show-MsgBox ("Modifications a appliquer :`n`n" + ($changes -join "`n") + "`n`nConfirmer ?") "Confirmation" "Question" "YesNo"
    if ($confirm -ne "Yes") { return }

    try {
        Set-UIBusy $true "Enregistrement..."
        Set-DynamicDistributionGroup @params
        Write-Log "DDL '$($orig.Name)' mise a jour : $($changes -join ', ')" "SUCCESS"
        Set-ModifiedState $false
        Show-MsgBox "Modifications enregistrees avec succes." "Succes" "Information"
        Get-AllDDLs
    } catch {
        Write-Log "Erreur modification : $($_.Exception.Message)" "ERROR"
        Show-MsgBox "Erreur : $($_.Exception.Message)" "Erreur" "Error"
    } finally {
        Set-UIBusy $false
    }
}

# ================================================================
#  SUPPRESSION
# ================================================================
function Remove-SelectedDDL {
    $selected = $script:lvDDL.SelectedItems
    if ($selected.Count -eq 0) {
        Show-MsgBox "Selectionnez une liste a supprimer." "Avertissement" "Warning"
        return
    }
    $name    = $selected[0].Text
    $confirm = Show-MsgBox "Supprimer definitivement '$name' ?`n`nCette action est IRREVERSIBLE." "Confirmation de suppression" "Warning" "YesNo"
    if ($confirm -ne "Yes") { return }

    try {
        Set-UIBusy $true "Suppression en cours..."
        Remove-DynamicDistributionGroup -Identity $name -Confirm:$false -ErrorAction Stop
        Write-Log "DDL '$name' supprimee." "SUCCESS"
        Show-MsgBox "Liste '$name' supprimee avec succes." "Succes" "Information"
        $script:panelDetails.Visible = $false
        $script:SelectedGroup        = $null
        Get-AllDDLs
    } catch {
        Write-Log "Erreur suppression '$name' : $($_.Exception.Message)" "ERROR"
        Show-MsgBox "Erreur suppression : $($_.Exception.Message)" "Erreur" "Error"
    } finally {
        Set-UIBusy $false
    }
}

# ================================================================
#  EXPORT EXCEL
# ================================================================
function Export-ToWorksheet {
    param(
        $Data, $Worksheet, $ExcelApp, [string]$SheetTitle = ""
    )
    if (-not $Data -or @($Data).Count -eq 0) { return }

    $ExcelApp.ScreenUpdating = $false
    $ExcelApp.Calculation    = -4135
    $ExcelApp.EnableEvents   = $false

    $props    = @($Data)[0].PSObject.Properties.Name
    $nCols    = $props.Count
    $nRows    = @($Data).Count
    $startRow = 1

    if ($SheetTitle) {
        $Worksheet.Cells.Item(1,1).Value2    = $SheetTitle
        $Worksheet.Cells.Item(1,1).Font.Bold = $true
        $Worksheet.Cells.Item(1,1).Font.Size = 13
        $startRow = 2
    }

    for ($c = 0; $c -lt $nCols; $c++) {
        $cell = $Worksheet.Cells.Item($startRow, $c+1)
        $cell.Value2         = $props[$c]
        $cell.Font.Bold      = $true
        $cell.Interior.Color = 0x2E75B6
        $cell.Font.Color     = 0xFFFFFF
    }

    $hRange = $Worksheet.Range($Worksheet.Cells.Item($startRow,1), $Worksheet.Cells.Item($startRow,$nCols))
    $hRange.AutoFilter() | Out-Null
    $startRow++

    # Ecriture par tableau (bien plus rapide et evite les erreurs de type unitaires)
    $dataArray = [System.Object[,]]::new($nRows, $nCols)
    for ($r = 0; $r -lt $nRows; $r++) {
        $item = @($Data)[$r]
        for ($c = 0; $c -lt $nCols; $c++) {
            $v = $item.($props[$c])
            $dataArray[$r, $c] = if ($null -eq $v) { "" } else { [string]$v }
        }
    }
    $dataRange = $Worksheet.Range(
        $Worksheet.Cells.Item($startRow, 1),
        $Worksheet.Cells.Item($startRow + $nRows - 1, $nCols)
    )
    $dataRange.Value2 = $dataArray

    # Couleurs alternees (lignes paires)
    for ($r = 0; $r -lt $nRows; $r++) {
        if ($r % 2 -eq 1) {
            $Worksheet.Range(
                $Worksheet.Cells.Item($startRow + $r, 1),
                $Worksheet.Cells.Item($startRow + $r, $nCols)
            ).Interior.Color = 0xDDE6F1
        }
    }

    $Worksheet.Range(
        $Worksheet.Cells.Item($startRow-1, 1),
        $Worksheet.Cells.Item($startRow + $nRows - 1, $nCols)
    ).Borders.LineStyle = 1

    $Worksheet.UsedRange.EntireColumn.AutoFit() | Out-Null

    $ExcelApp.ScreenUpdating = $true
    $ExcelApp.Calculation    = -4105
    $ExcelApp.EnableEvents   = $true
}

function Start-ExcelExport {
    # Listes cochees
    $checkedNames = @($script:lvDDL.Items | Where-Object { $_.Checked } | ForEach-Object { $_.Text })

    if ($checkedNames.Count -eq 0) {
        Show-MsgBox "Cochez au moins une liste pour l'export." "Export" "Warning"
        return
    }

    $DDLsToExport = @($script:AllDDLs | Where-Object { $checkedNames -contains $_.DisplayName })

    if ($DDLsToExport.Count -eq 0) {
        Show-MsgBox "Aucune liste correspondante. Verifiez la selection." "Export" "Warning"
        return
    }

    # Choix du fichier de destination
    $saveDialog = New-Object Windows.Forms.SaveFileDialog
    $saveDialog.Title      = "Enregistrer l'export Excel"
    $saveDialog.Filter     = "Fichiers Excel (*.xlsx)|*.xlsx"
    $saveDialog.FileName   = "Export_DDL_{0}.xlsx" -f (Get-Date -Format "yyyyMMdd_HHmm")
    $saveDialog.InitialDirectory = [Environment]::GetFolderPath("Desktop")

    if ($saveDialog.ShowDialog() -ne "OK") { return }
    $ExportPath = $saveDialog.FileName

    # Export
    try {
        Set-UIBusy $true "Collecte des membres - 0/$($DDLsToExport.Count)..."
        Write-Log "Debut export Excel : $($DDLsToExport.Count) liste(s)..." "INFO"

        $Today   = Get-Date -Format "dd/MM/yyyy HH:mm"
        $Summary = New-Object System.Collections.Generic.List[object]
        $Detail  = New-Object System.Collections.Generic.List[object]
        $Errors  = New-Object System.Collections.Generic.List[string]

        $i = 0
        foreach ($ddl in $DDLsToExport) {
            $i++
            $pct = [int](($i / $DDLsToExport.Count) * 100)
            Set-UIBusy $true "[$i/$($DDLsToExport.Count)] Collecte : $($ddl.DisplayName)" $pct

            $members = @()
            $attempts = 0
            do {
                $attempts++
                try {
                    $members = @(Get-Recipient -RecipientPreviewFilter $ddl.RecipientFilter -ResultSize Unlimited -ErrorAction Stop)
                    break
                } catch {
                    if ($attempts -ge 2) {
                        $errMsg = "ERREUR [$($ddl.DisplayName)] : $($_.Exception.Message)"
                        Write-Log $errMsg "ERROR"
                        $Errors.Add($errMsg)
                    } else {
                        Start-Sleep -Seconds 2
                    }
                }
            } while ($attempts -lt 2)

            $hadError   = $Errors | Where-Object { $_ -like "*[$($ddl.DisplayName)]*" }
            $statusNote = if ($hadError) { "ERREUR (membres incomplets)" } else { "OK" }

            # Cast explicite en string pour eviter les erreurs de type COM/Exchange
            $ddlName   = [string]$ddl.DisplayName
            $ddlSmtp   = [string]$ddl.PrimarySmtpAddress
            $ddlNotes  = if ($ddl.Notes) { [string]$ddl.Notes } else { "" }
            $ddlFilter = [string]($ddl.RecipientFilter -replace "`r`n"," " -replace "`n"," ")
            $ddlAcces  = if ($ddl.RequireSenderAuthenticationEnabled -eq $false) { "Interne + Externe" } else { "Interne" }

            $Summary.Add([PSCustomObject]@{
                "Nom"             = $ddlName
                "Adresse SMTP"    = $ddlSmtp
                "Description"     = $ddlNotes
                "Nb membres"      = [int]$members.Count
                "Statut collecte" = [string]$statusNote
                "Acces"           = [string]$ddlAcces
                "Filtre"          = $ddlFilter
                "Date export"     = [string]$Today
            })

            if ($members.Count -gt 0) {
                $first = $true
                foreach ($m in $members) {
                    $Detail.Add([PSCustomObject]@{
                        "Liste"            = if ($first) { $ddlName } else { "" }
                        "Membre"           = [string]$m.DisplayName
                        "Email"            = [string]$m.PrimarySmtpAddress
                        "Fonction"         = if ($m.Title)            { [string]$m.Title }            else { "" }
                        "Bureau"           = if ($m.Office)           { [string]$m.Office }           else { "" }
                        "Type"             = if ($m.RecipientType)    { [string]$m.RecipientType }    else { "" }
                        "CustomAttribute3" = if ($m.CustomAttribute3) { [string]$m.CustomAttribute3 } else { "" }
                        "CustomAttribute8" = if ($m.CustomAttribute8) { [string]$m.CustomAttribute8 } else { "" }
                    })
                    $first = $false
                }
            } else {
                $Detail.Add([PSCustomObject]@{
                    "Liste"            = $ddlName
                    "Membre"           = if ($hadError) { "(erreur de collecte)" } else { "(aucun membre)" }
                    "Email"            = ""
                    "Fonction"         = ""
                    "Bureau"           = ""
                    "Type"             = ""
                    "CustomAttribute3" = ""
                    "CustomAttribute8" = ""
                })
            }
        }

        Set-UIBusy $true "Generation du fichier Excel..." 99

        # Excel COM
        try { $xl = New-Object -ComObject Excel.Application }
        catch { throw "Microsoft Excel n'est pas installe ou accessible." }

        $xl.Visible       = $false
        $xl.DisplayAlerts = $false
        $wb  = $xl.Workbooks.Add()
        $ws1 = $wb.Worksheets.Item(1); $ws1.Name = "Synthese DDL"
        Export-ToWorksheet -Data $Summary -Worksheet $ws1 -ExcelApp $xl -SheetTitle "Synthese des listes de distribution dynamiques"

        $ws2 = $wb.Worksheets.Add(); $ws2.Name = "Membres DDL"
        Export-ToWorksheet -Data $Detail -Worksheet $ws2 -ExcelApp $xl -SheetTitle "Detail des membres"

        $ws1.Activate()
        $wb.SaveAs($ExportPath, 51)
        $wb.Close($true)
        $xl.Quit()

        foreach ($obj in @($ws2, $ws1, $wb, $xl)) {
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null } catch {}
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()

        Write-Log "Export termine : $ExportPath ($($DDLsToExport.Count) liste(s))" "SUCCESS"
        if ($Errors.Count -gt 0) { Write-Log "$($Errors.Count) erreur(s) lors de la collecte." "WARNING" }

        $openFile = Show-MsgBox "Export termine !`n$($DDLsToExport.Count) liste(s) exportee(s).`n`nOuvrir le fichier ?" "Succes" "Information" "YesNo"
        if ($openFile -eq "Yes") { Invoke-Item $ExportPath }

    } catch {
        Write-Log "Erreur export Excel : $($_.Exception.Message)" "ERROR"
        Show-MsgBox "Erreur export : $($_.Exception.Message)" "Erreur" "Error"
    } finally {
        Set-UIBusy $false
    }
}

# ================================================================
#  GESTION ETAT UI
# ================================================================
function Set-UIBusy {
    param([bool]$Busy, [string]$Message = "", [int]$Pct = -1)
    if ($Busy) {
        $script:progressBar.Style   = if ($Pct -ge 0) { "Continuous" } else { "Marquee" }
        if ($Pct -ge 0) { $script:progressBar.Value = [Math]::Min(100, $Pct) }
        $script:progressBar.Visible = $true
        $script:lblProgress.Text    = $Message
        $script:mainForm.Cursor     = [Windows.Forms.Cursors]::WaitCursor
    } else {
        $script:progressBar.Visible = $false
        $script:lblProgress.Text    = ""
        $script:mainForm.Cursor     = [Windows.Forms.Cursors]::Default
        $script:progressBar.Value   = 0
    }
    [System.Windows.Forms.Application]::DoEvents()
}

# ================================================================
#  CONSTRUCTION DU FORMULAIRE PRINCIPAL
# ================================================================

# --- Formulaire principal ---
$script:mainForm               = New-Object Windows.Forms.Form
$script:mainForm.Text          = "Gestionnaire DDL - Exchange Online"
$script:mainForm.Size          = New-Object Drawing.Size(1200, 950)
$script:mainForm.StartPosition = "CenterScreen"
$script:mainForm.MinimumSize   = New-Object Drawing.Size(1000, 750)
$script:mainForm.Font          = $FONT_DEFAULT
$script:mainForm.BackColor     = $CLR_BG

# Regle WinForms : les controles Dock=Bottom/Fill sont ajoutes AVANT les Top
# Ordre d'ajout au mainForm : StatusStrip (Bottom) -> Fill panel -> Header (Top)

# 1) StatusStrip - Bottom
$statusStrip           = New-Object Windows.Forms.StatusStrip
$script:lblStatus      = New-Object Windows.Forms.ToolStripStatusLabel
$script:lblStatus.Text = "  Non connecte"
$statusStrip.Items.Add($script:lblStatus) | Out-Null
$script:mainForm.Controls.Add($statusStrip)

# 2) Panel principal Fill
$pMain      = New-Object Windows.Forms.Panel
$pMain.Dock = "Fill"
$script:mainForm.Controls.Add($pMain)

# 3) Header Top - ajoute EN DERNIER sur mainForm pour s'afficher en haut
$pHeader           = New-Object Windows.Forms.Panel
$pHeader.Dock      = "Top"
$pHeader.Height    = 62
$pHeader.BackColor = $CLR_HEADER
$script:mainForm.Controls.Add($pHeader)

$lblTitle           = New-Object Windows.Forms.Label
$lblTitle.Text      = "   Gestionnaire de Listes de Distribution Dynamiques"
$lblTitle.Font      = $FONT_TITLE
$lblTitle.ForeColor = $CLR_WHITE
$lblTitle.Dock      = "Fill"
$lblTitle.TextAlign = "MiddleLeft"
$pHeader.Controls.Add($lblTitle)

# --- Contenu de pMain ---
# Regle : dans pMain, ajouter Fill (SplitContainer) EN PREMIER,
# puis les Top (toolbar, separateur) EN DERNIER

# Timer pour les compteurs membres (cree avant son utilisation)
$script:CountTimer          = New-Object Windows.Forms.Timer
$script:CountTimer.Interval = 1500

# 4) SplitContainer - Fill
$split             = New-Object Windows.Forms.SplitContainer
$split.Dock        = "Fill"
$split.Orientation = "Vertical"
$pMain.Controls.Add($split)

# SplitterDistance apres chargement (taille reelle connue)
$script:mainForm.Add_Load({
    try {
        $w = $script:mainForm.ClientSize.Width
        $split.Panel1MinSize    = 300
        $split.Panel2MinSize    = 280
        $split.SplitterDistance = [Math]::Max(300, [int]($w * 0.50))
    } catch {}
})

# 5) Separateur - Top (ajoute apres Fill)
$sep           = New-Object Windows.Forms.Panel
$sep.Dock      = "Top"
$sep.Height    = 2
$sep.BackColor = $CLR_BLUE
$pMain.Controls.Add($sep)

# 6) Toolbar - Top (ajoutee en dernier = affichee tout en haut de pMain)
$pToolbar           = New-Object Windows.Forms.Panel
$pToolbar.Dock      = "Top"
$pToolbar.Height    = 54
$pToolbar.BackColor = $CLR_PANEL
$pMain.Controls.Add($pToolbar)

# --- Contenu Toolbar ---
$btnConnect = New-StyledButton "Se connecter" 8 10 160 34 $CLR_BLUE_DARK
$pToolbar.Controls.Add($btnConnect)

$btnRefresh = New-StyledButton "Rafraichir" 176 10 120 34 $CLR_BLUE
$btnRefresh.Enabled = $false
$pToolbar.Controls.Add($btnRefresh)

$btnNew = New-StyledButton "+ Nouvelle liste" 304 10 150 34 $CLR_GREEN
$btnNew.Enabled = $false
$pToolbar.Controls.Add($btnNew)

$btnDelete = New-StyledButton "Supprimer" 462 10 120 34 $CLR_RED
$btnDelete.Enabled = $false
$pToolbar.Controls.Add($btnDelete)

$btnExport = New-StyledButton "Exporter Excel" 590 10 150 34 ([Drawing.Color]::FromArgb(70,130,50))
$btnExport.Enabled = $false
$pToolbar.Controls.Add($btnExport)

$lblSrch          = New-Object Windows.Forms.Label
$lblSrch.Text     = "Recherche :"
$lblSrch.Location = New-Object Drawing.Point(760, 18)
$lblSrch.Size     = New-Object Drawing.Size(80, 22)
$pToolbar.Controls.Add($lblSrch)

$script:txtSearch           = New-Object Windows.Forms.TextBox
$script:txtSearch.Location  = New-Object Drawing.Point(842, 14)
$script:txtSearch.Size      = New-Object Drawing.Size(240, 26)
$script:txtSearch.Text      = "Filtrer..."
$script:txtSearch.ForeColor = [Drawing.Color]::Gray
$pToolbar.Controls.Add($script:txtSearch)

# --- Panel gauche du SplitContainer ---
$pLeft = $split.Panel1

# Barre de boutons cocher/decocher - Bottom (ajout avant Fill)
$pListActions           = New-Object Windows.Forms.Panel
$pListActions.Dock      = "Bottom"
$pListActions.Height    = 42
$pListActions.BackColor = $CLR_PANEL
$pLeft.Controls.Add($pListActions)

$btnSelectAll   = New-StyledButton "Tout cocher"   6  6 120 30 $CLR_GREEN  $CLR_WHITE $FONT_SMALL
$btnUnselectAll = New-StyledButton "Tout decocher" 132 6 130 30 $CLR_ORANGE $CLR_WHITE $FONT_SMALL
$pListActions.Controls.Add($btnSelectAll)
$pListActions.Controls.Add($btnUnselectAll)

# ListView - Fill (ajout apres Bottom)
$script:lvDDL               = New-Object Windows.Forms.ListView
$script:lvDDL.Dock          = "Fill"
$script:lvDDL.View          = "Details"
$script:lvDDL.CheckBoxes    = $true
$script:lvDDL.FullRowSelect = $true
$script:lvDDL.GridLines     = $true
$script:lvDDL.MultiSelect   = $false
$script:lvDDL.BackColor     = $CLR_WHITE
[void]$script:lvDDL.Columns.Add("Nom affiche",  230)
[void]$script:lvDDL.Columns.Add("Adresse SMTP", 220)
[void]$script:lvDDL.Columns.Add("Description",  200)
[void]$script:lvDDL.Columns.Add("Membres",       70)
$pLeft.Controls.Add($script:lvDDL)

# --- Panel droit du SplitContainer ---
$pRight           = $split.Panel2
$pRight.BackColor = $CLR_BG

# Zone log - Bottom (ajout avant Fill)
$pLog           = New-Object Windows.Forms.Panel
$pLog.Dock      = "Bottom"
$pLog.Height    = 175
$pLog.BackColor = $CLR_BG
$pRight.Controls.Add($pLog)

# Dans pLog : Fill d'abord, puis Top labels
$script:txtLog           = New-Object Windows.Forms.RichTextBox
$script:txtLog.Dock      = "Fill"
$script:txtLog.ReadOnly  = $true
$script:txtLog.BackColor = $CLR_LOG_BG
$script:txtLog.ForeColor = [Drawing.Color]::FromArgb(200,200,200)
$script:txtLog.Font      = $FONT_CODE
$script:txtLog.WordWrap  = $false
$script:txtLog.DetectUrls= $false
$script:txtLog.ScrollBars= "Vertical"
$pLog.Controls.Add($script:txtLog)

$script:progressBar         = New-Object Windows.Forms.ProgressBar
$script:progressBar.Dock    = "Top"
$script:progressBar.Height  = 14
$script:progressBar.Minimum = 0
$script:progressBar.Maximum = 100
$script:progressBar.Visible = $false
$pLog.Controls.Add($script:progressBar)

$script:lblProgress           = New-Object Windows.Forms.Label
$script:lblProgress.Dock      = "Top"
$script:lblProgress.Height    = 18
$script:lblProgress.Font      = $FONT_SMALL
$script:lblProgress.ForeColor = $CLR_BLUE
$script:lblProgress.Text      = ""
$pLog.Controls.Add($script:lblProgress)

$lblLog       = New-Object Windows.Forms.Label
$lblLog.Text  = "Journal des operations :"
$lblLog.Dock  = "Top"
$lblLog.Height= 22
$lblLog.Font  = $FONT_BOLD
$pLog.Controls.Add($lblLog)

# ================================================================
# PANNEAU DETAILS / MODIFICATION - panneau droit
# ================================================================
$script:isModified    = $false
$script:Snapshot      = @{}

$script:panelDetails            = New-Object Windows.Forms.Panel
$script:panelDetails.Dock       = "Fill"
$script:panelDetails.BackColor  = $CLR_BG
$script:panelDetails.AutoScroll = $true
$script:panelDetails.Visible    = $false
$pRight.Controls.Add($script:panelDetails)

# --- Header du panneau ---
$pDetHeader           = New-Object Windows.Forms.Panel
$pDetHeader.Dock      = "Top"
$pDetHeader.Height    = 38
$pDetHeader.BackColor = $CLR_BLUE_DARK
$script:panelDetails.Controls.Add($pDetHeader)

$lblDetTitle           = New-Object Windows.Forms.Label
$lblDetTitle.Text      = "  Details et modification"
$lblDetTitle.Font      = $FONT_BOLD
$lblDetTitle.ForeColor = $CLR_WHITE
$lblDetTitle.Dock      = "Fill"
$lblDetTitle.TextAlign = "MiddleLeft"
$pDetHeader.Controls.Add($lblDetTitle)

# Indicateur "modifie"
$script:lblModified           = New-Object Windows.Forms.Label
$script:lblModified.Text      = "  ● Modifications non enregistrees"
$script:lblModified.Font      = New-Object Drawing.Font("Segoe UI", 8, [Drawing.FontStyle]::Italic)
$script:lblModified.ForeColor = [Drawing.Color]::FromArgb(255, 220, 80)
$script:lblModified.Dock      = "Right"
$script:lblModified.Width     = 240
$script:lblModified.TextAlign = "MiddleRight"
$script:lblModified.Visible   = $false
$pDetHeader.Controls.Add($script:lblModified)

# --- Barre boutons bas ---
$pDetFooter           = New-Object Windows.Forms.Panel
$pDetFooter.Dock      = "Bottom"
$pDetFooter.Height    = 50
$pDetFooter.BackColor = $CLR_PANEL
$script:panelDetails.Controls.Add($pDetFooter)

$script:btnCancel = New-StyledButton "Annuler" 10 8 120 34 $CLR_ORANGE
$script:btnCancel.Enabled = $false
$pDetFooter.Controls.Add($script:btnCancel)

$script:btnSave = New-StyledButton "Enregistrer" 140 8 140 34 $CLR_BLUE
$pDetFooter.Controls.Add($script:btnSave)

# --- Zone de contenu scrollable ---
$pDetBody           = New-Object Windows.Forms.Panel
$pDetBody.Dock      = "Fill"
$pDetBody.AutoScroll= $true
$pDetBody.BackColor = $CLR_BG
$pDetBody.Padding   = New-Object Windows.Forms.Padding(12, 10, 12, 10)
$script:panelDetails.Controls.Add($pDetBody)

# Helper : ligne label + champ
function Add-DetailRow {
    param($Parent, $Label, $Control, [ref]$Y, $LabelWidth = 150)
    $lbl = New-Label $Label 0 $Y.Value $LabelWidth $FONT_BOLD
    $Parent.Controls.Add($lbl)
    $Control.Location = New-Object Drawing.Point(($LabelWidth + 8), $Y.Value)
    $Parent.Controls.Add($Control)
}

# Helper : separateur de section
function Add-SectionSep {
    param($Parent, $Text, [ref]$Y)
    $sep           = New-Object Windows.Forms.Label
    $sep.Text      = "  $Text"
    $sep.Location  = New-Object Drawing.Point(0, ($Y.Value + 4))
    $sep.Size      = New-Object Drawing.Size(580, 22)
    $sep.Font      = New-Object Drawing.Font("Segoe UI", 8, [Drawing.FontStyle]::Bold)
    $sep.ForeColor = $CLR_WHITE
    $sep.BackColor = $CLR_BLUE
    $sep.TextAlign = "MiddleLeft"
    $Parent.Controls.Add($sep)
    $Y.Value += 30
}

$yRef = [ref]8
$fw   = 390   # largeur champ

# === SECTION IDENTITE ===
Add-SectionSep $pDetBody "IDENTITE" $yRef

$script:txtName = New-TextBox 0 0 $fw
$Add_ChangeModified = { Set-ModifiedState $true }
$script:txtName.Add_TextChanged($Add_ChangeModified)
Add-DetailRow $pDetBody "Nom :" $script:txtName $yRef
$yRef.Value += 34

$script:txtDisplayName = New-TextBox 0 0 $fw
$script:txtDisplayName.Add_TextChanged($Add_ChangeModified)
Add-DetailRow $pDetBody "Nom d'affichage :" $script:txtDisplayName $yRef
$yRef.Value += 34

# === SECTION MESSAGERIE ===
Add-SectionSep $pDetBody "MESSAGERIE" $yRef

$script:txtSmtp = New-TextBox 0 0 $fw
$script:txtSmtp.Add_TextChanged($Add_ChangeModified)
Add-DetailRow $pDetBody "Adresse SMTP :" $script:txtSmtp $yRef
$yRef.Value += 34

$script:txtAliases = New-TextBox 0 0 $fw
$script:txtAliases.Add_TextChanged($Add_ChangeModified)
$script:txtAliases.Font = $FONT_SMALL
Add-DetailRow $pDetBody "Alias (virgules) :" $script:txtAliases $yRef
$yRef.Value += 34

# === SECTION DESCRIPTION ===
Add-SectionSep $pDetBody "DESCRIPTION" $yRef

$script:txtNotes = New-TextBox 0 0 $fw 80 -Multiline
$script:txtNotes.Add_TextChanged($Add_ChangeModified)
Add-DetailRow $pDetBody "Description :" $script:txtNotes $yRef
$yRef.Value += 90

# === SECTION FILTRE ===
Add-SectionSep $pDetBody "FILTRE DES DESTINATAIRES" $yRef

# Bouton tester + editer sur la meme ligne
$pFilterBtns          = New-Object Windows.Forms.Panel
$pFilterBtns.Location = New-Object Drawing.Point(0, $yRef.Value)
$pFilterBtns.Size     = New-Object Drawing.Size(580, 32)
$pDetBody.Controls.Add($pFilterBtns)

$btnEditFilter  = New-StyledButton "Editer le filtre"  0  0 150 30 $CLR_BLUE_DARK
$btnTestFilter  = New-StyledButton "Tester le filtre" 158  0 150 30 ([Drawing.Color]::FromArgb(100,60,160))
$pFilterBtns.Controls.Add($btnEditFilter)
$pFilterBtns.Controls.Add($btnTestFilter)
$yRef.Value += 38

$script:txtFilter           = New-TextBox 0 $yRef.Value ($fw + 158) 100 -Multiline -ReadOnly -Font $FONT_CODE
$script:txtFilter.BackColor = [Drawing.Color]::FromArgb(30, 30, 30)
$script:txtFilter.ForeColor = [Drawing.Color]::FromArgb(180, 230, 180)
$pDetBody.Controls.Add($script:txtFilter)
$yRef.Value += 108

# ================================================================
#  EVENTS
# ================================================================

# Timer - mise a jour compteurs membres en arriere-plan
$script:CountTimer.Add_Tick({
    $updated = $false
    foreach ($item in $script:lvDDL.Items) {
        $n = $item.Text
        if ($script:MemberCounts.ContainsKey($n) -and $null -ne $script:MemberCounts[$n]) {
            $val = "$($script:MemberCounts[$n])"
            if ($item.SubItems[3].Text -ne $val) { $item.SubItems[3].Text = $val; $updated = $true }
        }
    }
    if ($updated) { Update-StatusBar }
    $pending = ($script:lvDDL.Items | Where-Object { $_.SubItems[3].Text -eq "..." } | Measure-Object).Count
    if ($pending -eq 0) { $script:CountTimer.Stop() }
})

# Bouton Connexion
$btnConnect.Add_Click({
    $btnConnect.Enabled = $false
    $btnConnect.Text    = "Connexion..."
    [System.Windows.Forms.Application]::DoEvents()
    try {
        if (-not (Initialize-ExchangeModule)) {
            $btnConnect.Enabled = $true
            $btnConnect.Text    = "Se connecter"
            return
        }
        # Connect-ExchangeOnline affiche sa propre fenetre de login - doit rester dans le thread UI
        if (Connect-ExchangeSession) {
            $btnConnect.BackColor = $CLR_GREEN
            $btnConnect.Text      = "Connecte"
            $btnRefresh.Enabled   = $true
            $btnNew.Enabled       = $true
            $btnDelete.Enabled    = $true
            $btnExport.Enabled    = $true
            $script:IsConnected   = $true
            $script:lblStatus.Text = "  Connecte a Exchange Online"
            Get-AllDDLs
        } else {
            $btnConnect.Enabled = $true
            $btnConnect.Text    = "Se connecter"
        }
    } catch {
        Write-Log "Erreur connexion : $($_.Exception.Message)" "ERROR"
        $btnConnect.Enabled = $true
        $btnConnect.Text    = "Se connecter"
    }
})

# Bouton Rafraichir
$btnRefresh.Add_Click({
    if ($script:IsConnected) { Get-AllDDLs }
})

# Bouton Nouvelle liste
$btnNew.Add_Click({
    if (-not (Test-ExchangeSession)) {
        Show-MsgBox "Veuillez d'abord vous connecter a Exchange Online." "Connexion requise" "Warning"
        return
    }
    Show-CreateForm
})

# Bouton Supprimer
$btnDelete.Add_Click({ Remove-SelectedDDL })

# Bouton Exporter Excel
$btnExport.Add_Click({ Start-ExcelExport })

# Tout cocher
$btnSelectAll.Add_Click({
    $script:lvDDL.BeginUpdate()
    foreach ($i in $script:lvDDL.Items) { $i.Checked = $true }
    $script:lvDDL.EndUpdate()
    Update-StatusBar
})

# Tout decocher
$btnUnselectAll.Add_Click({
    $script:lvDDL.BeginUpdate()
    foreach ($i in $script:lvDDL.Items) { $i.Checked = $false }
    $script:lvDDL.EndUpdate()
    Update-StatusBar
})

# Selection dans ListView => charger details a droite
$script:lvDDL.Add_SelectedIndexChanged({ Load-GroupDetails })
$script:lvDDL.Add_ItemChecked({ Update-StatusBar })

# Barre de recherche - placeholder
$script:txtSearch.Add_Enter({
    if ($script:txtSearch.ForeColor -eq [Drawing.Color]::Gray) {
        $script:txtSearch.Text      = ""
        $script:txtSearch.ForeColor = [Drawing.Color]::Black
    }
})
$script:txtSearch.Add_Leave({
    if ($script:txtSearch.Text -eq "") {
        $script:txtSearch.ForeColor = [Drawing.Color]::Gray
        $script:txtSearch.Text      = "Filtrer..."
    }
})
$script:txtSearch.Add_TextChanged({
    if ($script:txtSearch.ForeColor -ne [Drawing.Color]::Gray) { Refresh-ListView }
})

# Editeur de filtre (panneau details)
$btnEditFilter.Add_Click({
    $nf = Show-FilterEditor -InitialFilter $script:txtFilter.Text
    if ($null -ne $nf) {
        $script:txtFilter.Text = $nf
        Set-ModifiedState $true
    }
})

# Tester le filtre rapidement
$btnTestFilter.Add_Click({
    if ([string]::IsNullOrWhiteSpace($script:txtFilter.Text)) {
        Show-MsgBox "Aucun filtre saisi." "Test filtre" "Warning"
        return
    }
    Set-UIBusy $true "Test du filtre en cours..."
    try {
        $res = Test-Filter -Filter $script:txtFilter.Text
        $ico = if ($res.IsValid) { "Information" } else { "Error" }
        $msg = $res.Message
        if ($res.IsValid -and $res.Count -gt 0) {
            $msg += "`n`nExemples :`n"
            $res.Recipients | Select-Object -First 6 | ForEach-Object {
                $msg += "  $($_.DisplayName) <$($_.PrimarySmtpAddress)>`n"
            }
        }
        Show-MsgBox $msg "Resultat du test" $ico
    } finally {
        Set-UIBusy $false
    }
})

# Annuler - restaurer le snapshot
$script:btnCancel.Add_Click({
    if (-not $script:Snapshot -or $script:Snapshot.Count -eq 0) { return }
    $r = Show-MsgBox "Restaurer les valeurs d'origine et annuler toutes les modifications ?" "Annuler les modifications" "Question" "YesNo"
    if ($r -ne "Yes") { return }
    $script:txtName.Text        = $script:Snapshot.Name
    $script:txtDisplayName.Text = $script:Snapshot.DisplayName
    $script:txtSmtp.Text        = $script:Snapshot.SMTP
    $script:txtAliases.Text     = $script:Snapshot.Aliases
    $script:txtNotes.Text       = $script:Snapshot.Notes
    $script:txtFilter.Text      = $script:Snapshot.Filter
    Set-ModifiedState $false
    Write-Log "Modifications annulees - valeurs d'origine restaurees." "INFO"
})

# Enregistrer les modifications
$script:btnSave.Add_Click({ Save-Modifications })

# Fermeture propre
$script:mainForm.Add_FormClosing({
    Stop-MemberCountBackground
    try {
        if (Test-ExchangeSession) {
            Write-Log "Deconnexion d'Exchange Online..." "INFO"
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
        }
    } catch {}
})

# ================================================================
#  LANCEMENT
# ================================================================
Write-Log "Application demarree. Cliquez sur 'Se connecter' pour commencer." "INFO"
$script:mainForm.Add_Shown({ $script:mainForm.Activate() })
[void]$script:mainForm.ShowDialog()
