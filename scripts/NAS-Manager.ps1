<#
.SYNOPSIS
    Gestion des droits NAS - attribution des groupes AD au format g_site_profil (interface WPF).
 

 
.PARAMETER Demo
    Force le mode démo (données fictives, aucune modification de l'AD).
 
.PARAMETER DomainController
    (alias : Server) Force un contrôleur de domaine précis, essayé avant le DC local.
 
.NOTES
    Prérequis : Windows PowerShell 5.1+, module RSAT ActiveDirectory, droits de délégation sur les groupes g_*.
    Les groupes doivent exister dans l'AD : ils ne sont PAS créés par l'outil (un groupe absent est signalé en erreur).
    Enregistrer ce fichier en UTF-8 avec BOM (accents).
#>
[CmdletBinding()]
param(
    [switch]$Demo,
    [Alias('Server')][string]$DomainController
)
 
# --- WPF exige un thread STA -------------------------------------------------------------------
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    $a = @('-STA', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    if ($Demo) { $a += '-Demo' }
    if ($DomainController) { $a += '-DomainController'; $a += "`"$DomainController`"" }
    Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $a -WindowStyle Hidden
    exit
}
 
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
 
if (-not ('NasUserItem' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Text;
 
public class NasUserItem : INotifyPropertyChanged {
    public string Name { get; set; }
    public string Sam { get; set; }
    public string Dept { get; set; }
    private bool _sel;
    public bool IsSelected { get { return _sel; } set { _sel = value; if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("IsSelected")); } }
    public event PropertyChangedEventHandler PropertyChanged;
}
public class NasMemberItem : INotifyPropertyChanged {
    public string UserLabel { get; set; }
    public string Sam { get; set; }
    public string Group { get; set; }
    private bool _sel;
    public bool IsSelected { get { return _sel; } set { _sel = value; if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("IsSelected")); } }
    public event PropertyChangedEventHandler PropertyChanged;
}
 
public class NasSuggestion {
    public string Name { get; set; }
    public double Score { get; set; }
    public string Label { get { return string.Format("{0}   ({1:0} %)", Name, Math.Min(1.0, Score) * 100); } }
}
 
// Ligne "groupe cible" : état de vérification AD + suggestion éventuellement retenue par l'opérateur.
public class NasGroupItem : INotifyPropertyChanged {
    public string Target { get; set; }
    public string ActualName { get; set; }
    public bool Found { get; set; }
    public NasSuggestion[] Suggestions { get; set; }
    private NasSuggestion _chosen;
    private bool _inc = true;
 
    public NasSuggestion Chosen { get { return _chosen; } set { _chosen = value; NotifyAll(); if (Changed != null) Changed(this, EventArgs.Empty); } }
    public bool UserInclude { get { return _inc; } set { _inc = value; } }
    public bool Include { get { return _inc && Resolved != null; } set { _inc = value; NotifyAll(); if (Changed != null) Changed(this, EventArgs.Empty); } }
    public string Resolved { get { if (Found) return ActualName; return _chosen != null ? _chosen.Name : null; } }
    public bool Usable { get { return Resolved != null; } }
    public bool ShowCombo { get { return !Found && Suggestions != null && Suggestions.Length > 0; } }
    public string State { get { return Found ? "OK" : (_chosen != null ? "FIXED" : "MISSING"); } }
    public string Display { get { return Resolved ?? Target; } }
    public string Detail {
        get {
            if (Found) return "Existe dans l'AD";
            if (_chosen != null) return "Remplace " + Target + " (introuvable) - suggestion retenue manuellement";
            if (ShowCombo) return "Introuvable dans l'AD - " + Suggestions.Length + " suggestion(s) proche(s), à choisir à droite";
            return "Introuvable dans l'AD - aucune suggestion proche (groupe à créer au préalable)";
        }
    }
    public event PropertyChangedEventHandler PropertyChanged;
    public event EventHandler Changed;
    private void NotifyAll() {
        if (PropertyChanged == null) return;
        foreach (string n in new string[] { "Chosen", "Include", "Resolved", "Usable", "State", "Display", "Detail" })
            PropertyChanged(this, new PropertyChangedEventArgs(n));
    }
}
 
// Ligne de pré-contrôle / d'audit NAS.
public class NasCheckItem {
    public string Level { get; set; }     // OK | WARN | ERR | INFO
    public string Scope { get; set; }
    public string Message { get; set; }
    public string Key { get; set; }       // clé du modèle (dossier) concernée : sert à la correction ciblée
}
 
// Rapprochement flou de noms de groupes g_<site>_<suffixe>.
public static class NasFuzzy {
    public static string Norm(string s) {
        if (string.IsNullOrEmpty(s)) return "";
        string d = s.Normalize(NormalizationForm.FormD);
        StringBuilder sb = new StringBuilder();
        foreach (char c in d) {
            if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark) continue;
            if (char.IsLetterOrDigit(c)) sb.Append(char.ToLowerInvariant(c));
        }
        return sb.ToString();
    }
    private static int Lev(string a, string b) {
        if (a.Length == 0) return b.Length;
        if (b.Length == 0) return a.Length;
        int[] prev = new int[b.Length + 1];
        int[] cur = new int[b.Length + 1];
        for (int j = 0; j <= b.Length; j++) prev[j] = j;
        for (int i = 1; i <= a.Length; i++) {
            cur[0] = i;
            for (int j = 1; j <= b.Length; j++) {
                int cost = (a[i - 1] == b[j - 1]) ? 0 : 1;
                cur[j] = Math.Min(Math.Min(cur[j - 1] + 1, prev[j] + 1), prev[j - 1] + cost);
            }
            int[] t = prev; prev = cur; cur = t;
        }
        return prev[b.Length];
    }
    public static double Sim(string a, string b) {
        a = Norm(a); b = Norm(b);
        int m = Math.Max(a.Length, b.Length);
        if (m == 0) return 1.0;
        return 1.0 - (double)Lev(a, b) / m;
    }
    private static double SiteSim(string a, string b) {
        string na = Norm(a), nb = Norm(b);
        if (na == nb) return 1.0;
        string sh = na.Length <= nb.Length ? na : nb;
        string lg = na.Length <= nb.Length ? nb : na;
        // "romans" vs "romanssurisere" : troncature d'un nom de site
        if (sh.Length >= 3 && lg.StartsWith(sh, StringComparison.Ordinal)) return 0.88;
        return Sim(na, nb);
    }
    private static string[] SplitName(string s) {
        int i = s.IndexOf('_'), j = s.LastIndexOf('_');
        if (i < 0 || j <= i) return null;
        return new string[] { s.Substring(0, i), s.Substring(i + 1, j - i - 1), s.Substring(j + 1) };
    }
    // Garde-fou : un suffixe très différent (direction vs commercial) = un autre profil = d'autres droits,
    // donc jamais suggéré même si le site est identique.
    public static double Score(string target, string cand) {
        double whole = Sim(target, cand);
        string[] t = SplitName(target), c = SplitName(cand);
        if (t == null || c == null) return whole;
        double pfx = Sim(t[0], c[0]);
        double site = SiteSim(t[1], c[1]);
        double sfx = Sim(t[2], c[2]);
        if (site < 0.6 || sfx < 0.7) return Math.Min(whole, 0.5);
        return Math.Max(0.2 * pfx + 0.45 * site + 0.35 * sfx, whole);
    }
    public static NasSuggestion[] Suggest(string target, string[] candidates, int max, double threshold) {
        List<NasSuggestion> l = new List<NasSuggestion>();
        if (candidates != null) {
            foreach (string c in candidates) {
                if (string.Equals(c, target, StringComparison.OrdinalIgnoreCase)) continue;
                double sc = Score(target, c);
                if (sc >= threshold) { NasSuggestion n = new NasSuggestion(); n.Name = c; n.Score = sc; l.Add(n); }
            }
        }
        l.Sort(delegate(NasSuggestion x, NasSuggestion y) {
            int r = y.Score.CompareTo(x.Score);
            return r != 0 ? r : string.CompareOrdinal(x.Name, y.Name);
        });
        if (l.Count > max) l.RemoveRange(max, l.Count - max);
        return l.ToArray();
    }
}
'@
}
 
#region ===== Configuration =====================================================================
$script:AppDir     = Join-Path $env:APPDATA 'NasRights'
$script:ConfigPath = Join-Path $script:AppDir 'config.json'
$script:LogPath    = Join-Path $script:AppDir ('journal_{0:yyyyMMdd}.log' -f (Get-Date))
if (-not (Test-Path $script:AppDir)) { New-Item -ItemType Directory -Path $script:AppDir -Force | Out-Null }
 
function Get-DefaultNasConfig {
    [pscustomobject]@{
        Domain      = 'AEGIDE'               # secours si le NetBIOS n'est pas détecté via Get-ADDomain
        Server      = 'SRV-CPD-DOMRGX'
        Servers     = @('SRV-CPD-DOMRGX')
        Drive       = 'E'
        RootPrefix  = 'DOM'
        Digits      = 3
        MaxNumber   = 500
        ScanAccount = 'scan.admin'
        ShareABE    = $true
        Tree        = @(
            'Comptabilite', 'Commercial', 'Scan', 'ScanDirection', 'Systeme_Qualite', 'Maintenance_et_Securite', 'Pilotage_Qualite',
            "Maintenance_et_Securite\01-Securité",
            "Maintenance_et_Securite\02-Maintenance et espaces verts",
            "Systeme_Qualite\01-Liste des documents Qualité en vigueur",
            "Systeme_Qualite\02-Document par pôle d'activité",
            "Systeme_Qualite\02-Document par pôle d'activité\01-Direction",
            "Systeme_Qualite\02-Document par pôle d'activité\02-Commercial",
            "Systeme_Qualite\02-Document par pôle d'activité\03-Accueil",
            "Systeme_Qualite\02-Document par pôle d'activité\04-Animation",
            "Systeme_Qualite\02-Document par pôle d'activité\05-Vie et sécurité",
            "Systeme_Qualite\02-Document par pôle d'activité\06-Entretien ménager",
            "Systeme_Qualite\02-Document par pôle d'activité\07-Affichage - Note",
            "Systeme_Qualite\02-Document par pôle d'activité\08-Restauration",
            "Pilotage_Qualite\01-Ressources humaines",
            "Pilotage_Qualite\01-Ressources humaines\01-Matrice des Responsabilités",
            "Pilotage_Qualite\01-Ressources humaines\02-Organigramme",
            "Pilotage_Qualite\01-Ressources humaines\03-Plan de formation",
            "Pilotage_Qualite\01-Ressources humaines\04-Suivi des formations internes",
            "Pilotage_Qualite\02-Gestion documentaire",
            "Pilotage_Qualite\02-Gestion documentaire\01-Liste des documents qualité en vigueur",
            "Pilotage_Qualite\02-Gestion documentaire\02-Procedure de gestion documentaire",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note\01-Compte-rendu - Restauration",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note\02-Compte-rendu - Animation",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note\03-Compte-rendu - Reunion avec les residents",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note\04-Compte-rendu - Reunion du personnel",
            "Pilotage_Qualite\02-Gestion documentaire\03-Compte-rendu - Note\05-Compte-rendu de restitution de l'enquête annuelle de satisfaction",
            "Pilotage_Qualite\02-Gestion documentaire\04-Instruction",
            "Pilotage_Qualite\02-Gestion documentaire\05-Mode opératoire",
            "Pilotage_Qualite\02-Gestion documentaire\06-Document de saisie",
            "Pilotage_Qualite\02-Gestion documentaire\07-Archivage des documents",
            "Pilotage_Qualite\02-Gestion documentaire\07-Archivage des documents\01-Archive-Documents qualité périmés",
            "Pilotage_Qualite\02-Gestion documentaire\07-Archivage des documents\02-Archive-Enregistrements des documents de saisie",
            "Pilotage_Qualite\03-Gestion des intervenants",
            "Pilotage_Qualite\03-Gestion des intervenants\01-Prestataire - Restauration",
            "Pilotage_Qualite\03-Gestion des intervenants\02-Prestataire - Animation",
            "Pilotage_Qualite\03-Gestion des intervenants\03-Prestataire - Prescripteur",
            "Pilotage_Qualite\04-Amelioration continue",
            "Pilotage_Qualite\04-Amelioration continue\01-Audit Interne",
            "Pilotage_Qualite\04-Amelioration continue\02-Mesure de la satisfaction",
            "Pilotage_Qualite\04-Amelioration continue\03-Suivi des réclamations clients",
            "Pilotage_Qualite\05-Reporting"
        )
    }
}
 
# Complète une configuration ancienne (sans section Nas, ou à laquelle il manque des clés)
function Repair-NasConfig($Cfg) {
    $def = Get-DefaultNasConfig
    if (-not $Cfg.PSObject.Properties['Nas'] -or -not $Cfg.Nas) {
        $Cfg | Add-Member -NotePropertyName Nas -NotePropertyValue $def -Force
        return
    }
    foreach ($p in $def.PSObject.Properties) {
        if (-not $Cfg.Nas.PSObject.Properties[$p.Name]) { $Cfg.Nas | Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value -Force }
    }
    $Cfg.Nas.Tree    = @($Cfg.Nas.Tree)
    $Cfg.Nas.Servers = @($Cfg.Nas.Servers)
}
 
function Get-DefaultConfig {
    [pscustomobject]@{
        Prefix    = 'g'
        RssSuffix = 'RSS'
        Profiles  = @(
            [pscustomobject]@{ Key = 'Directeur';    Label = 'Directeur';                     Suffix = 'direction'   }
            [pscustomobject]@{ Key = 'Commercial';   Label = 'Commercial';                    Suffix = 'commercial'  }
            [pscustomobject]@{ Key = 'Maintenance';  Label = 'Chargé de maintenance';         Suffix = 'maintenance' }
            [pscustomobject]@{ Key = 'Facturation';  Label = 'Facturation (Comptable)';       Suffix = 'facturation' }
            [pscustomobject]@{ Key = 'Ordinaire';    Label = 'Utilisateur ordinaire (accueil)'; Suffix = ''          }
        )
        Sites     = @('Lyon', 'Romans-sur-Isère', 'Cluses', 'Lille', 'Quimper', 'Rouen', 'Poissy', 'Belfort', 'Brest')
        Nas       = (Get-DefaultNasConfig)
    }
}
 
function Save-Config {
    try { $script:Config | ConvertTo-Json -Depth 5 | Set-Content -Path $script:ConfigPath -Encoding UTF8 }
    catch { Write-Log "Sauvegarde de la configuration impossible : $($_.Exception.Message)" 'WARN' }
}
 
function Import-Config {
    $cfg = $null
    if (Test-Path $script:ConfigPath) {
        try {
            $cfg = Get-Content -Path $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if (-not $cfg.Prefix -or -not $cfg.RssSuffix -or @($cfg.Profiles).Count -lt 1) { $cfg = $null }
            else { $cfg.Profiles = @($cfg.Profiles); $cfg.Sites = @($cfg.Sites) }
        } catch { $cfg = $null }
    }
    if (-not $cfg) { $cfg = Get-DefaultConfig }
    Repair-NasConfig $cfg
    $cfg
}
$script:Config = Import-Config
#endregion
 
#region ===== Connexion AD / mode démo ==========================================================
$script:DemoMode  = [bool]$Demo
$script:AdServer  = ''     # DC ciblé par TOUTES les requêtes AD (-Server)
$script:DcName    = ''
$script:DcSource  = ''
$script:NetBios   = ''     # NetBIOS du domaine (détecté)
$script:DomainSid = ''     # SID du domaine (détecté) : sert au SID de Admins du domaine (-512)
$script:InitError = ''
$script:DcTrace   = New-Object 'System.Collections.Generic.List[object]'   # journalisé au démarrage (Write-Log pas encore défini)
 
function Add-DcTrace([string]$Message, [string]$Level = 'INFO') {
    $script:DcTrace.Add([pscustomobject]@{ Level = $Level; Message = $Message })
}
 
function Test-DcCandidate([string]$Name, [string]$Source) {
    if (-not $Name) { return $false }
    try {
        $dom = Get-ADDomain -Server $Name -ErrorAction Stop
        $script:AdServer = $Name; $script:DcName = $Name; $script:DcSource = $Source
        $script:NetBios = $dom.NetBIOSName; $script:DomainSid = $dom.DomainSID.Value
        Add-DcTrace "Contrôleur de domaine retenu : $Name ($Source) - domaine $($dom.DNSRoot)" 'OK'
        return $true
    } catch {
        Add-DcTrace "DC écarté : $Name ($Source) - $($_.Exception.Message)" 'WARN'
        return $false
    }
}
 
# Ordre : -DomainController > DC local (si le script s'exécute sur un DC) > DC le plus proche du site AD > n'importe quel DC > LOGONSERVER
function Resolve-DomainController {
    if ($DomainController -and (Test-DcCandidate $DomainController 'paramètre -DomainController')) { return $true }
 
    $role = $null
    try { $role = [int](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).DomainRole }
    catch { Add-DcTrace "Rôle de la machine indéterminé : $($_.Exception.Message)" 'WARN' }
 
    if ($role -ge 4) {   # 4 = DC secondaire, 5 = DC principal (émulateur PDC)
        $local = $env:COMPUTERNAME
        try { $local = [Net.Dns]::GetHostEntry([Net.Dns]::GetHostName()).HostName } catch { }
        if (Test-DcCandidate $local "local - le script s'exécute sur ce contrôleur de domaine") { return $true }
    } else {
        Add-DcTrace "Cette machine n'est pas un contrôleur de domaine (DomainRole=$role) : découverte du DC le plus proche." 'INFO'
    }
 
    foreach ($mode in 'NextClosestSite', 'Any') {
        try {
            $d = if ($mode -eq 'NextClosestSite') { Get-ADDomainController -Discover -NextClosestSite -ErrorAction Stop }
                 else { Get-ADDomainController -Discover -ErrorAction Stop }
            if (Test-DcCandidate (@($d.HostName)[0]) "découverte AD ($mode)") { return $true }
        } catch { Add-DcTrace "Découverte DC ($mode) impossible : $($_.Exception.Message)" 'WARN' }
    }
 
    if ($env:LOGONSERVER) {
        if (Test-DcCandidate ($env:LOGONSERVER -replace '^\\\\', '') 'LOGONSERVER (session)') { return $true }
    }
    return $false
}
 
if (-not $script:DemoMode) {
    try {
        Import-Module ActiveDirectory -ErrorAction Stop
        if (-not (Resolve-DomainController)) { throw 'Aucun contrôleur de domaine joignable.' }
    } catch {
        $script:DemoMode  = $true
        $script:InitError = $_.Exception.Message
    }
}
 
$script:DemoUsers = @(
    @('Jean Dupont', 'jdupont', 'Commercial'), @('Marie Martin', 'mmartin', 'Comptabilité'),
    @('Pierre Bernard', 'pbernard', 'Maintenance'), @('Sophie Leroy', 'sleroy', 'Direction'),
    @('Lucas Moreau', 'lmoreau', 'Accueil'), @('Camille Petit', 'cpetit', 'Commercial'),
    @('Aminata Diallo', 'adiallo', 'Facturation')
)
$script:DemoMembers = @{ 'jdupont' = (New-Object 'System.Collections.Generic.List[string]') }
$script:DemoMembers['jdupont'].Add('g_lyon_RSS'); $script:DemoMembers['jdupont'].Add('g_lyon_commercial')
# Annuaire fictif volontairement imparfait (Brest absent, Romans tronqué, coquilles) pour illustrer les suggestions
$script:DemoGroups = @(
    'g_lyon_RSS', 'g_lyon_direction', 'g_lyon_commercial', 'g_lyon_maintenance', 'g_lyon_facturation',
    'g_cluses_RSS', 'g_cluses_direction', 'g_cluses_commercial', 'g_cluses_maintenance', 'g_cluses_facturation',
    'g_lille_RSS', 'g_lille_maintenace', 'g_lille_commercial', 'g_lille_direction',
    'g_romans_RSS', 'g_romans_direction', 'g_romans_commercial',
    'g_quimper_RSS', 'g_quimper_commerciaux', 'g_rouen_RSS', 'g_poissy_RSS', 'g_poissy_direction',
    'g_belfort_RSS', 'g_belfort_facturation', 'g_belfort_comptabilite'
)
#endregion
 
#region ===== Fonctions métier ==================================================================
function ConvertTo-SiteSlug([string]$Site) {
    $n  = $Site.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object Text.StringBuilder
    foreach ($c in $n.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($c) }
    }
    ($sb.ToString().ToLowerInvariant() -replace '[^a-z0-9\-]+', '-').Trim('-')
}
 
function Get-TargetGroups([string[]]$Sites, [string[]]$ProfileKeys) {
    $out = New-Object 'System.Collections.Generic.List[string]'
    foreach ($s in $Sites) {
        $slug = ConvertTo-SiteSlug $s
        $list = @("$($script:Config.Prefix)_$($slug)_$($script:Config.RssSuffix)")
        foreach ($k in $ProfileKeys) {
            $p = $script:Config.Profiles | Where-Object { $_.Key -eq $k } | Select-Object -First 1
            if ($p -and $p.Suffix) { $list += "$($script:Config.Prefix)_$($slug)_$($p.Suffix)" }
        }
        foreach ($g in $list) { if (-not $out.Contains($g)) { $out.Add($g) } }
    }
    # Pas d'opérateur virgule : le tableau doit être déroulé dans le pipeline (l'appelant l'enveloppe avec @()).
    # Avec ", $out.ToArray()" l'appelant recevait UN seul élément (le tableau entier), converti en chaîne
    # "g_x_RSS g_x_maintenance" = un faux groupe unique.
    $out.ToArray()
}
 
function Get-GroupPattern {
    $suf = @($script:Config.RssSuffix) + @($script:Config.Profiles | ForEach-Object { $_.Suffix } | Where-Object { $_ })
    $suf = $suf | ForEach-Object { [regex]::Escape($_) } | Select-Object -Unique
    '(?i)^' + [regex]::Escape($script:Config.Prefix) + '_.+_(' + ($suf -join '|') + ')$'
}
 
# --- Annuaire des groupes NAS (cache) : sert aux suggestions et à l'affichage des appartenances ------
$script:GroupIndex = @{}                 # nom (insensible à la casse) -> nom exact dans l'AD
$script:GroupNames = [string[]]@()
 
function Import-GroupCache {
    $names = @()
    try {
        if ($script:DemoMode) { $names = @($script:DemoGroups) }
        else {
            # g_* (convention) + groupes se terminant par _RSS (préfixes divergents, ex : gg_lyon_RSS)
            $f = "(&(objectCategory=group)(|(name=$($script:Config.Prefix)_*)(name=*_$($script:Config.RssSuffix))))"
            $names = @(Get-ADGroup -LDAPFilter $f -ResultSetSize $null -Server $script:AdServer -ErrorAction Stop | ForEach-Object { $_.Name })
        }
    } catch { Write-Log "Chargement des groupes depuis l'AD impossible : $($_.Exception.Message)" 'ERR' }
    $script:GroupIndex = @{}
    foreach ($n in $names) { $script:GroupIndex[$n] = $n }
    $script:GroupNames = [string[]]@($script:GroupIndex.Values)
    $src = if ($script:DemoMode) { 'démo' } else { $script:AdServer }
    Write-Log "$($script:GroupNames.Count) groupe(s) de référence chargé(s) ($src)." 'INFO'
}
 
# Vérifie l'existence du groupe cible (cache, puis contrôle direct dans l'AD) ; sinon calcule les suggestions.
function New-GroupItem([string]$Target) {
    $item   = New-Object NasGroupItem
    $item.Target = $Target
    $actual = $null
    if ($script:GroupIndex.ContainsKey($Target)) { $actual = $script:GroupIndex[$Target] }
    elseif (-not $script:DemoMode) {
        try {   # cache éventuellement périmé (groupe créé depuis le chargement)
            $safe = $Target -replace "'", "''"
            $g = Get-ADGroup -Filter "Name -eq '$safe'" -Server $script:AdServer -ErrorAction Stop
            if ($g) {
                $actual = $g.Name
                $script:GroupIndex[$g.Name] = $g.Name
                $script:GroupNames = [string[]]@($script:GroupIndex.Values)
            }
        } catch { Write-Log "Vérification AD du groupe $Target impossible : $($_.Exception.Message)" 'WARN' }
    }
    if ($actual) { $item.Found = $true; $item.ActualName = $actual }
    else { $item.Suggestions = [NasFuzzy]::Suggest($Target, $script:GroupNames, 5, 0.6) }
    $item
}
 
function Search-Users([string]$Term) {
    $res = @()
    if ($script:DemoMode) {
        foreach ($u in $script:DemoUsers) {
            if (-not $Term -or ($u[0] -like "*$Term*") -or ($u[1] -like "*$Term*") -or ($u[2] -like "*$Term*")) {
                $res += New-Object NasUserItem -Property @{ Name = $u[0]; Sam = $u[1]; Dept = $u[2] }
            }
        }
        return $res
    }
    $base = '(&(objectCategory=person)(objectClass=user)(!(userAccountControl:1.2.840.113556.1.4.803:=2))'
    if ($Term) {
        $safe   = [regex]::Replace($Term, '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value })
        $filter = "$base(|(anr=$safe)(department=*$safe*)))"
    } else { $filter = "$base)" }
    Get-ADUser -LDAPFilter $filter -Properties department, displayName -ResultSetSize 200 -Server $script:AdServer -ErrorAction Stop |
        Sort-Object Name | ForEach-Object {
            $name = if ($_.DisplayName) { $_.DisplayName } else { $_.Name }
            New-Object NasUserItem -Property @{ Name = $name; Sam = $_.SamAccountName; Dept = $_.department }
        }
}
 
function Get-NasMemberships($Users) {
    $pattern = Get-GroupPattern
    $items = New-Object 'System.Collections.Generic.List[object]'
    foreach ($u in $Users) {
        try {
            if ($script:DemoMode) { $groups = @($script:DemoMembers[$u.Sam]) }
            else {
                $groups = @((Get-ADUser -Identity $u.Sam -Properties MemberOf -Server $script:AdServer -ErrorAction Stop).MemberOf | ForEach-Object {
                    ([regex]::Split($_, '(?<!\\),')[0] -replace '^CN=', '') -replace '\\(.)', '$1'
                })
            }
            foreach ($g in ($groups | Where-Object { $_ -and ($_ -match $pattern -or $script:GroupIndex.ContainsKey($_)) } | Sort-Object)) {
                $items.Add((New-Object NasMemberItem -Property @{ UserLabel = "$($u.Name) ($($u.Sam))"; Sam = $u.Sam; Group = $g }))
            }
        } catch { Write-Log "Lecture des appartenances de $($u.Sam) impossible : $($_.Exception.Message)" 'ERR' }
    }
    , $items.ToArray()
}
 
function Add-NasMembership($User, [string]$Group, $GroupObj) {
    # Retourne ADDED | EXISTS
    if ($script:DemoMode) {
        if (-not $script:DemoMembers.ContainsKey($User.Sam)) { $script:DemoMembers[$User.Sam] = New-Object 'System.Collections.Generic.List[string]' }
        if ($script:DemoMembers[$User.Sam] -contains $Group) { return 'EXISTS' }
        $script:DemoMembers[$User.Sam].Add($Group); return 'ADDED'
    }
    $adu = Get-ADUser -Identity $User.Sam -Properties MemberOf -Server $script:AdServer -ErrorAction Stop
    if ($adu.MemberOf -contains $GroupObj.DistinguishedName) { return 'EXISTS' }
    Add-ADGroupMember -Identity $GroupObj -Members $adu -Server $script:AdServer -ErrorAction Stop
    'ADDED'
}
 
function Remove-NasMembership([string]$Sam, [string]$Group) {
    if ($script:DemoMode) { [void]$script:DemoMembers[$Sam].Remove($Group); return }
    Remove-ADGroupMember -Identity $Group -Members $Sam -Server $script:AdServer -Confirm:$false -ErrorAction Stop
}
#endregion
 
#region ===== NAS : moteur (modèle de droits, ACL natives, partage SMB) =================================
# Pas de dépendance au module NTFSSecurity : ACL via .NET (une seule écriture par dossier), propriétaire via icacls.
$script:SidCache    = @{}
$script:DirCache    = @{}
$script:CimSessions = @{}
$script:Cancel      = $false
$script:StepDone    = 0
$script:StepTotal   = 0
$script:ReportDir   = Join-Path $script:AppDir 'Rapports'
$script:RXW = [Security.AccessControl.FileSystemRights]'ReadAndExecute, ListDirectory, CreateFiles, CreateDirectories, WriteData, AppendData, WriteAttributes, WriteExtendedAttributes'
 
function Get-NasDomainName { if ($script:NetBios) { $script:NetBios } else { $script:Config.Nas.Domain } }
 
# Compte -> SID (avec cache). En mode démo : SID fictif stable, aucune requête.
function Resolve-AccountSid([string]$Account) {
    if (-not $Account) { return $null }
    if ($script:SidCache.ContainsKey($Account)) { return $script:SidCache[$Account] }
    $sid = $null
    if ($script:DemoMode) {
        $h = [Math]::Abs($Account.ToLowerInvariant().GetHashCode() % 900000) + 1000
        $sid = New-Object Security.Principal.SecurityIdentifier("S-1-5-21-111-222-333-$h")
    } else {
        try { $sid = (New-Object Security.Principal.NTAccount($Account)).Translate([Security.Principal.SecurityIdentifier]) } catch { $sid = $null }
    }
    $script:SidCache[$Account] = $sid
    $sid
}
 
function Get-DomainAdminsSid {
    if ($script:DomainSid) { return (New-Object Security.Principal.SecurityIdentifier("$($script:DomainSid)-512")) }
    $d = Get-NasDomainName
    $s = Resolve-AccountSid "$d\Domain Admins"
    if (-not $s) { $s = Resolve-AccountSid "$d\Admins du domaine" }
    $s
}
 
function Test-LocalServer([string]$Server) {
    $s = $Server.Trim().ToLowerInvariant()
    if (-not $s) { return $false }
    $names = @('localhost', '.', "$env:COMPUTERNAME".ToLowerInvariant())
    if ($env:USERDNSDOMAIN) { $names += "$($env:COMPUTERNAME).$($env:USERDNSDOMAIN)".ToLowerInvariant() }
    $names -contains $s
}
 
# Test rapide (évite les blocages de 30 s des chemins UNC vers un serveur éteint)
function Test-TcpPort([string]$HostName, [int]$Port, [int]$TimeoutMs = 3000) {
    $c = New-Object Net.Sockets.TcpClient
    try {
        $iar = $c.BeginConnect($HostName, $Port, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false)) { return $false }
        $c.EndConnect($iar)
        return $true
    } catch { return $false }
    finally { $c.Close() }
}
 
# \\SERVEUR + lecteur + dossier racine -> chemins de travail
function Resolve-NasTarget([string]$Server, [string]$Drive, [string]$Root) {
    $loc = Test-LocalServer $Server
    $d = $Drive.ToUpperInvariant()
    [pscustomobject]@{
        Server    = $Server
        Drive     = $d
        Root      = $Root
        IsLocal   = $loc
        LocalPath = "$d`:\$Root"                                            # chemin vu par le serveur (New-SmbShare -Path)
        DrivePath = $(if ($loc) { "$d`:\" } else { "\\$Server\$d`$\" })     # racine du lecteur, via le partage administratif
        WorkPath  = $(if ($loc) { "$d`:\$Root" } else { "\\$Server\$d`$\$Root" })
        SharePath = "\\$Server\$Root"
    }
}
 
# Noms des groupes AD du site (préfixe et suffixes issus de la configuration des profils)
function Get-NasGroupNames([string]$Ville) {
    $slug = ConvertTo-SiteSlug $Ville
    $pf   = $script:Config.Prefix
    $suf  = @{}
    foreach ($m in @(@('direction', 'Directeur', 'direction'), @('commercial', 'Commercial', 'commercial'), @('compta', 'Facturation', 'facturation'), @('maint', 'Maintenance', 'maintenance'))) {
        $p = $script:Config.Profiles | Where-Object { $_.Key -eq $m[1] } | Select-Object -First 1
        $suf[$m[0]] = if ($p -and $p.Suffix) { $p.Suffix } else { $m[2] }
    }
    $suf['rss'] = $script:Config.RssSuffix
    $out = [ordered]@{}
    foreach ($k in 'rss', 'direction', 'commercial', 'compta', 'maint') { $out[$k] = "${pf}_${slug}_$($suf[$k])" }
    $out
}
 
# Modèle de droits déclaratif (même règles que le script de déploiement d'origine).
# Grants : @(<qui>, <préréglage>, ...) ; qui = rss | direction | commercial | compta | maint | scanadmin
function Get-NasAclModel {
    @(
        @{ Key = 'Racine';                  Names = @('');                                                 Grants = @(@('rss', 'RX_Folder'), @('scanadmin', 'RX_Folder')) }
        @{ Key = 'Commercial';              Names = @('Commercial');                                       Grants = @(@('commercial', 'RXW_Folder', 'Modify_Children'), @('direction', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'Comptabilite';            Names = @('Comptabilite', 'Comptabilité');                     Grants = @(@('compta', 'RXW_Folder', 'Modify_Children'), @('direction', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'Maintenance_et_Securite'; Names = @('Maintenance_et_Securite', 'Maintenance et Sécurité'); Grants = @(@('maint', 'RXW_Folder', 'Modify_Children'), @('direction', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'Systeme_Qualite';         Names = @('Systeme_Qualite', 'Système Qualité');               Grants = @(, @('rss', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'Pilotage_Qualite';        Names = @('Pilotage_Qualite', 'Pilotage Qualité');             Grants = @(, @('direction', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'Scan';                    Names = @('Scan');                                             Grants = @(@('scanadmin', 'Modify_All'), @('rss', 'RXW_Folder', 'Modify_Children')) }
        @{ Key = 'ScanDirection';           Names = @('ScanDirection');                                    Grants = @(@('scanadmin', 'Modify_All'), @('direction', 'RXW_Folder', 'Modify_Children')) }
    )
}
 
function New-PresetRule($Sid, [string]$Preset, [string]$Label) {
    $RightsT = [Security.AccessControl.FileSystemRights]
    $InhT    = [Security.AccessControl.InheritanceFlags]
    $PropT   = [Security.AccessControl.PropagationFlags]
    $all     = [Security.AccessControl.InheritanceFlags]'ContainerInherit, ObjectInherit'
    switch ($Preset) {
        'RX_Folder'       { $r = $RightsT::ReadAndExecute; $i = $InhT::None; $p = $PropT::None }
        'RXW_Folder'      { $r = $script:RXW;              $i = $InhT::None; $p = $PropT::None }
        'Modify_Children' { $r = $RightsT::Modify;         $i = $all;        $p = $PropT::InheritOnly }
        'Modify_All'      { $r = $RightsT::Modify;         $i = $all;        $p = $PropT::None }
        default           { $r = $RightsT::FullControl;    $i = $all;        $p = $PropT::None }
    }
    [pscustomobject]@{ Sid = $Sid; Label = $Label; Preset = $Preset; Rights = $r; Inherit = $i; Prop = $p }
}
 
# Règles attendues pour une entrée du modèle : base (SYSTEM / Administrateurs / Admins du domaine) + groupes
function Build-NasRules($Entry, $Groups) {
    $rules  = New-Object 'System.Collections.Generic.List[object]'
    $errors = New-Object 'System.Collections.Generic.List[string]'
    $dom    = Get-NasDomainName
    $rules.Add((New-PresetRule (New-Object Security.Principal.SecurityIdentifier('S-1-5-18')) 'Full_All' 'SYSTEM'))
    $rules.Add((New-PresetRule (New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')) 'Full_All' 'Administrateurs'))
    $da = Get-DomainAdminsSid
    if ($da) { $rules.Add((New-PresetRule $da 'Full_All' 'Admins du domaine')) } else { $errors.Add('SID de Admins du domaine introuvable') }
    foreach ($g in $Entry.Grants) {
        $who  = $g[0]
        $acct = if ($who -eq 'scanadmin') { "$dom\$($script:Config.Nas.ScanAccount)" } else { $Groups[$who] }
        if (-not $acct) { $errors.Add("groupe '$who' ignoré (introuvable ou exclu)"); continue }
        $sid = Resolve-AccountSid $(if ($acct -match '\\') { $acct } else { "$dom\$acct" })
        if (-not $sid) { $errors.Add("compte introuvable : $acct"); continue }
        foreach ($pr in @($g[1..($g.Count - 1)])) { $rules.Add((New-PresetRule $sid $pr $acct)) }
    }
    [pscustomobject]@{ Rules = $rules.ToArray(); Errors = $errors.ToArray() }
}
 
function Get-RuleKey($SidValue, $Rights, $Inherit, $Prop) {
    '{0}|{1}|{2}|{3}' -f $SidValue, ([int]$Rights -bor 0x100000), [int]$Inherit, [int]$Prop
}
 
# Remplace la DACL du dossier : héritage coupé + règles explicites exactement égales au modèle (1 seule écriture)
function Set-NasAcl([string]$Path, $Rules) {
    $acl = Get-Acl -LiteralPath $Path
    $acl.SetAccessRuleProtection($true, $false)
    foreach ($r in @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))) { [void]$acl.RemoveAccessRuleSpecific($r) }
    foreach ($r in $Rules) {
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($r.Sid, $r.Rights, $r.Inherit, $r.Prop, [Security.AccessControl.AccessControlType]::Allow)))
    }
    Set-Acl -LiteralPath $Path -AclObject $acl -ErrorAction Stop
}
 
# Propriétaire = Admins du domaine (icacls active lui-même les privilèges nécessaires)
function Set-NasOwner([string]$Path) {
    $sid = Get-DomainAdminsSid
    if (-not $sid) { throw 'SID de Admins du domaine introuvable' }
    $ia  = @($Path, '/setowner', "*$($sid.Value)", '/T', '/C', '/Q')
    $out = & icacls.exe @ia 2>&1
    if ($LASTEXITCODE -ne 0) { throw "icacls /setowner a échoué (code $LASTEXITCODE) : $((@($out) | Select-Object -Last 2) -join ' ')" }
}
 
function New-NasFolder([string]$Path, [bool]$Sim) {
    try {
        if ([IO.Directory]::Exists($Path)) { return [pscustomobject]@{ Path = $Path; Success = $true; Exists = $true; Error = '' } }
        if (-not $Sim) { [void][IO.Directory]::CreateDirectory($Path) }
        [pscustomobject]@{ Path = $Path; Success = $true; Exists = $false; Error = '' }
    } catch { [pscustomobject]@{ Path = $Path; Success = $false; Exists = $false; Error = $_.Exception.Message } }
}
 
# Résolution tolérante d'un chemin relatif : accents, casse, espaces / underscores / tirets ignorés (ex : "Système Qualité" = "Systeme_Qualite").
# Retourne le chemin RÉEL s'il existe ; sinon le chemin réel du dernier parent trouvé + noms standard (pas de doublon à la création).
function Get-ChildDirMap([string]$Dir) {
    if ($script:DirCache.ContainsKey($Dir)) { return $script:DirCache[$Dir] }
    $map = @{}
    try {
        foreach ($d in [IO.Directory]::GetDirectories($Dir)) {
            $n = [IO.Path]::GetFileName($d); $k = [NasFuzzy]::Norm($n)
            if ($k -and -not $map.ContainsKey($k)) { $map[$k] = $n }
        }
    } catch { }
    $script:DirCache[$Dir] = $map
    $map
}
 
function Resolve-NasPath([string]$Base, [string]$Rel) {
    $cur = $Base; $exists = [IO.Directory]::Exists($Base)
    foreach ($part in ($Rel -split '\\')) {
        if (-not $part) { continue }
        $direct = [IO.Path]::Combine($cur, $part)
        if ($exists -and [IO.Directory]::Exists($direct)) { $cur = $direct; continue }
        $k = [NasFuzzy]::Norm($part)
        $map = if ($exists) { Get-ChildDirMap $cur } else { @{} }
        if ($exists -and $k -and $map.ContainsKey($k)) { $cur = [IO.Path]::Combine($cur, $map[$k]); continue }
        $cur = $direct; $exists = $false      # absent : la suite du chemin reste littérale
    }
    [pscustomobject]@{ Path = $cur; Exists = $exists }
}
 
# Session CIM vers le serveur (WSMan puis DCOM) ; table vide si le serveur est la machine locale
function Get-CimArgs([string]$Server) {
    if (Test-LocalServer $Server) { return @{} }
    if (-not $script:CimSessions.ContainsKey($Server)) {
        $s = $null
        try { $s = New-CimSession -ComputerName $Server -OperationTimeoutSec 30 -ErrorAction Stop }
        catch {
            Write-Log "CIM/WSMan indisponible sur $Server ($($_.Exception.Message)) : essai DCOM" 'WARN'
            $s = New-CimSession -ComputerName $Server -SessionOption (New-CimSessionOption -Protocol Dcom) -OperationTimeoutSec 30 -ErrorAction Stop
        }
        $script:CimSessions[$Server] = $s
    }
    @{ CimSession = $script:CimSessions[$Server] }
}
 
function Close-NasCim {
    foreach ($s in @($script:CimSessions.Values)) { Remove-CimSession -CimSession $s -ErrorAction SilentlyContinue }
    $script:CimSessions = @{}
}
 
function Get-WellKnownName([string]$SidString, [string]$Fallback) {
    try { (New-Object Security.Principal.SecurityIdentifier($SidString)).Translate([Security.Principal.NTAccount]).Value } catch { $Fallback }
}
 
# Partage SMB : création ou mise à jour, droits = Tout le monde + Administrateurs (Contrôle total, comme l'original ; le NTFS filtre)
function Set-NasShare($T, [bool]$Abe, [string]$Desc, [bool]$Sim) {
    $name = $T.Root
    $mode = if ($Abe) { 'AccessBased' } else { 'Unrestricted' }
    if ($Sim -and $script:DemoMode) { Write-Log "Partage \\$($T.Server)\$name -> $($T.LocalPath) (ABE=$Abe) [SIMULATION]" 'INFO'; return }
    $ci = Get-CimArgs $T.Server
    $ex = Get-SmbShare -Name $name -ErrorAction SilentlyContinue @ci
    if ($ex -and ($ex.Path.TrimEnd('\') -ne $T.LocalPath.TrimEnd('\'))) { throw "Le partage '$name' existe déjà avec un autre chemin : $($ex.Path)" }
    if ($Sim) { Write-Log "Partage \\$($T.Server)\$name : $(if ($ex) { 'mise à jour' } else { 'création' }) (ABE=$Abe) [SIMULATION]" 'INFO'; return }
    if ($ex) {
        Set-SmbShare -Name $name -FolderEnumerationMode $mode -Force @ci
        Write-Log "Partage '$name' déjà présent : mode d'énumération mis à jour." 'WARN'
    } else {
        New-SmbShare -Name $name -Path $T.LocalPath -Description $Desc -FolderEnumerationMode $mode @ci | Out-Null
        Write-Log "Partage créé : \\$($T.Server)\$name -> $($T.LocalPath)" 'OK'
    }
    foreach ($pair in @(@('S-1-1-0', 'Everyone'), @('S-1-5-32-544', 'BUILTIN\Administrators'))) {
        $ok = $false; $last = ''
        foreach ($acct in @((Get-WellKnownName $pair[0] $pair[1]), $pair[1] | Select-Object -Unique)) {
            try { Grant-SmbShareAccess -Name $name -AccountName $acct -AccessRight Full -Force @ci | Out-Null; $ok = $true; break }
            catch { $last = $_.Exception.Message }
        }
        if (-not $ok) { throw "Droit de partage impossible pour $($pair[1]) : $last" }
    }
    Write-Log "Droits du partage appliqués (Tout le monde + Administrateurs : Contrôle total ; ABE=$Abe)." 'OK'
}
 
function Get-NasExistingRoots([string]$Server, [string]$Drive) {
    if ($script:DemoMode) { return @('DOM045-LYON', 'DOM133-ECOUF') }
    $T = Resolve-NasTarget $Server $Drive 'x'
    if (-not $T.IsLocal -and -not (Test-TcpPort $Server 445)) { throw "Serveur injoignable (TCP 445) : $Server" }
    $rx = '^' + [regex]::Escape($script:Config.Nas.RootPrefix) + '\d+-.+'
    @(Get-ChildItem -LiteralPath $T.DrivePath -Directory -Force -ErrorAction Stop | Where-Object { $_.Name -match $rx } | Sort-Object Name | ForEach-Object { $_.Name })
}
 
# Déploiement : arborescence -> droits NTFS -> propriétaire -> partage -> rapport. Chaque étape isolée (try/catch), annulable.
function Invoke-NasDeploy($Plan) {
    $T   = $Plan.Target
    $sim = [bool]$Plan.Sim
    $tag = if ($sim) { ' [SIMULATION]' } else { '' }
    $res = New-Object 'System.Collections.Generic.List[object]'
    $script:SidCache = @{}; $script:DirCache = @{}
    $model = @(Get-NasAclModel | Where-Object { -not $Plan.OnlyKeys -or ($Plan.OnlyKeys -contains $_.Key) })
    $script:StepDone  = 0
    $script:StepTotal = $(if ($Plan.DoTree) { @($Plan.Tree).Count + 1 } else { 0 }) + $(if ($Plan.DoAcl) { $model.Count } else { 0 }) + $(if ($Plan.DoOwner) { 1 } else { 0 }) + $(if ($Plan.DoShare) { 1 } else { 0 })
    Write-Log "=== NAS $($T.Root) sur $($T.Server) ($($T.LocalPath))$tag" 'INFO'
 
    # 1. Arborescence (les noms existants sont reconnus malgré accents / casse / séparateurs : aucun doublon créé)
    if ($Plan.DoTree) {
        $script:DirCache = @{}
        $targets = @([pscustomobject]@{ Rel = ''; Path = $T.WorkPath; Variant = $false })
        foreach ($rel in $Plan.Tree) {
            $rp   = Resolve-NasPath $T.WorkPath $rel
            $leaf = ($rel -split '\\')[-1]
            $targets += [pscustomobject]@{ Rel = $rel; Path = $rp.Path; Variant = ($rp.Exists -and ([IO.Path]::GetFileName($rp.Path) -ne $leaf)) }
        }
        $c = 0; $x = 0; $e = 0; $v = 0
        foreach ($tg in $targets) {
            if ($script:Cancel) { break }
            $p = $tg.Path
            $r = New-NasFolder $p $sim
            if (-not $r.Success) { $e++; Write-Log "Erreur création dossier : $p ($($r.Error))" 'ERR' }
            elseif ($r.Exists) {
                $x++
                if ($tg.Variant) { $v++; Write-Log "Dossier présent sous un autre nom (toléré, non recréé) : $($tg.Rel) -> $([IO.Path]::GetFileName($p))" 'WARN' }
            }
            else { $c++; Write-Log "Dossier créé$tag : $p" 'OK'; [void]$script:DirCache.Remove([IO.Path]::GetDirectoryName($p)) }
            $res.Add([pscustomobject]@{ Path = $p; Action = 'Dossier'; Success = $r.Success; Detail = $(if ($r.Exists) { if ($tg.Variant) { 'existant (nom différent)' } else { 'existant' } } elseif ($r.Success) { 'créé' } else { $r.Error }) })
            Step-Ui "Arborescence : $($tg.Rel)"
        }
        Write-Log "Arborescence : $c créé(s), $x existant(s) dont $v au nom différent, $e erreur(s)." $(if ($e) { 'WARN' } else { 'OK' })
    }
 
    # 2. Droits NTFS
    if ($Plan.DoAcl) {
        foreach ($m in $model) {
            if ($script:Cancel) { break }
            $rps   = @($m.Names | ForEach-Object { Resolve-NasPath $T.WorkPath $_ })
            $paths = @($rps | ForEach-Object { $_.Path })
            $found = @($rps | Where-Object { $_.Exists } | ForEach-Object { $_.Path } | Select-Object -Unique)
            if ($found.Count -eq 0 -and $sim -and $Plan.DoTree) { $found = @($paths[0]) }
            if ($found.Count -eq 0) {
                Write-Log "Dossier absent, droits non appliqués : $($m.Key)" 'WARN'
                $res.Add([pscustomobject]@{ Path = $paths[0]; Action = 'Droits NTFS'; Success = $false; Detail = 'dossier absent' })
                Step-Ui "Droits : $($m.Key)"; continue
            }
            $br = Build-NasRules $m $Plan.Groups
            foreach ($msg in $br.Errors) { Write-Log "$($m.Key) : $msg" 'WARN' }
            if ($br.Errors.Count -gt 0 -and -not $Plan.SkipMissing) {
                Write-Log "Droits NON appliqués sur $($m.Key) (comptes manquants) : dossier laissé intact." 'ERR'
                $res.Add([pscustomobject]@{ Path = $found[0]; Action = 'Droits NTFS'; Success = $false; Detail = ($br.Errors -join ' ; ') })
                Step-Ui "Droits : $($m.Key)"; continue
            }
            foreach ($p in $found) {
                try {
                    if (-not $sim) { Set-NasAcl $p $br.Rules }
                    Write-Log "Droits appliqués$tag : $($m.Key) ($($br.Rules.Count) règles)" 'OK'
                    $res.Add([pscustomobject]@{ Path = $p; Action = 'Droits NTFS'; Success = $true; Detail = "$($br.Rules.Count) règles" })
                } catch {
                    Write-Log "Échec droits $p : $($_.Exception.Message)" 'ERR'
                    $res.Add([pscustomobject]@{ Path = $p; Action = 'Droits NTFS'; Success = $false; Detail = $_.Exception.Message })
                }
            }
            Step-Ui "Droits : $($m.Key)"
        }
    }
 
    # 3. Propriétaire (une seule passe récursive sur la racine)
    if ($Plan.DoOwner -and -not $script:Cancel) {
        try {
            if (-not $sim) { Set-NasOwner $T.WorkPath }
            Write-Log "Propriétaire = Admins du domaine (récursif)$tag" 'OK'
            $res.Add([pscustomobject]@{ Path = $T.WorkPath; Action = 'Propriétaire'; Success = $true; Detail = 'Admins du domaine' })
        } catch {
            Write-Log "Échec propriétaire : $($_.Exception.Message)" 'ERR'
            $res.Add([pscustomobject]@{ Path = $T.WorkPath; Action = 'Propriétaire'; Success = $false; Detail = $_.Exception.Message })
        }
        Step-Ui 'Propriétaire'
    }
 
    # 4. Partage SMB
    if ($Plan.DoShare -and -not $script:Cancel) {
        try {
            Set-NasShare $T $Plan.ABE "NAS $($T.Root) - $($Plan.Ville)" $sim
            $res.Add([pscustomobject]@{ Path = $T.SharePath; Action = 'Partage SMB'; Success = $true; Detail = $(if ($sim) { 'simulation' } else { 'ok' }) })
        } catch {
            Write-Log "Échec partage SMB : $($_.Exception.Message)" 'ERR'
            $res.Add([pscustomobject]@{ Path = $T.SharePath; Action = 'Partage SMB'; Success = $false; Detail = $_.Exception.Message })
        }
        Step-Ui 'Partage SMB'
    }
 
    if ($script:Cancel) { Write-Log 'Déploiement ANNULÉ par l''opérateur (état partiel possible, voir le journal).' 'WARN' }
    $okN = @($res | Where-Object { $_.Success }).Count
    $koN = @($res | Where-Object { -not $_.Success }).Count
    Write-Log "Terminé$tag : $okN opération(s) réussie(s), $koN en échec - $($T.SharePath)" $(if ($koN) { 'WARN' } else { 'OK' })
 
    if ($Plan.Report) {
        try {
            if (-not (Test-Path -LiteralPath $script:ReportDir)) { New-Item -ItemType Directory -Path $script:ReportDir -Force | Out-Null }
            $f = Join-Path $script:ReportDir ('Rapport_NAS_{0}_{1:yyyyMMdd_HHmmss}{2}.csv' -f $T.Root, (Get-Date), $(if ($sim) { '_SIMULATION' } else { '' }))
            $res | Export-Csv -LiteralPath $f -NoTypeInformation -Delimiter ';' -Encoding UTF8
            Write-Log "Rapport CSV : $f" 'INFO'
        } catch { Write-Log "Rapport CSV impossible : $($_.Exception.Message)" 'ERR' }
    }
    $res.ToArray()
}
 
# Audit en lecture seule : arborescence, ACL du modèle (écarts), propriétaire, partage SMB
function Invoke-NasAudit($Plan) {
    $T = $Plan.Target
    $items = New-Object 'System.Collections.Generic.List[object]'
    $add = { param($l, $s, $m, $k) $items.Add((New-Object NasCheckItem -Property @{ Level = $l; Scope = $s; Message = $m; Key = $k })) }
    $script:SidCache = @{}; $script:DirCache = @{}
    if ($script:DemoMode) { & $add 'INFO' 'Audit' "Mode démo : l'audit nécessite l'accès réel au serveur." ''; return $items.ToArray() }
    if (-not $T.IsLocal -and -not (Test-TcpPort $T.Server 445)) { & $add 'ERR' $T.Server 'Serveur injoignable (TCP 445).' ''; return $items.ToArray() }
    if (-not [IO.Directory]::Exists($T.WorkPath)) { & $add 'ERR' $T.Root "Dossier racine introuvable : $($T.WorkPath)" ''; return $items.ToArray() }
    & $add 'OK' $T.Root "Racine accessible : $($T.WorkPath)" ''
 
    # Arborescence standard
    $miss = @(); $alt = @()
    foreach ($rel in $Plan.Tree) {
        $rp = Resolve-NasPath $T.WorkPath $rel
        if (-not $rp.Exists) { $miss += $rel; continue }
        $leaf = ($rel -split '\\')[-1]
        if ([IO.Path]::GetFileName($rp.Path) -ne $leaf) { $alt += "$rel -> $([IO.Path]::GetFileName($rp.Path))" }
    }
    if ($miss.Count -eq 0) { & $add 'OK' 'Arborescence' "Arborescence standard complète ($(@($Plan.Tree).Count) dossiers)." '' }
    else { foreach ($m in $miss) { & $add 'WARN' $m "Dossier de l'arborescence standard absent." '' } }
    foreach ($a in $alt) { & $add 'INFO' 'Nom différent' "Dossier présent sous un autre nom (toléré) : $a" '' }
 
    # ACL du modèle
    $da = Get-DomainAdminsSid
    foreach ($e in (Get-NasAclModel)) {
        $p = @($e.Names | ForEach-Object { Resolve-NasPath $T.WorkPath $_ } | Where-Object { $_.Exists } | ForEach-Object { $_.Path }) | Select-Object -First 1
        if (-not $p) { & $add 'ERR' $e.Key 'Dossier absent.' $e.Key; continue }
        $br = Build-NasRules $e $Plan.Groups
        foreach ($m in $br.Errors) { & $add 'INFO' $e.Key "Référence partielle : $m" '' }
        try { $acl = Get-Acl -LiteralPath $p } catch { & $add 'ERR' $e.Key "Lecture ACL impossible : $($_.Exception.Message)" $e.Key; continue }
        $bad = $false
        if (-not $acl.AreAccessRulesProtected) { & $add 'WARN' $e.Key 'Héritage actif (attendu : désactivé).' $e.Key; $bad = $true }
        try {
            $own = $acl.GetOwner([Security.Principal.SecurityIdentifier])
            if ($da -and $own.Value -ne $da.Value) { & $add 'WARN' $e.Key "Propriétaire inattendu : $($own.Value) (corrigeable via l'option Propriétaire du déploiement)." '' }
        } catch { }
        $exp = @{}
        foreach ($r in $br.Rules) { $exp[(Get-RuleKey $r.Sid.Value $r.Rights $r.Inherit $r.Prop)] = $r }
        $seen = @{}
        foreach ($r in @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))) {
            $k = Get-RuleKey $r.IdentityReference.Value $r.FileSystemRights $r.InheritanceFlags $r.PropagationFlags
            if ($r.AccessControlType -eq 'Allow' -and $exp.ContainsKey($k)) { $seen[$k] = $true; continue }
            $nm = $r.IdentityReference.Value
            try { $nm = $r.IdentityReference.Translate([Security.Principal.NTAccount]).Value } catch { $nm = "$nm (SID orphelin)" }
            & $add 'WARN' $e.Key "Droit non prévu : $nm - $($r.AccessControlType) $($r.FileSystemRights) [$($r.InheritanceFlags) / $($r.PropagationFlags)]" $e.Key
            $bad = $true
        }
        foreach ($k in @($exp.Keys)) {
            if (-not $seen.ContainsKey($k)) { $r = $exp[$k]; & $add 'ERR' $e.Key "Droit manquant : $($r.Label) - $($r.Preset)" $e.Key; $bad = $true }
        }
        if (-not $bad) { & $add 'OK' $e.Key "ACL conforme ($($br.Rules.Count) règles)." '' }
    }
 
    # Partage SMB
    try {
        $ci = Get-CimArgs $T.Server
        $sh = Get-SmbShare -Name $T.Root -ErrorAction SilentlyContinue @ci
        if (-not $sh) { & $add 'ERR' 'Partage' "Partage SMB absent : $($T.SharePath)" '' }
        else {
            if ($sh.Path.TrimEnd('\') -ne $T.LocalPath.TrimEnd('\')) { & $add 'ERR' 'Partage' "Chemin du partage inattendu : $($sh.Path) (attendu $($T.LocalPath))" '' }
            else { & $add 'OK' 'Partage' "Partage présent : $($T.SharePath) -> $($sh.Path)" '' }
            & $add 'INFO' 'Partage' "Énumération : $($sh.FolderEnumerationMode)" ''
            $want = @('S-1-1-0', 'S-1-5-32-544')
            foreach ($a in @(Get-SmbShareAccess -Name $T.Root @ci)) {
                $s = Resolve-AccountSid $a.AccountName
                if ($s -and ($want -contains $s.Value) -and "$($a.AccessRight)" -eq 'Full' -and "$($a.AccessControlType)" -eq 'Allow') { continue }
                & $add 'WARN' 'Partage' "Droit de partage atypique : $($a.AccountName) - $($a.AccessControlType) $($a.AccessRight)" ''
            }
        }
    } catch { & $add 'ERR' 'Partage' "Lecture SMB distante impossible (WinRM/DCOM) : $($_.Exception.Message)" '' }
    $items.ToArray()
}
#endregion
 
#region ===== Interface : XAML ==================================================================
function New-XamlObject([string]$Xaml) {
    [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader ([xml]$Xaml)))
}
 
$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gestion des droits NAS" Width="1280" Height="880" MinWidth="1020" MinHeight="640"
        WindowStartupLocation="CenterScreen" Background="#F1F5F9" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <BooleanToVisibilityConverter x:Key="B2V"/>
    <Style x:Key="LevelIcon" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="Bold"/><Setter Property="Text" Value="•"/><Setter Property="Foreground" Value="#64748B"/>
      <Style.Triggers>
        <DataTrigger Binding="{Binding Level}" Value="OK"><Setter Property="Text" Value="✔"/><Setter Property="Foreground" Value="#16A34A"/></DataTrigger>
        <DataTrigger Binding="{Binding Level}" Value="WARN"><Setter Property="Text" Value="⚠"/><Setter Property="Foreground" Value="#D97706"/></DataTrigger>
        <DataTrigger Binding="{Binding Level}" Value="ERR"><Setter Property="Text" Value="✖"/><Setter Property="Foreground" Value="#DC2626"/></DataTrigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TabItem">
      <Setter Property="Padding" Value="14,7"/><Setter Property="FontWeight" Value="SemiBold"/>
    </Style>

    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#E2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="16"/><Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="CardTitle" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="Bold"/><Setter Property="FontSize" Value="14"/>
      <Setter Property="Foreground" Value="#0F172A"/><Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Foreground" Value="White"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.88"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.4"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="SiteToggle" TargetType="ToggleButton">
      <Setter Property="Width" Value="118"/><Setter Property="Margin" Value="3"/><Setter Property="Padding" Value="0,8"/>
      <Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#1E293B"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border x:Name="b" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="5" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#EAF2FD"/></Trigger>
            <Trigger Property="IsChecked" Value="True">
              <Setter TargetName="b" Property="Background" Value="#0B63C5"/><Setter TargetName="b" Property="BorderBrush" Value="#0B63C5"/>
              <Setter Property="Foreground" Value="White"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
  </Window.Resources>
 
  <Grid>
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
 
    <!-- En-tête -->
    <Border Grid.Row="0" Background="#0B2A5B" Padding="20,12">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Ellipse x:Name="DotStatus" Width="8" Height="8" Fill="#22C55E" Margin="0,0,8,0"/>
          <TextBlock x:Name="LblDc" Foreground="White" FontSize="12"/>
        </StackPanel>
        <Border DockPanel.Dock="Left" Width="40" Height="40" CornerRadius="8" Background="#0B63C5">
          <TextBlock Text="🗄" FontSize="20" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
          <TextBlock Text="Gestion des droits NAS" FontSize="18" FontWeight="Bold" Foreground="White"/>
          <TextBlock Text="Attribution des groupes Active Directory · format g_site_profil" Foreground="#9DB4D8" FontSize="11"/>
        </StackPanel>
      </DockPanel>
    </Border>
 
        <Menu x:Name="MenuMain" Grid.Row="1" Background="#E2E8F0" Padding="8,2">
      <MenuItem Header="_Fichier">
        <MenuItem x:Name="MnuLogs" Header="Ouvrir le dossier des journaux"/>
        <MenuItem x:Name="MnuReports" Header="Ouvrir le dossier des rapports"/>
        <MenuItem x:Name="MnuExportLog" Header="Exporter le journal du jour..."/>
        <Separator/>
        <MenuItem x:Name="MnuExit" Header="Quitter"/>
      </MenuItem>
      <MenuItem Header="_Outils">
        <MenuItem x:Name="MnuProfiles" Header="Paramétrer les profils (suffixes de groupes)..."/>
        <MenuItem x:Name="MnuNasSettings" Header="Paramètres NAS (serveur, domaine, nommage)..."/>
        <MenuItem x:Name="MnuTree" Header="Modèle d'arborescence NAS..."/>
        <Separator/>
        <MenuItem x:Name="MnuReloadGroups" Header="Recharger les groupes AD"/>
        <MenuItem x:Name="MnuTestAd" Header="Tester la connexion AD"/>
      </MenuItem>
      <MenuItem Header="_Affichage">
        <MenuItem x:Name="MnuClearLog" Header="Vider le journal affiché"/>
      </MenuItem>
      <MenuItem Header="_Aide">
        <MenuItem x:Name="MnuAbout" Header="Modèle de droits appliqué..."/>
      </MenuItem>
    </Menu>
    
    <Grid Grid.Row="2">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="360"/></Grid.ColumnDefinitions>
 
      <Grid Grid.Column="0">
      <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <TabControl x:Name="TabMain" Grid.Row="0" Background="Transparent" BorderThickness="0" Padding="0">
        <TabItem Header="👤  Droits utilisateurs">
        <ScrollViewer VerticalScrollBarVisibility="Auto">
        <StackPanel Margin="16,16,16,4">
 
          <!-- 1. Utilisateurs -->
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <DockPanel Margin="0,0,0,10">
                <TextBlock x:Name="LblSelCount" DockPanel.Dock="Right" Text="0 sélectionné(s)" Foreground="#64748B" VerticalAlignment="Center"/>
                <StackPanel Orientation="Horizontal">
                  <Border Width="24" Height="24" CornerRadius="12" Background="#0B63C5" Margin="0,0,8,0"><TextBlock Text="1" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Recherche d'utilisateur (Get-ADUser)"/>
                </StackPanel>
              </DockPanel>
              <Grid>
                <TextBox x:Name="TxtSearch" Padding="30,8,8,8" Background="#F1F5F9" BorderBrush="#E2E8F0"/>
                <TextBlock Text="🔍" Margin="9,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#64748B"/>
                <TextBlock Text="Nom, identifiant (sAMAccountName) ou service..." Margin="32,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#94A3B8">
                  <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                    <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtSearch}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                </TextBlock>
              </Grid>
              <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,10,0,0">
                <ScrollViewer Height="220" VerticalScrollBarVisibility="Auto">
                  <ItemsControl x:Name="LstUsers">
                    <ItemsControl.ItemTemplate><DataTemplate>
                      <Border BorderBrush="#EEF2F7" BorderThickness="0,0,0,1">
                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Margin="10,7" HorizontalContentAlignment="Stretch" VerticalContentAlignment="Center">
                          <DockPanel LastChildFill="False">
                            <Border DockPanel.Dock="Right" Background="#E0EBFA" CornerRadius="3" Padding="8,2"><TextBlock Text="{Binding Dept}" Foreground="#1D4F91" FontSize="11"/></Border>
                            <TextBlock DockPanel.Dock="Left" Text="{Binding Name}" FontWeight="SemiBold" Margin="6,0,10,0"/>
                            <TextBlock DockPanel.Dock="Left" Text="{Binding Sam}" FontFamily="Consolas" Foreground="#64748B"/>
                          </DockPanel>
                        </CheckBox>
                      </Border>
                    </DataTemplate></ItemsControl.ItemTemplate>
                  </ItemsControl>
                </ScrollViewer>
              </Border>
            </StackPanel>
          </Border>
 
          <!-- 2 + 3 : Site et profil -->
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
 
            <Border Grid.Column="0" Style="{StaticResource Card}" Margin="0,0,6,12">
              <StackPanel>
                <DockPanel Margin="0,0,0,10">
                  <TextBlock x:Name="LblSiteCount" DockPanel.Dock="Right" Foreground="#64748B" VerticalAlignment="Center"/>
                  <StackPanel Orientation="Horizontal">
                    <Border Width="24" Height="24" CornerRadius="12" Background="#0B63C5" Margin="0,0,8,0"><TextBlock Text="2" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Sélection du site"/>
                  </StackPanel>
                </DockPanel>
                <Button x:Name="BtnManageSites" Style="{StaticResource Btn}" Background="#E2E8F0" Foreground="#1E293B" HorizontalAlignment="Right" Padding="12,6" Content="⚙ Gérer les sites"/>
                <Grid Margin="0,10,0,0">
                  <TextBox x:Name="TxtSiteSearch" Padding="30,8,8,8" Background="#F1F5F9" BorderBrush="#E2E8F0"/>
                  <TextBlock Text="🔍" Margin="9,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#64748B"/>
                  <TextBlock Text="Rechercher un site..." Margin="32,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#94A3B8">
                    <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                      <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtSiteSearch}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                  </TextBlock>
                </Grid>
                <Border BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Margin="0,10,0,10" Padding="4">
                  <ScrollViewer MaxHeight="170" VerticalScrollBarVisibility="Auto"><WrapPanel x:Name="WrapSites"/></ScrollViewer>
                </Border>
                <DockPanel>
                  <Button x:Name="BtnAddSite" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#0B63C5" Margin="8,0,0,0" Content="＋ Ajouter"/>
                  <Grid>
                    <TextBox x:Name="TxtNewSite" Padding="8,8" Background="#F1F5F9" BorderBrush="#E2E8F0"/>
                    <TextBlock Text="Ajouter un site (ex : TOULOUSE)..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#94A3B8">
                      <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                        <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtNewSite}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                    </TextBlock>
                  </Grid>
                </DockPanel>
              </StackPanel>
            </Border>
 
            <Border Grid.Column="1" Style="{StaticResource Card}" Margin="6,0,0,12">
              <StackPanel>
                <DockPanel Margin="0,0,0,10">
                  <Button x:Name="BtnSettings" DockPanel.Dock="Right" Background="Transparent" BorderThickness="0" Foreground="#0B63C5" FontWeight="SemiBold" Cursor="Hand" Content="⚙ Paramétrer"/>
                  <StackPanel Orientation="Horizontal">
                    <Border Width="24" Height="24" CornerRadius="12" Background="#0B63C5" Margin="0,0,8,0"><TextBlock Text="3" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Profil"/>
                  </StackPanel>
                </DockPanel>
                <StackPanel x:Name="PnlProfiles"/>
              </StackPanel>
            </Border>
          </Grid>
 
          <!-- 4. Groupes à attribuer (vérifiés dans l'AD) -->
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <DockPanel Margin="0,0,0,10">
                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                  <Button x:Name="BtnRefreshGroups" Style="{StaticResource Btn}" Background="#64748B" Margin="0,0,8,0" Content="↻ Actualiser" ToolTip="Recharger les groupes depuis l'AD"/>
                  <Button x:Name="BtnAssign" Style="{StaticResource Btn}" Background="#0B63C5" Content="➕ Attribuer" IsEnabled="False"/>
                </StackPanel>
                <StackPanel Orientation="Horizontal">
                  <Border Width="24" Height="24" CornerRadius="12" Background="#0B63C5" Margin="0,0,8,0"><TextBlock Text="4" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Groupes AD à attribuer (vérifiés)"/>
                </StackPanel>
              </DockPanel>
              <TextBlock x:Name="LblGroupsHint" Foreground="#64748B" Margin="0,0,0,8" TextWrapping="Wrap"/>
              <ItemsControl x:Name="ItemsGroups" Margin="0,0,0,8">
                <ItemsControl.ItemTemplate><DataTemplate>
                  <Border Background="#F8FAFC" BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="6" Padding="10,7" Margin="0,0,0,6">
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="Auto"/><ColumnDefinition Width="26"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/>
                      </Grid.ColumnDefinitions>
                      <CheckBox Grid.Column="0" IsChecked="{Binding Include, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" IsEnabled="{Binding Usable}" VerticalAlignment="Center" Margin="0,0,8,0"/>
                      <TextBlock Grid.Column="1" FontWeight="Bold" FontSize="14" VerticalAlignment="Center" HorizontalAlignment="Center">
                        <TextBlock.Style>
                          <Style TargetType="TextBlock">
                            <Setter Property="Text" Value="✖"/><Setter Property="Foreground" Value="#DC2626"/>
                            <Style.Triggers>
                              <DataTrigger Binding="{Binding State}" Value="OK"><Setter Property="Text" Value="✔"/><Setter Property="Foreground" Value="#16A34A"/></DataTrigger>
                              <DataTrigger Binding="{Binding State}" Value="FIXED"><Setter Property="Text" Value="↪"/><Setter Property="Foreground" Value="#D97706"/></DataTrigger>
                            </Style.Triggers>
                          </Style>
                        </TextBlock.Style>
                      </TextBlock>
                      <StackPanel Grid.Column="2" VerticalAlignment="Center" Margin="4,0,8,0">
                        <TextBlock Text="{Binding Display}" FontFamily="Consolas" FontWeight="SemiBold" Foreground="#0F172A"/>
                        <TextBlock Text="{Binding Detail}" Foreground="#64748B" FontSize="11" TextWrapping="Wrap"/>
                      </StackPanel>
                      <Grid Grid.Column="3" Width="300" VerticalAlignment="Center" Visibility="{Binding ShowCombo, Converter={StaticResource B2V}}">
                        <ComboBox x:Name="CmbSug" ItemsSource="{Binding Suggestions}" SelectedItem="{Binding Chosen, Mode=TwoWay}" DisplayMemberPath="Label"/>
                        <TextBlock Text="Suggestions proches..." Margin="8,0,28,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#94A3B8">
                          <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                            <Style.Triggers><DataTrigger Binding="{Binding SelectedItem, ElementName=CmbSug}" Value="{x:Null}"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                        </TextBlock>
                      </Grid>
                    </Grid>
                  </Border>
                </DataTemplate></ItemsControl.ItemTemplate>
              </ItemsControl>
              <Grid>
                <TextBox x:Name="TxtScript" IsReadOnly="True" Background="#0B1526" Foreground="#E2E8F0" FontFamily="Consolas" FontSize="12"
                         Padding="12,10,44,10" BorderThickness="0" TextWrapping="NoWrap" MaxHeight="200"
                         VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
                <Button x:Name="BtnCopy" Style="{StaticResource Btn}" Background="#0B63C5" Padding="8,4" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,8,8,0" Content="⧉" ToolTip="Copier le script"/>
              </Grid>
            </StackPanel>
          </Border>
 
          <!-- Appartenances actuelles -->
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <DockPanel Margin="0,0,0,10">
                <Button x:Name="BtnRemove" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#DC2626" Content="Retirer (0)" IsEnabled="False"/>
                <TextBlock Style="{StaticResource CardTitle}" Text="Appartenances actuelles"/>
              </DockPanel>
              <TextBlock x:Name="LblMembersHint" Foreground="#64748B" Margin="0,0,0,6" Text="Sélectionnez un utilisateur pour voir ses groupes NAS."/>
              <DataGrid x:Name="GridMembers" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                        GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EEF2F7" BorderThickness="0" Background="White" RowBackground="White" MaxHeight="260">
                <DataGrid.Columns>
                  <DataGridTemplateColumn Width="44"><DataGridTemplateColumn.CellTemplate><DataTemplate>
                    <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                  </DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
                  <DataGridTextColumn Header="Utilisateur" Binding="{Binding UserLabel}" Width="*"/>
                  <DataGridTextColumn Header="Groupe" Binding="{Binding Group}" Width="*"/>
                </DataGrid.Columns>
              </DataGrid>
            </StackPanel>
          </Border>
        </StackPanel>
      </ScrollViewer>
        </TabItem>

        <TabItem Header="🗄  Déploiement NAS">
          <ScrollViewer VerticalScrollBarVisibility="Auto">
            <StackPanel Margin="16,16,16,4">

              <!-- Cible -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Cible NAS" Margin="0,0,0,10"/>
                  <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
                    <RadioButton x:Name="RbNew" Content="Nouveau NAS (création)" IsChecked="True" Margin="0,0,24,0"/>
                    <RadioButton x:Name="RbExisting" Content="NAS existant (partage + droits sur arborescence déjà en place)"/>
                  </StackPanel>
                  <WrapPanel>
                    <StackPanel Margin="0,0,14,10">
                      <TextBlock Text="Serveur" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                      <ComboBox x:Name="CmbServer" IsEditable="True" Width="240"/>
                    </StackPanel>
                    <StackPanel Margin="0,0,14,10">
                      <TextBlock Text="Lecteur" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                      <ComboBox x:Name="CmbDrive" Width="70"/>
                    </StackPanel>
                    <StackPanel Margin="0,0,14,10">
                      <TextBlock Text="Ville / site AD (nom des groupes)" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                      <ComboBox x:Name="CmbVille" IsEditable="True" Width="230"/>
                    </StackPanel>
                    <StackPanel x:Name="PnlNewName" Orientation="Horizontal">
                      <StackPanel Margin="0,0,14,10">
                        <TextBlock Text="N° du NAS" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                        <StackPanel Orientation="Horizontal">
                          <Slider x:Name="SldNum" Minimum="1" Maximum="500" Value="1" TickFrequency="1" IsSnapToTickEnabled="True" Width="170" VerticalAlignment="Center"/>
                          <TextBox x:Name="TxtNum" Width="50" Margin="8,0,0,0" Padding="4,4" HorizontalContentAlignment="Center"
                                   Text="{Binding Value, ElementName=SldNum, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged, StringFormat=0}"/>
                        </StackPanel>
                      </StackPanel>
                      <StackPanel Margin="0,0,14,10">
                        <TextBlock Text="Code site (ex : ECOUF)" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                        <TextBox x:Name="TxtSiteCode" Width="130" Padding="6,5" CharacterCasing="Upper"/>
                      </StackPanel>
                    </StackPanel>
                  </WrapPanel>
                  <StackPanel x:Name="PnlExisting" Orientation="Horizontal" Visibility="Collapsed" Margin="0,0,0,10">
                    <StackPanel Margin="0,0,10,0">
                      <TextBlock Text="Dossier racine du NAS existant" Foreground="#64748B" FontSize="11" Margin="0,0,0,3"/>
                      <ComboBox x:Name="CmbExisting" IsEditable="True" Width="320"/>
                    </StackPanel>
                    <Button x:Name="BtnScanRoots" Style="{StaticResource Btn}" Background="#64748B" Content="↻ Détecter" VerticalAlignment="Bottom" Padding="12,6"/>
                  </StackPanel>
                  <Border Background="#0B1526" CornerRadius="6" Padding="12,10">
                    <StackPanel>
                      <TextBlock x:Name="LblNasTarget" FontFamily="Consolas" FontSize="16" FontWeight="Bold" Foreground="#4ADE80"/>
                      <TextBlock x:Name="LblNasTarget2" FontFamily="Consolas" FontSize="11" Foreground="#94A3B8" Margin="0,4,0,0" TextWrapping="Wrap"/>
                    </StackPanel>
                  </Border>
                </StackPanel>
              </Border>

              <!-- Étapes -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Étapes à exécuter" Margin="0,0,0,10"/>
                  <WrapPanel>
                    <CheckBox x:Name="ChkTree" Content="Créer l'arborescence standard" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkAcl" Content="Appliquer les droits NTFS" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkOwner" Content="Propriétaire = Admins du domaine (récursif)" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkShare" Content="Créer / mettre à jour le partage SMB" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkAbe" Content="Énumération basée sur l'accès (ABE)" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkReport" Content="Rapport CSV" IsChecked="True" Margin="0,0,24,8"/>
                    <CheckBox x:Name="ChkSim" Content="Simulation (aucune écriture)" Margin="0,0,24,8"/>
                  </WrapPanel>
                </StackPanel>
              </Border>

              <!-- Groupes requis -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel Margin="0,0,0,10">
                    <CheckBox x:Name="ChkSkipMissing" DockPanel.Dock="Right" Content="Ignorer les groupes introuvables" VerticalAlignment="Center"/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Groupes AD requis (vérifiés)"/>
                  </DockPanel>
                  <TextBlock x:Name="LblNasGroupsHint" Foreground="#64748B" Margin="0,0,0,8" TextWrapping="Wrap"/>
                  <ItemsControl x:Name="ItemsNasGroups"/>
                </StackPanel>
              </Border>

              <!-- Pré-contrôle / déploiement -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel Margin="0,0,0,10">
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                      <Button x:Name="BtnPrecheck" Style="{StaticResource Btn}" Background="#64748B" Margin="0,0,8,0" Content="✔ Pré-contrôle" IsEnabled="False"/>
                      <Button x:Name="BtnDeploy" Style="{StaticResource Btn}" Background="#0B63C5" Content="▶ Déployer" IsEnabled="False"/>
                    </StackPanel>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Pré-contrôle et déploiement"/>
                  </DockPanel>
                  <TextBlock Text="Le pré-contrôle vérifie : élévation, accès au serveur et au lecteur, racine, arborescence, groupes et comptes, partage SMB existant." Foreground="#64748B" FontSize="11" TextWrapping="Wrap" Margin="0,0,0,8"/>
                  <ItemsControl x:Name="ItemsChecks">
                    <ItemsControl.ItemTemplate><DataTemplate>
                      <DockPanel Margin="0,0,0,4">
                        <TextBlock DockPanel.Dock="Left" Style="{StaticResource LevelIcon}" Width="22"/>
                        <TextBlock DockPanel.Dock="Left" Text="{Binding Scope}" FontFamily="Consolas" FontWeight="SemiBold" Margin="0,0,10,0"/>
                        <TextBlock Text="{Binding Message}" TextWrapping="Wrap" Foreground="#334155"/>
                      </DockPanel>
                    </DataTemplate></ItemsControl.ItemTemplate>
                  </ItemsControl>
                </StackPanel>
              </Border>
            </StackPanel>
          </ScrollViewer>
        </TabItem>

        <TabItem Header="🔍  Audit &amp; conformité">
          <ScrollViewer VerticalScrollBarVisibility="Auto">
            <StackPanel Margin="16,16,16,4">
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel Margin="0,0,0,10">
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                      <Button x:Name="BtnGoTarget" Style="{StaticResource Btn}" Background="#E2E8F0" Foreground="#1E293B" Margin="0,0,8,0" Content="Modifier la cible"/>
                      <Button x:Name="BtnAudit" Style="{StaticResource Btn}" Background="#0B63C5" Margin="0,0,8,0" Content="🔍 Auditer" IsEnabled="False"/>
                      <Button x:Name="BtnFixAudit" Style="{StaticResource Btn}" Background="#D97706" Margin="0,0,8,0" Content="Corriger" IsEnabled="False"/>
                      <Button x:Name="BtnExportAudit" Style="{StaticResource Btn}" Background="#64748B" Content="⭳ CSV" IsEnabled="False"/>
                    </StackPanel>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Audit de conformité (lecture seule)"/>
                  </DockPanel>
                  <TextBlock x:Name="LblAuditTarget" Foreground="#334155" FontFamily="Consolas" TextWrapping="Wrap" Margin="0,0,0,6"/>
                  <TextBlock Text="Compare l'arborescence, les ACL des dossiers du modèle (héritage, propriétaire, droits manquants ou non prévus, SID orphelins) et le partage SMB avec le modèle standard. « Corriger » réapplique le modèle uniquement sur les dossiers en écart." Foreground="#64748B" FontSize="11" TextWrapping="Wrap"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <TextBlock x:Name="LblAuditSummary" Foreground="#334155" FontWeight="SemiBold" Margin="0,0,0,8" Text="Aucun audit exécuté."/>
                  <DataGrid x:Name="GridAudit" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                            GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EEF2F7" BorderThickness="0" Background="White" RowBackground="White" MinHeight="260" MaxHeight="560">
                    <DataGrid.Columns>
                      <DataGridTemplateColumn Width="40">
                        <DataGridTemplateColumn.CellTemplate><DataTemplate>
                          <TextBlock Style="{StaticResource LevelIcon}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </DataTemplate></DataGridTemplateColumn.CellTemplate>
                      </DataGridTemplateColumn>
                      <DataGridTextColumn Header="Élément" Binding="{Binding Scope}" Width="230"/>
                      <DataGridTextColumn Header="Constat" Binding="{Binding Message}" Width="*">
                        <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></DataGridTextColumn.ElementStyle>
                      </DataGridTextColumn>
                    </DataGrid.Columns>
                  </DataGrid>
                </StackPanel>
              </Border>
            </StackPanel>
          </ScrollViewer>
        </TabItem>
      </TabControl>

      <!-- Barre d'exécution (visible pendant un déploiement / audit) -->
      <Border x:Name="PnlRun" Grid.Row="1" Visibility="Collapsed" Background="White" BorderBrush="#E2E8F0" BorderThickness="1" CornerRadius="8" Padding="12" Margin="16,0,16,12">
        <DockPanel>
          <Button x:Name="BtnCancel" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#DC2626" Content="■ Annuler" Margin="12,0,0,0" IsEnabled="False"/>
          <StackPanel>
            <TextBlock x:Name="LblProgress" Foreground="#334155" Margin="0,0,0,6"/>
            <ProgressBar x:Name="PbDeploy" Height="10" Minimum="0" Maximum="100"/>
          </StackPanel>
        </DockPanel>
      </Border>
    </Grid>

 
      <!-- Journal d'activité -->
      <Border Grid.Column="1" Background="#0B1526">
        <DockPanel Margin="16,14">
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
            <Button x:Name="BtnClearLog" DockPanel.Dock="Right" Background="Transparent" BorderThickness="0" Foreground="#94A3B8" Cursor="Hand" Content="🗑" ToolTip="Vider l'affichage"/>
            <TextBlock Text="&gt;_  Journal d'activité" Foreground="White" FontWeight="Bold" FontSize="14" VerticalAlignment="Center"/>
          </DockPanel>
          <ScrollViewer x:Name="LogScroll" VerticalScrollBarVisibility="Auto">
            <TextBlock x:Name="LogText" FontFamily="Consolas" FontSize="12" Foreground="#CBD5E1" TextWrapping="Wrap"/>
          </ScrollViewer>
        </DockPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@
 
$script:Win = New-XamlObject $mainXaml
foreach ($n in 'TxtSearch','LstUsers','LblSelCount','TxtSiteSearch','WrapSites','LblSiteCount','TxtNewSite','BtnAddSite','BtnManageSites',
               'PnlProfiles','BtnSettings','LblGroupsHint','ItemsGroups','TxtScript','BtnCopy','BtnAssign','BtnRefreshGroups','GridMembers','BtnRemove',
               'LblMembersHint','LogText','LogScroll','BtnClearLog','LblDc','DotStatus',
               'TabMain','MenuMain','MnuLogs','MnuReports','MnuExportLog','MnuExit','MnuProfiles','MnuNasSettings','MnuTree','MnuReloadGroups','MnuTestAd','MnuClearLog','MnuAbout',
               'RbNew','RbExisting','CmbServer','CmbDrive','CmbVille','PnlNewName','TxtSiteCode','SldNum','PnlExisting','CmbExisting','BtnScanRoots','LblNasTarget','LblNasTarget2',
               'ChkTree','ChkAcl','ChkOwner','ChkShare','ChkAbe','ChkReport','ChkSim','ChkSkipMissing','LblNasGroupsHint','ItemsNasGroups','ItemsChecks','BtnPrecheck','BtnDeploy',
               'PnlRun','BtnCancel','PbDeploy','LblProgress','LblAuditTarget','BtnAudit','BtnFixAudit','BtnExportAudit','BtnGoTarget','GridAudit','LblAuditSummary') {
    Set-Variable -Name $n -Value $script:Win.FindName($n) -Scope Script
}
#endregion
 
#region ===== Journal ===========================================================================
$script:Busy = $false
$script:BrushConv = New-Object Windows.Media.BrushConverter
function Update-UI {
    $f = New-Object Windows.Threading.DispatcherFrame
    [void][Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [Windows.Threading.DispatcherPriority]::Background,
        [Windows.Threading.DispatcherOperationCallback]{ param($x) $x.Continue = $false; $null }, $f)
    [Windows.Threading.Dispatcher]::PushFrame($f)
}
 
function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERR')][string]$Level = 'INFO')
    $colors = @{ INFO = '#CBD5E1'; OK = '#4ADE80'; WARN = '#FBBF24'; ERR = '#F87171' }
    $ts = Get-Date -Format 'HH:mm:ss'
    if ($script:LogText) {
        $r1 = New-Object Windows.Documents.Run("[$ts] "); $r1.Foreground = $script:BrushConv.ConvertFromString('#64748B')
        $r2 = New-Object Windows.Documents.Run($Message); $r2.Foreground = $script:BrushConv.ConvertFromString($colors[$Level])
        $script:LogText.Inlines.Add($r1); $script:LogText.Inlines.Add($r2); $script:LogText.Inlines.Add((New-Object Windows.Documents.LineBreak))
        $script:LogScroll.ScrollToEnd()
        if ($script:Busy) { Update-UI }
    }
    Add-Content -Path $script:LogPath -Value ('{0:yyyy-MM-dd HH:mm:ss} [{1}] [{2}] {3}' -f (Get-Date), $env:USERNAME, $Level, $Message) -Encoding UTF8 -ErrorAction SilentlyContinue
}
#endregion
 
#region ===== État et rafraîchissement ==========================================================
$script:Selected     = [ordered]@{}   # sam -> NasUserItem
$script:VisibleUsers = @()
$script:SelSites     = New-Object 'System.Collections.Generic.List[string]'
$script:SelProfiles  = New-Object 'System.Collections.Generic.List[string]'
$script:GroupItems   = @()            # NasGroupItem : groupes cibles vérifiés
$script:TargetGroups = @()            # noms de groupes effectivement attribués (résolus, dédoublonnés)
$script:ChoiceMemory = @{}            # cible -> @{ Chosen; Include } : conserve les choix de l'opérateur entre deux rafraîchissements
$script:Members      = @()
 
function Update-UserList {
    $term = $TxtSearch.Text.Trim()
    try { $found = @(Search-Users $term) } catch { Write-Log "Recherche AD impossible : $($_.Exception.Message)" 'ERR'; $found = @() }
    $list = New-Object 'System.Collections.Generic.List[object]'
    foreach ($s in $script:Selected.Values) { $list.Add($s) }
    foreach ($f in $found) { if (-not $script:Selected.Contains($f.Sam.ToLower())) { $list.Add($f) } }
    $script:VisibleUsers = $list.ToArray()
    $LstUsers.ItemsSource = $script:VisibleUsers
    $LblSelCount.Text = "$($script:Selected.Count) sélectionné(s)"
}
 
function Sync-Selection {
    foreach ($u in $script:VisibleUsers) {
        $k = $u.Sam.ToLower()
        if ($u.IsSelected) { $script:Selected[$k] = $u } elseif ($script:Selected.Contains($k)) { $script:Selected.Remove($k) }
    }
    $LblSelCount.Text = "$($script:Selected.Count) sélectionné(s)"
}
 
function Update-Memberships {
    $script:Members = Get-NasMemberships @($script:Selected.Values)
    $GridMembers.ItemsSource = $script:Members
    $LblMembersHint.Visibility = if ($script:Selected.Count -eq 0) { 'Visible' } else { 'Collapsed' }
    Update-RemoveButton
}
 
function Update-RemoveButton {
    $n = @($script:Members | Where-Object { $_.IsSelected }).Count
    $BtnRemove.Content = "Retirer ($n)"
    $BtnRemove.IsEnabled = ($n -gt 0)
}
 
# Script généré + bouton Attribuer + résumé : dépend des utilisateurs et de l'état des lignes de groupes (sans re-vérifier l'AD)
function Update-ScriptPreview {
    $users = @($script:Selected.Values)
    $items = @($script:GroupItems)
    $eff   = @($items | Where-Object { $_.Include })
    $groups = @($eff | ForEach-Object { $_.Resolved } | Select-Object -Unique)
    $script:TargetGroups = $groups
 
    $ok    = @($items | Where-Object { $_.Found }).Count
    $fixed = @($items | Where-Object { -not $_.Found -and $_.Chosen }).Count
    $miss  = @($items | Where-Object { -not $_.Found -and -not $_.Chosen }).Count
 
    if (@($script:SelSites).Count -eq 0)         { $LblGroupsHint.Text = 'Choisissez un site pour voir les groupes.' }
    elseif (@($script:SelProfiles).Count -eq 0)  { $LblGroupsHint.Text = 'Choisissez un profil pour voir les groupes.' }
    else {
        $LblGroupsHint.Text = "$($items.Count) groupe(s) vérifié(s) : $ok trouvé(s), $fixed remplacé(s) par suggestion, $miss introuvable(s) - $($groups.Count) seront attribué(s)."
    }
    $LblGroupsHint.Foreground = $script:BrushConv.ConvertFromString($(if ($miss -gt 0) { '#B45309' } else { '#64748B' }))
 
    if ($groups.Count -eq 0 -or $users.Count -eq 0) {
        $TxtScript.Text = '# Sélectionnez au moins un utilisateur, un site et un profil (et au moins un groupe existant).'
    } else {
        $ignored = @($items | Where-Object { -not $_.Include } | ForEach-Object { $_.Target })
        $sb = New-Object Text.StringBuilder
        [void]$sb.AppendLine("# Généré par Gestion des droits NAS - $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
        if ($ignored.Count -gt 0) { [void]$sb.AppendLine('# Groupes ignorés (introuvables / décochés) : ' + ($ignored -join ', ')) }
        [void]$sb.AppendLine('Import-Module ActiveDirectory'); [void]$sb.AppendLine('')
        $srv = ''
        if (-not $script:DemoMode -and $script:AdServer) { [void]$sb.AppendLine("`$server = '$($script:AdServer)'"); $srv = ' -Server $server' }
        [void]$sb.AppendLine('$users  = @(' + (($users | ForEach-Object { "'$($_.Sam)'" }) -join ', ') + ')')
        [void]$sb.AppendLine('$groups = @(' + (($groups | ForEach-Object { "'$_'" }) -join ', ') + ')'); [void]$sb.AppendLine('')
        [void]$sb.AppendLine('foreach ($g in $groups) {')
        [void]$sb.AppendLine('    foreach ($u in $users) {')
        [void]$sb.AppendLine('        try   { Add-ADGroupMember -Identity $g -Members $u' + $srv + ' -ErrorAction Stop; "OK    $u -> $g" }')
        [void]$sb.AppendLine('        catch { Write-Warning "$u -> $g : $($_.Exception.Message)" }')
        [void]$sb.AppendLine('    }')
        [void]$sb.Append('}')
        $TxtScript.Text = $sb.ToString()
    }
    $BtnAssign.IsEnabled = ($groups.Count -gt 0 -and $users.Count -gt 0)
}
 
# Recalcule les groupes cibles du/des site(s) + profil(s), les vérifie dans l'AD et prépare les suggestions
function Update-Preview {
    $sites = @($script:SelSites); $profs = @($script:SelProfiles)
    $targets = @()
    if ($sites.Count -gt 0 -and $profs.Count -gt 0) { $targets = @(Get-TargetGroups $sites $profs) }
 
    $items = New-Object 'System.Collections.Generic.List[object]'
    foreach ($t in $targets) {
        $it  = New-GroupItem $t
        $mem = $script:ChoiceMemory[$t]
        if ($mem) {
            if (-not $it.Found -and $mem.Chosen) {
                $m = @($it.Suggestions | Where-Object { $_.Name -ieq $mem.Chosen }) | Select-Object -First 1
                if ($m) { $it.Chosen = $m }
            }
            $it.UserInclude = [bool]$mem.Include
        }
        $it.add_Changed({
            param($s, $e)
            $script:ChoiceMemory[$s.Target] = @{ Chosen = $(if ($s.Chosen) { $s.Chosen.Name } else { $null }); Include = $s.UserInclude }
            Update-ScriptPreview
        })
        $items.Add($it)
    }
    $script:GroupItems = $items.ToArray()
    $ItemsGroups.ItemsSource = $script:GroupItems
    Update-ScriptPreview
}
 
function Update-SiteFilter {
    $t = $TxtSiteSearch.Text.Trim()
    foreach ($c in $WrapSites.Children) {
        $c.Visibility = if (-not $t -or $c.Tag.IndexOf($t, [StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' }
    }
}
 
function Build-Sites {
    $WrapSites.Children.Clear()
    foreach ($s in @($script:SelSites)) { if ($script:Config.Sites -notcontains $s) { [void]$script:SelSites.Remove($s) } }
    foreach ($s in $script:Config.Sites) {
        $tb = New-Object Windows.Controls.Primitives.ToggleButton
        $tb.Content = $s.ToUpper(); $tb.Tag = $s
        $tb.Style = $script:Win.FindResource('SiteToggle')
        $tb.IsChecked = $script:SelSites.Contains($s)
        $tb.Add_Click({
            param($sender, $e)
            if ($sender.IsChecked) { if (-not $script:SelSites.Contains($sender.Tag)) { $script:SelSites.Add($sender.Tag) } }
            else { [void]$script:SelSites.Remove($sender.Tag) }
            Update-Preview
        })
        [void]$WrapSites.Children.Add($tb)
    }
    $LblSiteCount.Text = "$(@($script:Config.Sites).Count) sites"
    Update-NasVilleList
    Update-SiteFilter
    Update-Preview
}
 
function Build-Profiles {
    $PnlProfiles.Children.Clear()
    foreach ($k in @($script:SelProfiles)) { if (-not ($script:Config.Profiles | Where-Object { $_.Key -eq $k })) { [void]$script:SelProfiles.Remove($k) } }
    foreach ($p in $script:Config.Profiles) {
        $cb = New-Object Windows.Controls.CheckBox
        $cb.Content = $p.Label; $cb.Tag = $p.Key; $cb.IsChecked = $script:SelProfiles.Contains($p.Key)
        $cb.Margin = New-Object Windows.Thickness(10, 9, 10, 9)
        $sfx = if ($p.Suffix) { "$($script:Config.Prefix)_<site>_$($script:Config.RssSuffix) + _$($p.Suffix)" } else { "$($script:Config.Prefix)_<site>_$($script:Config.RssSuffix)" }
        $cb.ToolTip = $sfx
        $cb.Add_Click({
            param($sender, $e)
            if ($sender.IsChecked) { if (-not $script:SelProfiles.Contains($sender.Tag)) { $script:SelProfiles.Add($sender.Tag) } }
            else { [void]$script:SelProfiles.Remove($sender.Tag) }
            Update-Preview
        })
        $bd = New-Object Windows.Controls.Border
        $bd.BorderBrush = $script:BrushConv.ConvertFromString('#CBD5E1'); $bd.BorderThickness = New-Object Windows.Thickness(1)
        $bd.CornerRadius = New-Object Windows.CornerRadius(6); $bd.Margin = New-Object Windows.Thickness(0, 0, 0, 8)
        $bd.Child = $cb
        [void]$PnlProfiles.Children.Add($bd)
    }
    Update-Preview
}
 
function Add-Site([string]$Name) {
    $Name = ($Name -replace '\s+', ' ').Trim()
    if (-not $Name) { return $false }
    if (-not (ConvertTo-SiteSlug $Name)) { Write-Log "Nom de site invalide : '$Name'" 'WARN'; return $false }
    if (@($script:Config.Sites) | Where-Object { $_ -ieq $Name }) { Write-Log "Le site '$Name' existe déjà." 'WARN'; return $false }
    $script:Config.Sites = @($script:Config.Sites) + $Name
    Save-Config; Build-Sites
    Write-Log "Site ajouté : $Name (groupes : $($script:Config.Prefix)_$(ConvertTo-SiteSlug $Name)_*)" 'OK'
    $true
}
#endregion
 
#region ===== Boîtes de dialogue ================================================================
function Show-SettingsDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paramétrer les profils" Width="520" SizeToContent="Height" ResizeMode="NoResize" Background="#F1F5F9" FontFamily="Segoe UI" FontSize="13">
  <StackPanel Margin="20">
    <TextBlock Text="Format du nom de groupe : {préfixe}_{site}_{suffixe}" FontWeight="Bold" Margin="0,0,0,12"/>
    <StackPanel x:Name="Rows"/>
    <TextBlock x:Name="Ex" Foreground="#475569" FontFamily="Consolas" Margin="0,10,0,0"/>
    <TextBlock Text="Un suffixe vide = le profil ne reçoit que le groupe commun (RSS)." Foreground="#64748B" FontSize="11" Margin="0,6,0,0"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0"/>
      <Button x:Name="BtnOk" Content="Enregistrer"/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $rows = $w.FindName('Rows'); $ex = $w.FindName('Ex'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel')
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0B63C5'); $cancel.Background = $script:BrushConv.ConvertFromString('#64748B')
 
    $boxes = @{}
    $addRow = {
        param($key, $label, $value)
        $dp = New-Object Windows.Controls.DockPanel; $dp.Margin = New-Object Windows.Thickness(0, 0, 0, 8)
        $tb = New-Object Windows.Controls.TextBlock; $tb.Text = $label; $tb.Width = 230; $tb.VerticalAlignment = 'Center'
        $tx = New-Object Windows.Controls.TextBox; $tx.Text = $value; $tx.Padding = New-Object Windows.Thickness(6, 5, 6, 5)
        [void]$dp.Children.Add($tb); [void]$dp.Children.Add($tx); [void]$rows.Children.Add($dp)
        $boxes[$key] = $tx
    }
    & $addRow '__prefix' 'Préfixe' $script:Config.Prefix
    & $addRow '__rss' 'Suffixe commun (tous profils)' $script:Config.RssSuffix
    foreach ($p in $script:Config.Profiles) { & $addRow $p.Key $p.Label $p.Suffix }
 
    $refresh = {
        $first = $script:Config.Profiles | Select-Object -First 1
        $ex.Text = "Exemple : $($boxes['__prefix'].Text)_lyon_$($boxes['__rss'].Text) / $($boxes['__prefix'].Text)_lyon_$($boxes[$first.Key].Text)"
    }
    foreach ($tx in $boxes.Values) { $tx.Add_TextChanged($refresh) }
    & $refresh
 
    $ok.Add_Click({
        $valid = $true
        foreach ($k in $boxes.Keys) {
            $v = $boxes[$k].Text.Trim()
            if ($v -notmatch '^[A-Za-z0-9_\-]*$' -or (($k -eq '__prefix' -or $k -eq '__rss') -and -not $v)) { $valid = $false; $boxes[$k].BorderBrush = [Windows.Media.Brushes]::Red }
        }
        if (-not $valid) { [void][Windows.MessageBox]::Show($w, "Caractères autorisés : lettres, chiffres, '-' et '_'. Préfixe et suffixe commun obligatoires.", 'Valeur invalide', 'OK', 'Warning'); return }
        $script:Config.Prefix = $boxes['__prefix'].Text.Trim()
        $script:Config.RssSuffix = $boxes['__rss'].Text.Trim()
        foreach ($p in $script:Config.Profiles) { $p.Suffix = $boxes[$p.Key].Text.Trim() }
        $w.DialogResult = $true
    })
    $cancel.Add_Click({ $w.DialogResult = $false })
 
    if ($w.ShowDialog()) {
        Save-Config
        $script:ChoiceMemory = @{}
        Import-GroupCache      # le préfixe / suffixe commun ont pu changer : recharger les groupes de référence
        Build-Profiles; Update-Memberships; Update-NasGroups
        Write-Log 'Paramètres des profils enregistrés.' 'OK'
    }
}
 
function Show-SitesDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gérer les sites" Width="420" Height="430" ResizeMode="NoResize" Background="#F1F5F9" FontFamily="Segoe UI" FontSize="13">
  <DockPanel Margin="20">
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="BtnDel" Content="Supprimer la sélection" Margin="0,0,8,0"/>
      <Button x:Name="BtnClose" Content="Fermer"/>
    </StackPanel>
    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
      <Button x:Name="BtnAdd" DockPanel.Dock="Right" Content="Ajouter" Margin="8,0,0,0"/>
      <TextBox x:Name="TxtNew" Padding="6,6"/>
    </DockPanel>
    <ListBox x:Name="LbSites" SelectionMode="Extended"/>
  </DockPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $lb = $w.FindName('LbSites'); $txt = $w.FindName('TxtNew')
    $btns = @{ Add = $w.FindName('BtnAdd'); Del = $w.FindName('BtnDel'); Close = $w.FindName('BtnClose') }
    $cols = @{ Add = '#0B63C5'; Del = '#DC2626'; Close = '#64748B' }
    foreach ($k in $btns.Keys) { $btns[$k].Style = $script:Win.FindResource('Btn'); $btns[$k].Background = $script:BrushConv.ConvertFromString($cols[$k]) }
    $fill = { $lb.ItemsSource = $null; $lb.ItemsSource = @($script:Config.Sites) }
    & $fill
    $btns.Add.Add_Click({ if (Add-Site $txt.Text) { $txt.Clear(); & $fill } })
    $btns.Del.Add_Click({
        $sel = @($lb.SelectedItems)
        if ($sel.Count -eq 0) { return }
        if ([Windows.MessageBox]::Show($w, "Supprimer $($sel.Count) site(s) de la liste ?`n(Les groupes AD ne sont pas modifiés.)", 'Confirmation', 'YesNo', 'Question') -ne 'Yes') { return }
        $script:Config.Sites = @($script:Config.Sites | Where-Object { $sel -notcontains $_ })
        Save-Config; Build-Sites; & $fill
        Write-Log "Site(s) retiré(s) de la liste : $($sel -join ', ')" 'INFO'
    })
    $btns.Close.Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
}
#endregion
 
#region ===== Actions : attribution / retrait ====================================================
function Invoke-Assign {
    $users  = @($script:Selected.Values)
    $groups = @($script:TargetGroups)
    $total  = $users.Count * $groups.Count
    $subst  = @($script:GroupItems | Where-Object { $_.Include -and -not $_.Found } | ForEach-Object { "$($_.Target)  =>  $($_.Resolved)" })
    $skip   = @($script:GroupItems | Where-Object { -not $_.Include } | ForEach-Object { $_.Target })
    $msg = "Attribuer $($groups.Count) groupe(s) à $($users.Count) utilisateur(s) ($total opération(s)) ?`n`n" + ($groups -join "`n")
    if ($subst.Count -gt 0) { $msg += "`n`nSubstitutions retenues manuellement :`n" + ($subst -join "`n") }
    if ($skip.Count -gt 0)  { $msg += "`n`nIgnorés (introuvables / décochés) :`n" + ($skip -join "`n") }
    if ([Windows.MessageBox]::Show($script:Win, $msg, 'Confirmer l''attribution', 'YesNo', 'Question') -ne 'Yes') { return }
 
    $script:Busy = $true; $BtnAssign.IsEnabled = $false
    $ok = 0; $already = 0; $err = 0
    Write-Log "Attribution : $($users.Count) utilisateur(s) × $($groups.Count) groupe(s)$(if ($script:DemoMode) { ' [DÉMO]' } else { " via $($script:AdServer)" })" 'INFO'
    foreach ($s in $subst) { Write-Log "Substitution retenue : $s" 'WARN' }
    foreach ($s in $skip)  { Write-Log "Groupe ignoré : $s" 'WARN' }
    foreach ($g in $groups) {
        $gObj = $null
        if (-not $script:DemoMode) {   # contrôle final au moment de l'écriture (le cache a pu devenir périmé)
            try { $gObj = Get-ADGroup -Filter "Name -eq '$($g -replace "'", "''")'" -Server $script:AdServer -ErrorAction Stop } catch { $gObj = $null }
            if (-not $gObj) { Write-Log "Groupe introuvable dans l'AD : $g (à créer au préalable)" 'ERR'; $err += $users.Count; continue }
        }
        foreach ($u in $users) {
            try {
                switch (Add-NasMembership $u $g $gObj) {
                    'ADDED'  { $ok++;      Write-Log "$($u.Sam) ajouté à $g" 'OK' }
                    'EXISTS' { $already++; Write-Log "$($u.Sam) est déjà membre de $g" 'WARN' }
                }
            } catch { $err++; Write-Log "Échec $($u.Sam) -> ${g} : $($_.Exception.Message)" 'ERR' }
        }
    }
    Write-Log "Terminé : $ok ajout(s), $already déjà membre(s), $err erreur(s)." $(if ($err) { 'WARN' } else { 'OK' })
    $script:Busy = $false
    Update-Memberships; Update-Preview
}
 
function Invoke-Remove {
    $sel = @($script:Members | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { return }
    $msg = "Retirer $($sel.Count) appartenance(s) ?`n`n" + (($sel | ForEach-Object { "$($_.Sam)  ->  $($_.Group)" }) -join "`n")
    if ([Windows.MessageBox]::Show($script:Win, $msg, 'Confirmer le retrait', 'YesNo', 'Warning') -ne 'Yes') { return }
    $script:Busy = $true; $BtnRemove.IsEnabled = $false
    $ok = 0; $err = 0
    foreach ($m in $sel) {
        try { Remove-NasMembership $m.Sam $m.Group; $ok++; Write-Log "$($m.Sam) retiré de $($m.Group)" 'OK' }
        catch { $err++; Write-Log "Échec retrait $($m.Sam) de $($m.Group) : $($_.Exception.Message)" 'ERR' }
    }
    Write-Log "Retrait terminé : $ok réussi(s), $err erreur(s)." $(if ($err) { 'WARN' } else { 'OK' })
    $script:Busy = $false
    Update-Memberships
}
#endregion
 
#region ===== NAS : interface (cible, pré-contrôle, déploiement, audit) =================================
$script:NasGroupItems = @()
$script:NasGroupMap   = @{}
$script:NasAudit      = @()
$script:FixKeys       = @()
$script:CodeEdited    = $false
$script:NasRunning    = $false
 
function Show-Msg([string]$Text, [string]$Title = 'Information', [string]$Icon = 'Warning') {
    [void][Windows.MessageBox]::Show($script:Win, $Text, $Title, 'OK', $Icon)
}
 
function Step-Ui([string]$Text = '') {
    $script:StepDone++
    if ($script:StepTotal -gt 0) { $PbDeploy.Value = [Math]::Min(100, 100 * $script:StepDone / $script:StepTotal) }
    if ($Text) { $LblProgress.Text = $Text }
    Update-UI
}
 
function Get-NasRootName {
    if ($RbExisting.IsChecked) { return $CmbExisting.Text.Trim() }
    $n = [int][Math]::Round($SldNum.Value)
    '{0}{1}-{2}' -f $script:Config.Nas.RootPrefix, $n.ToString("D$($script:Config.Nas.Digits)"), $TxtSiteCode.Text.Trim().ToUpperInvariant()
}
 
function Get-SuggestedSiteCode([string]$Ville) {
    $s = (ConvertTo-SiteSlug $Ville) -replace '[^a-z0-9]', ''
    if ($s.Length -gt 5) { $s = $s.Substring(0, 5) }
    $s.ToUpperInvariant()
}
 
# Retourne un message d'erreur, ou $null si la saisie est valide
function Test-NasInputs {
    $srv = $CmbServer.Text.Trim(); $drv = "$($CmbDrive.SelectedItem)"
    if ($srv -notmatch '^[A-Za-z0-9][A-Za-z0-9\-\.]{0,251}$') { return 'Nom de serveur invalide.' }
    if ($drv -notmatch '^[A-Za-z]$') { return 'Lettre de lecteur invalide.' }
    if ($RbExisting.IsChecked) {
        if ($CmbExisting.Text.Trim() -notmatch '^[A-Za-z0-9][A-Za-z0-9_\-\. ]{0,79}$') { return 'Dossier racine du NAS existant invalide ou non renseigné.' }
    } else {
        if ($TxtSiteCode.Text.Trim() -notmatch '^[A-Za-z0-9\-]{1,20}$') { return 'Code site invalide (lettres, chiffres, tiret ; 20 max).' }
        if ($SldNum.Value -lt 1 -or $SldNum.Value -gt $script:Config.Nas.MaxNumber) { return "N° de NAS hors limites (1 à $($script:Config.Nas.MaxNumber))." }
    }
    if ($ChkAcl.IsChecked -and -not $CmbVille.Text.Trim()) { return 'La ville (nom des groupes AD) est requise pour appliquer les droits.' }
    return $null
}
 
function Get-NasPlan {
    $err  = Test-NasInputs
    $srv  = $CmbServer.Text.Trim(); $drv = "$($CmbDrive.SelectedItem)".ToUpperInvariant()
    $root = Get-NasRootName
    $groups = @{}
    foreach ($k in 'rss', 'direction', 'commercial', 'compta', 'maint') {
        $it = $script:NasGroupMap[$k]
        $groups[$k] = if ($it -and $it.Include) { $it.Resolved } else { $null }
    }
    [pscustomobject]@{
        Error = $err; Mode = $(if ($RbExisting.IsChecked) { 'Existant' } else { 'Nouveau' })
        Target = (Resolve-NasTarget $srv $drv $root); Ville = $CmbVille.Text.Trim(); Groups = $groups
        Tree = @($script:Config.Nas.Tree)
        DoTree = [bool]$ChkTree.IsChecked; DoAcl = [bool]$ChkAcl.IsChecked; DoOwner = [bool]$ChkOwner.IsChecked
        DoShare = [bool]$ChkShare.IsChecked; ABE = [bool]$ChkAbe.IsChecked; Report = [bool]$ChkReport.IsChecked
        Sim = ([bool]$ChkSim.IsChecked -or $script:DemoMode); SkipMissing = [bool]$ChkSkipMissing.IsChecked; OnlyKeys = $null
    }
}
 
function Update-NasVilleList {
    if (-not $CmbVille) { return }
    $t = $CmbVille.Text
    $CmbVille.ItemsSource = @($script:Config.Sites)
    $CmbVille.Text = $t
}
 
function Restore-GroupChoice($It) {
    $mem = $script:ChoiceMemory[$It.Target]
    if (-not $mem) { return }
    if (-not $It.Found -and $mem.Chosen) {
        $m = @($It.Suggestions | Where-Object { $_.Name -ieq $mem.Chosen }) | Select-Object -First 1
        if ($m) { $It.Chosen = $m }
    }
    $It.UserInclude = [bool]$mem.Include
}
 
function Save-GroupChoice($It) {
    $script:ChoiceMemory[$It.Target] = @{ Chosen = $(if ($It.Chosen) { $It.Chosen.Name } else { $null }); Include = $It.UserInclude }
}
 
# Vérifie dans l'AD les 5 groupes du site (suggestions si absents)
function Update-NasGroups {
    if (-not $CmbVille) { return }
    $ville = $CmbVille.Text.Trim()
    $items = New-Object 'System.Collections.Generic.List[object]'
    $script:NasGroupMap = @{}
    if ($ville) {
        $names = Get-NasGroupNames $ville
        foreach ($k in $names.Keys) {
            $it = New-GroupItem $names[$k]
            Restore-GroupChoice $it
            $it.add_Changed({ param($s, $e) Save-GroupChoice $s; Update-NasState })
            $items.Add($it); $script:NasGroupMap[$k] = $it
        }
    }
    $script:NasGroupItems = $items.ToArray()
    $ItemsNasGroups.ItemsSource = $script:NasGroupItems
    Update-NasState
}
 
function Update-NasTarget {
    if (-not $LblNasTarget) { return }
    $srv = $CmbServer.Text.Trim(); $drv = "$($CmbDrive.SelectedItem)"
    $root = Get-NasRootName
    $loc  = "$drv`:\$root"
    $LblNasTarget.Text  = "\\$srv\$root"
    $LblNasTarget2.Text = "Dossier sur le serveur : $loc   |   Accès administratif : \\$srv\$drv`$\$root"
    $LblAuditTarget.Text = "Cible : \\$srv\$root ($loc)   -   ville / groupes : $($CmbVille.Text.Trim())"
    Update-NasState
}
 
function Update-NasState {
    if (-not $BtnDeploy) { return }
    $items = @($script:NasGroupItems)
    $unres = @($items | Where-Object { -not $_.Resolved }).Count
    $okN   = @($items | Where-Object { $_.Found }).Count
    $fxN   = @($items | Where-Object { -not $_.Found -and $_.Chosen }).Count
    $LblNasGroupsHint.Text = if ($items.Count -eq 0) { 'Renseignez la ville pour vérifier les groupes AD requis.' }
                             else { "$($items.Count) groupe(s) requis : $okN trouvé(s), $fxN remplacé(s) par suggestion, $unres introuvable(s)." }
    $LblNasGroupsHint.Foreground = $script:BrushConv.ConvertFromString($(if ($unres -gt 0) { '#B45309' } else { '#64748B' }))
    $valid = ($null -eq (Test-NasInputs))
    $gate  = (-not $ChkAcl.IsChecked) -or ($items.Count -gt 0 -and ($unres -eq 0 -or $ChkSkipMissing.IsChecked))
    $steps = [bool]($ChkTree.IsChecked -or $ChkAcl.IsChecked -or $ChkShare.IsChecked)
    $idle  = -not $script:NasRunning
    $BtnDeploy.IsEnabled   = ($valid -and $gate -and $steps -and $idle)
    $BtnPrecheck.IsEnabled = ($valid -and $idle)
    $BtnAudit.IsEnabled    = ($valid -and $idle)
    $BtnFixAudit.IsEnabled = ($idle -and @($script:FixKeys).Count -gt 0)
    $BtnExportAudit.IsEnabled = ($idle -and @($script:NasAudit).Count -gt 0)
}
 
function Set-NasMode {
    $new = [bool]$RbNew.IsChecked
    $PnlExisting.Visibility = if ($new) { 'Collapsed' } else { 'Visible' }
    $PnlNewName.Visibility  = if ($new) { 'Visible' } else { 'Collapsed' }
    $ChkTree.IsChecked = $new; $ChkAcl.IsChecked = $true; $ChkOwner.IsChecked = $new; $ChkShare.IsChecked = $true
    Update-NasTarget
}
 
function Set-NasBusy([bool]$On, [string]$Label = '') {
    $script:NasRunning = $On; $script:Busy = $On
    $TabMain.IsEnabled = -not $On; $MenuMain.IsEnabled = -not $On
    $PnlRun.Visibility = if ($On) { 'Visible' } else { 'Collapsed' }
    $BtnCancel.IsEnabled = $On
    if ($On) { $PbDeploy.Value = 0; $LblProgress.Text = $Label; $script:Cancel = $false }
    Update-NasState
    Update-UI
}
 
function Update-NasExisting {
    $srv = $CmbServer.Text.Trim(); $drv = "$($CmbDrive.SelectedItem)"
    if ($srv -notmatch '^[A-Za-z0-9][A-Za-z0-9\-\.]{0,251}$' -or $drv -notmatch '^[A-Za-z]$') { Write-Log 'Serveur ou lecteur invalide.' 'WARN'; return }
    Set-NasBusy $true 'Détection des NAS existants...'
    try {
        $roots = @(Get-NasExistingRoots $srv $drv)
        $CmbExisting.ItemsSource = $roots
        Write-Log "$($roots.Count) NAS détecté(s) sur \\$srv\$drv`$" 'INFO'
    } catch { Write-Log "Détection impossible : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
}
 
function Invoke-NasPrecheck($Plan) {
    $T = $Plan.Target
    $script:SidCache = @{}; $script:DirCache = @{}
    $out = New-Object 'System.Collections.Generic.List[object]'
    $add = { param($l, $s, $m) $out.Add((New-Object NasCheckItem -Property @{ Level = $l; Scope = $s; Message = $m; Key = '' })) }
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if ($isAdmin) { & $add 'OK' 'Session' 'Session élevée (administrateur).' } else { & $add 'WARN' 'Session' 'Session non élevée : relancez le script en administrateur (icacls /setowner, SMB).' }
    $reach = $true
    if ($script:DemoMode) { & $add 'INFO' 'Démo' 'Mode démo : contrôles serveur simulés (aucun accès réseau).'; $reach = $false }
    elseif ($T.IsLocal) { & $add 'OK' $T.Server 'Serveur local : aucun accès réseau nécessaire.' }
    elseif (Test-TcpPort $T.Server 445) { & $add 'OK' $T.Server 'Serveur joignable (SMB 445).' }
    else { & $add 'ERR' $T.Server 'Serveur injoignable (TCP 445) : vérifiez le nom, le DNS et le pare-feu.'; $reach = $false }
    if ($reach) {
        if ([IO.Directory]::Exists($T.DrivePath)) { & $add 'OK' "$($T.Drive):" "Lecteur accessible ($($T.DrivePath))." }
        else { & $add 'ERR' "$($T.Drive):" "Lecteur inaccessible : $($T.DrivePath) (partage administratif / droits)."; $reach = $false }
    }
    if ($reach) {
        $exists = [IO.Directory]::Exists($T.WorkPath)
        if ($Plan.Mode -eq 'Nouveau') {
            if ($exists) { & $add 'WARN' $T.Root 'Le dossier racine existe déjà : contenu conservé, droits réécrits. Passez en mode « NAS existant » si c''est voulu.' }
            else { & $add 'OK' $T.Root 'Dossier racine libre (sera créé).' }
        } else {
            if ($exists) { & $add 'OK' $T.Root 'Dossier racine existant.' } else { & $add 'ERR' $T.Root "Dossier racine introuvable : $($T.WorkPath)" }
        }
        if ($Plan.DoTree) {
            $missing = @($Plan.Tree | Where-Object { -not (Resolve-NasPath $T.WorkPath $_).Exists }).Count
            & $add 'INFO' 'Arborescence' "$missing dossier(s) à créer, $(@($Plan.Tree).Count - $missing) déjà existant(s)."
        }
    }
    if ($Plan.DoAcl) {
        foreach ($g in $script:NasGroupItems) {
            switch ($g.State) {
                'OK'    { & $add 'OK' $g.Target "Groupe existant dans l'AD." }
                'FIXED' { & $add 'WARN' $g.Target "Substitution retenue manuellement : $($g.Resolved)" }
                default { & $add 'ERR' $g.Target $g.Detail }
            }
        }
        $scan = "$(Get-NasDomainName)\$($script:Config.Nas.ScanAccount)"
        if (Resolve-AccountSid $scan) { & $add 'OK' $scan 'Compte scan résolu.' } else { & $add 'ERR' $scan 'Compte scan introuvable.' }
        if (Get-DomainAdminsSid) { & $add 'OK' 'Admins du domaine' 'SID résolu.' } else { & $add 'ERR' 'Admins du domaine' 'SID introuvable.' }
    }
    if ($Plan.DoShare -and $reach) {
        try {
            $ci = Get-CimArgs $T.Server
            $ex = Get-SmbShare -Name $T.Root -ErrorAction SilentlyContinue @ci
            if (-not $ex) { & $add 'OK' 'Partage' "Partage $($T.SharePath) à créer." }
            elseif ($ex.Path.TrimEnd('\') -eq $T.LocalPath.TrimEnd('\')) { & $add 'WARN' 'Partage' 'Partage déjà présent : il sera mis à jour (énumération, droits).' }
            else { & $add 'ERR' 'Partage' "Un partage du même nom pointe ailleurs : $($ex.Path)" }
        } catch { & $add 'ERR' 'Partage' "Gestion SMB distante impossible (WinRM/DCOM) : $($_.Exception.Message)" }
    }
    $out.ToArray()
}
 
function Start-NasPrecheck {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    Set-NasBusy $true 'Pré-contrôle...'
    try {
        $items = @(Invoke-NasPrecheck $plan)
        $ItemsChecks.ItemsSource = $items
        $e = @($items | Where-Object { $_.Level -eq 'ERR' }).Count; $w = @($items | Where-Object { $_.Level -eq 'WARN' }).Count
        Write-Log "Pré-contrôle \\$($plan.Target.Server)\$($plan.Target.Root) : $e erreur(s), $w avertissement(s)." $(if ($e) { 'ERR' } elseif ($w) { 'WARN' } else { 'OK' })
    } catch { Write-Log "Pré-contrôle impossible : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
}
 
function Start-NasDeploy {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    $steps = @()
    if ($plan.DoTree)  { $steps += "Créer l'arborescence ($(@($plan.Tree).Count + 1) dossiers)" }
    if ($plan.DoAcl)   { $steps += 'Appliquer les droits NTFS (héritage coupé, ACL réécrites)' }
    if ($plan.DoOwner) { $steps += 'Propriétaire = Admins du domaine (récursif)' }
    if ($plan.DoShare) { $steps += "Créer / mettre à jour le partage SMB (ABE = $($plan.ABE))" }
    $msg = "Mode : $($plan.Mode)`nCible : $($plan.Target.SharePath)`nDossier serveur : $($plan.Target.LocalPath)`nVille / groupes : $($plan.Ville)`n`n" + (($steps | ForEach-Object { " - $_" }) -join "`n")
    if ($plan.Sim) { $msg += "`n`nSIMULATION : aucune écriture ne sera effectuée." } else { $msg += "`n`nLes ACL des dossiers du modèle seront REMPLACÉES." }
    if ([Windows.MessageBox]::Show($script:Win, $msg, 'Confirmer le déploiement', 'YesNo', $(if ($plan.Sim) { 'Information' } else { 'Warning' })) -ne 'Yes') { return }
    Set-NasBusy $true 'Déploiement en cours...'
    try { [void](Invoke-NasDeploy $plan) }
    catch { Write-Log "Déploiement interrompu : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
}
 
function Start-NasAudit {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    Set-NasBusy $true 'Audit en cours...'
    try {
        $script:NasAudit = @(Invoke-NasAudit $plan)
        $GridAudit.ItemsSource = $script:NasAudit
        $e = @($script:NasAudit | Where-Object { $_.Level -eq 'ERR' }).Count
        $w = @($script:NasAudit | Where-Object { $_.Level -eq 'WARN' }).Count
        $o = @($script:NasAudit | Where-Object { $_.Level -eq 'OK' }).Count
        $script:FixKeys = @($script:NasAudit | Where-Object { $_.Key } | ForEach-Object { $_.Key } | Select-Object -Unique)
        $LblAuditSummary.Text = "\\$($plan.Target.Server)\$($plan.Target.Root) : $e erreur(s), $w avertissement(s), $o contrôle(s) conforme(s)."
        $BtnFixAudit.Content = "Corriger ($(@($script:FixKeys).Count))"
        Write-Log "Audit : $e erreur(s), $w avertissement(s), $o conforme(s)." $(if ($e) { 'ERR' } elseif ($w) { 'WARN' } else { 'OK' })
    } catch { Write-Log "Audit impossible : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
}
 
function Start-NasFix {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    $keys = @($script:FixKeys)
    if ($keys.Count -eq 0) { return }
    $msg = "Réappliquer le modèle de droits sur $($keys.Count) dossier(s) en écart ?`n`n" + ($keys -join "`n") + "`n`nLes ACL de ces dossiers seront REMPLACÉES (propriétaire inchangé)."
    if ([Windows.MessageBox]::Show($script:Win, $msg, 'Confirmer la correction', 'YesNo', 'Warning') -ne 'Yes') { return }
    $plan.DoTree = $false; $plan.DoShare = $false; $plan.DoOwner = $false; $plan.DoAcl = $true; $plan.Report = $false; $plan.OnlyKeys = $keys
    Set-NasBusy $true 'Correction en cours...'
    try { [void](Invoke-NasDeploy $plan) }
    catch { Write-Log "Correction interrompue : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
    Start-NasAudit
}
 
function Export-NasAudit {
    if (@($script:NasAudit).Count -eq 0) { return }
    try {
        if (-not (Test-Path -LiteralPath $script:ReportDir)) { New-Item -ItemType Directory -Path $script:ReportDir -Force | Out-Null }
        $f = Join-Path $script:ReportDir ('Audit_NAS_{0:yyyyMMdd_HHmmss}.csv' -f (Get-Date))
        $script:NasAudit | Select-Object Level, Scope, Message | Export-Csv -LiteralPath $f -NoTypeInformation -Delimiter ';' -Encoding UTF8
        Write-Log "Audit exporté : $f" 'OK'
        Start-Process explorer.exe -ArgumentList "/select,`"$f`""
    } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR' }
}
 
function Get-NasModelText {
    $lbl = @{ rss = 'RSS'; direction = 'Direction'; commercial = 'Commercial'; compta = 'Facturation'; maint = 'Maintenance'; scanadmin = $script:Config.Nas.ScanAccount }
    $pre = @{ RX_Folder = 'lecture (ce dossier)'; RXW_Folder = 'lecture/écriture (ce dossier)'; Modify_Children = 'modification (sous-dossiers et fichiers)'; Modify_All = 'modification (tout)' }
    $sb  = New-Object Text.StringBuilder
    [void]$sb.AppendLine('Sur chaque dossier du modèle : héritage coupé, propriétaire Admins du domaine,')
    [void]$sb.AppendLine('contrôle total pour SYSTEM, Administrateurs et Admins du domaine, puis :')
    [void]$sb.AppendLine('')
    foreach ($e in (Get-NasAclModel)) {
        [void]$sb.AppendLine("$($e.Key) :")
        foreach ($g in $e.Grants) { [void]$sb.AppendLine("    - $($lbl[$g[0]]) : " + ((@($g[1..($g.Count - 1)]) | ForEach-Object { $pre[$_] }) -join ' + ')) }
    }
    $sb.ToString()
}
 
# --- Initialisation de l'onglet -------------------------------------------------------------------
function Initialize-NasUi([switch]$KeepValues) {
    $n = $script:Config.Nas
    $CmbServer.ItemsSource = @($n.Servers)
    $CmbDrive.ItemsSource  = @([char[]](67..90) | ForEach-Object { [string]$_ })
    $SldNum.Maximum = [double]$n.MaxNumber
    if (-not $KeepValues) {
        $CmbServer.Text = $n.Server
        $CmbDrive.SelectedItem = "$($n.Drive)".ToUpperInvariant()
        $ItemsNasGroups.ItemTemplate = $ItemsGroups.ItemTemplate    # même ligne de vérification que l'onglet Droits utilisateurs
        if ($script:DemoMode) { $ChkSim.IsChecked = $true; $ChkSim.IsEnabled = $false; $ChkSim.Content = 'Simulation (imposée en mode démo)' }
        Update-NasVilleList
        Set-NasMode
        Update-NasGroups
    }
    Update-NasTarget
}
 
# --- Dialogues ------------------------------------------------------------------------------------
function Show-NasSettingsDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paramètres NAS" Width="580" SizeToContent="Height" ResizeMode="NoResize" Background="#F1F5F9" FontFamily="Segoe UI" FontSize="13">
  <StackPanel Margin="20">
    <StackPanel x:Name="Rows"/>
    <CheckBox x:Name="ChkAbeDef" Content="Énumération basée sur l'accès (ABE) cochée par défaut" Margin="0,4,0,0"/>
    <TextBlock Text="Le domaine NetBIOS est détecté automatiquement (Get-ADDomain) ; la valeur ci-dessus ne sert qu'en secours." Foreground="#64748B" FontSize="11" Margin="0,8,0,0" TextWrapping="Wrap"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0"/>
      <Button x:Name="BtnOk" Content="Enregistrer"/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $rows = $w.FindName('Rows'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel'); $abe = $w.FindName('ChkAbeDef')
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0B63C5'); $cancel.Background = $script:BrushConv.ConvertFromString('#64748B')
    $n = $script:Config.Nas
    $abe.IsChecked = [bool]$n.ShareABE
    $boxes = [ordered]@{}
    $defs = @(
        @('Domain', 'Domaine NetBIOS (secours)', $n.Domain), @('Server', 'Serveur par défaut', $n.Server),
        @('Servers', 'Serveurs connus (virgules)', (@($n.Servers) -join ', ')), @('Drive', 'Lecteur par défaut (lettre)', $n.Drive),
        @('RootPrefix', 'Préfixe du dossier racine', $n.RootPrefix), @('Digits', 'Chiffres du n° (1 à 5)', $n.Digits),
        @('MaxNumber', 'N° maximum (1 à 9999)', $n.MaxNumber), @('ScanAccount', 'Compte scan (sans domaine)', $n.ScanAccount)
    )
    foreach ($d in $defs) {
        $dp = New-Object Windows.Controls.DockPanel; $dp.Margin = New-Object Windows.Thickness(0, 0, 0, 8)
        $tb = New-Object Windows.Controls.TextBlock; $tb.Text = $d[1]; $tb.Width = 220; $tb.VerticalAlignment = 'Center'
        $tx = New-Object Windows.Controls.TextBox; $tx.Text = "$($d[2])"; $tx.Padding = New-Object Windows.Thickness(6, 5, 6, 5)
        [void]$dp.Children.Add($tb); [void]$dp.Children.Add($tx); [void]$rows.Children.Add($dp)
        $boxes[$d[0]] = $tx
    }
    $ok.Add_Click({
        $v = @{}; foreach ($k in $boxes.Keys) { $v[$k] = $boxes[$k].Text.Trim() }
        $msg = $null
        if ($v.Domain -notmatch '^[A-Za-z0-9\-_]{1,15}$') { $msg = 'Domaine NetBIOS invalide.' }
        elseif ($v.Server -notmatch '^[A-Za-z0-9][A-Za-z0-9\-\.]{0,251}$') { $msg = 'Serveur par défaut invalide.' }
        elseif ($v.Drive -notmatch '^[A-Za-z]$') { $msg = 'Lecteur invalide (une lettre).' }
        elseif ($v.RootPrefix -notmatch '^[A-Za-z0-9_\-]{1,10}$') { $msg = 'Préfixe invalide.' }
        elseif ($v.Digits -notmatch '^[1-5]$') { $msg = 'Nombre de chiffres : 1 à 5.' }
        elseif ($v.MaxNumber -notmatch '^\d{1,4}$' -or [int]$v.MaxNumber -lt 1) { $msg = 'N° maximum : 1 à 9999.' }
        elseif ($v.ScanAccount -notmatch '^[A-Za-z0-9\.\-_\$]{1,64}$') { $msg = 'Compte scan invalide.' }
        $list = @($v.Servers -split '\s*,\s*' | Where-Object { $_ })
        if (-not $msg -and ($list | Where-Object { $_ -notmatch '^[A-Za-z0-9][A-Za-z0-9\-\.]{0,251}$' })) { $msg = 'Liste de serveurs invalide.' }
        if ($msg) { [void][Windows.MessageBox]::Show($w, $msg, 'Valeur invalide', 'OK', 'Warning'); return }
        if ($list -notcontains $v.Server) { $list = @($v.Server) + $list }
        $c = $script:Config.Nas
        $c.Domain = $v.Domain; $c.Server = $v.Server; $c.Servers = $list; $c.Drive = $v.Drive.ToUpperInvariant()
        $c.RootPrefix = $v.RootPrefix; $c.Digits = [int]$v.Digits; $c.MaxNumber = [int]$v.MaxNumber; $c.ScanAccount = $v.ScanAccount
        $c.ShareABE = [bool]$abe.IsChecked
        $w.DialogResult = $true
    })
    $cancel.Add_Click({ $w.DialogResult = $false })
    if ($w.ShowDialog()) {
        Save-Config
        $ChkAbe.IsChecked = [bool]$script:Config.Nas.ShareABE
        Initialize-NasUi -KeepValues
        Update-NasGroups
        Write-Log 'Paramètres NAS enregistrés.' 'OK'
    }
}
 
function Show-TreeDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Modèle d'arborescence NAS" Width="780" Height="660" Background="#F1F5F9" FontFamily="Segoe UI" FontSize="13">
  <DockPanel Margin="16">
    <TextBlock DockPanel.Dock="Top" Text="Un chemin relatif par ligne (séparateur \). Les droits portent sur les 7 dossiers de premier niveau du modèle (Comptabilite, Commercial, Scan, ScanDirection, Systeme_Qualite, Maintenance_et_Securite, Pilotage_Qualite) : ne les renommez pas." TextWrapping="Wrap" Foreground="#475569" Margin="0,0,0,8"/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="BtnReset" Content="Valeurs d'origine" Margin="0,0,8,0"/>
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0"/>
      <Button x:Name="BtnOk" Content="Enregistrer"/>
    </StackPanel>
    <TextBox x:Name="TxtTree" AcceptsReturn="True" FontFamily="Consolas" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
  </DockPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $tx = $w.FindName('TxtTree'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel'); $reset = $w.FindName('BtnReset')
    foreach ($b in $ok, $cancel, $reset) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0B63C5'); $cancel.Background = $script:BrushConv.ConvertFromString('#64748B'); $reset.Background = $script:BrushConv.ConvertFromString('#D97706')
    $tx.Text = (@($script:Config.Nas.Tree) -join "`r`n")
    $reset.Add_Click({ $tx.Text = ((Get-DefaultNasConfig).Tree -join "`r`n") })
    $ok.Add_Click({
        $lines = @($tx.Text -split "\r?\n" | ForEach-Object { $_.Trim().Trim('\') } | Where-Object { $_ })
        $bad = @($lines | Where-Object { $_ -match '[<>:"|?*]' -or $_ -match '(^|\\)\.\.(\\|$)' -or $_ -match '\\\\' })
        if ($bad.Count -gt 0) { [void][Windows.MessageBox]::Show($w, "Chemins invalides (caractères interdits, '..' ou '\\') :`n`n" + ($bad[0..([Math]::Min(4, $bad.Count - 1))] -join "`n"), 'Arborescence invalide', 'OK', 'Warning'); return }
        if ($lines.Count -lt 1) { [void][Windows.MessageBox]::Show($w, 'L''arborescence ne peut pas être vide.', 'Arborescence invalide', 'OK', 'Warning'); return }
        $script:Config.Nas.Tree = @($lines | Select-Object -Unique)
        $w.DialogResult = $true
    })
    $cancel.Add_Click({ $w.DialogResult = $false })
    if ($w.ShowDialog()) { Save-Config; Write-Log "Modèle d'arborescence enregistré ($(@($script:Config.Nas.Tree).Count) dossiers)." 'OK' }
}
#endregion
 
#region ===== Événements ========================================================================
$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(400)
$timer.Add_Tick({ $timer.Stop(); Update-UserList })
$TxtSearch.Add_TextChanged({ $timer.Stop(); $timer.Start() })
$TxtSiteSearch.Add_TextChanged({ Update-SiteFilter })
 
$LstUsers.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
    param($s, $e)
    if ($e.OriginalSource -is [Windows.Controls.CheckBox]) {
        # les groupes cibles ne dépendent pas des utilisateurs : pas de nouvelle vérification AD
        try { Sync-Selection; Update-ScriptPreview; Update-Memberships } catch { Write-Log $_.Exception.Message 'ERR' }
    }
})
$GridMembers.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
    param($s, $e)
    if ($e.OriginalSource -is [Windows.Controls.CheckBox]) { Update-RemoveButton }
})
 
$BtnAddSite.Add_Click({ if (Add-Site $TxtNewSite.Text) { $TxtNewSite.Clear() } })
$TxtNewSite.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { if (Add-Site $TxtNewSite.Text) { $TxtNewSite.Clear() } } })
$BtnManageSites.Add_Click({ Show-SitesDialog })
$BtnSettings.Add_Click({ Show-SettingsDialog })
$BtnRefreshGroups.Add_Click({
    try { Import-GroupCache; Update-Preview; Update-Memberships; Update-NasGroups }
    catch { Write-Log "Actualisation impossible : $($_.Exception.Message)" 'ERR' }
})
$BtnCopy.Add_Click({
    try { [Windows.Clipboard]::SetText($TxtScript.Text); Write-Log 'Script PowerShell copié dans le presse-papiers.' 'INFO' }
    catch { Write-Log "Copie impossible : $($_.Exception.Message)" 'WARN' }
})
$BtnAssign.Add_Click({ try { Invoke-Assign } catch { $script:Busy = $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnRemove.Add_Click({ try { Invoke-Remove } catch { $script:Busy = $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnClearLog.Add_Click({ $LogText.Inlines.Clear() })
 
# ---- NAS : événements ----------------------------------------------------------------------------
$script:NasTimer = New-Object Windows.Threading.DispatcherTimer
$script:NasTimer.Interval = [TimeSpan]::FromMilliseconds(450)
$script:NasTimer.Add_Tick({
    $script:NasTimer.Stop()
    if (-not $script:CodeEdited -and -not $RbExisting.IsChecked) { $TxtSiteCode.Text = Get-SuggestedSiteCode $CmbVille.Text }
    try { Update-NasGroups; Update-NasTarget } catch { Write-Log $_.Exception.Message 'ERR' }
})
$CmbVille.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) $script:NasTimer.Stop(); $script:NasTimer.Start() })
$CmbServer.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) Update-NasTarget })
$CmbExisting.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) Update-NasTarget })
$CmbDrive.Add_SelectionChanged({ Update-NasTarget })
$SldNum.Add_ValueChanged({ Update-NasTarget })
$TxtSiteCode.Add_TextChanged({ Update-NasTarget })
$TxtSiteCode.Add_PreviewKeyDown({ $script:CodeEdited = $true })
$RbNew.Add_Click({ Set-NasMode })
$RbExisting.Add_Click({ Set-NasMode; if (-not $CmbExisting.ItemsSource) { Update-NasExisting } })
foreach ($c in $ChkTree, $ChkAcl, $ChkOwner, $ChkShare, $ChkSkipMissing) { $c.Add_Click({ Update-NasState }) }
$BtnScanRoots.Add_Click({ Update-NasExisting })
$BtnPrecheck.Add_Click({ try { Start-NasPrecheck } catch { Set-NasBusy $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnDeploy.Add_Click({ try { Start-NasDeploy } catch { Set-NasBusy $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnCancel.Add_Click({ $script:Cancel = $true; Write-Log 'Annulation demandée : arrêt après l''étape en cours...' 'WARN' })
$BtnAudit.Add_Click({ try { Start-NasAudit } catch { Set-NasBusy $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnFixAudit.Add_Click({ try { Start-NasFix } catch { Set-NasBusy $false; Write-Log $_.Exception.Message 'ERR' } })
$BtnExportAudit.Add_Click({ Export-NasAudit })
$BtnGoTarget.Add_Click({ $TabMain.SelectedIndex = 1 })
 
# ---- Menus ---------------------------------------------------------------------------------------
$MnuLogs.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$($script:AppDir)`"" })
$MnuReports.Add_Click({
    if (-not (Test-Path -LiteralPath $script:ReportDir)) { New-Item -ItemType Directory -Path $script:ReportDir -Force | Out-Null }
    Start-Process explorer.exe -ArgumentList "`"$($script:ReportDir)`""
})
$MnuExportLog.Add_Click({
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'Journal (*.log)|*.log'; $dlg.FileName = ('journal_{0:yyyyMMdd_HHmm}.log' -f (Get-Date))
    if ($dlg.ShowDialog()) {
        try { Copy-Item -LiteralPath $script:LogPath -Destination $dlg.FileName -Force; Write-Log "Journal exporté : $($dlg.FileName)" 'OK' }
        catch { Write-Log "Export du journal impossible : $($_.Exception.Message)" 'ERR' }
    }
})
$MnuExit.Add_Click({ $script:Win.Close() })
$MnuProfiles.Add_Click({ Show-SettingsDialog })
$MnuNasSettings.Add_Click({ Show-NasSettingsDialog })
$MnuTree.Add_Click({ Show-TreeDialog })
$MnuReloadGroups.Add_Click({ try { Import-GroupCache; Update-Preview; Update-Memberships; Update-NasGroups } catch { Write-Log $_.Exception.Message 'ERR' } })
$MnuTestAd.Add_Click({
    if ($script:DemoMode) { Write-Log 'Mode démo : pas de connexion AD.' 'WARN'; return }
    try { $d = Get-ADDomain -Server $script:AdServer -ErrorAction Stop; Write-Log "AD OK via $($script:AdServer) - domaine $($d.DNSRoot) ($($d.NetBIOSName))" 'OK' }
    catch { Write-Log "AD KO via $($script:AdServer) : $($_.Exception.Message)" 'ERR' }
})
$MnuClearLog.Add_Click({ $LogText.Inlines.Clear() })
$MnuAbout.Add_Click({ Show-Msg (Get-NasModelText) 'Modèle de droits appliqué' 'Information' })
$script:Win.Add_Closed({ Close-NasCim })

#endregion
 
#region ===== Démarrage =========================================================================
foreach ($t in $script:DcTrace) { Write-Log $t.Message $t.Level }
 
if ($script:DemoMode) {
    $LblDc.Text = 'Mode démo (AD non connecté)'
    $DotStatus.Fill = $script:BrushConv.ConvertFromString('#F59E0B')
    if ($script:InitError) { Write-Log "AD indisponible : $($script:InitError)" 'WARN' }
    Write-Log 'Mode démo : données fictives, aucune modification de l''AD.' 'WARN'
} else {
    $LblDc.Text = "$($script:DcName) - $($script:DcSource)"
    $LblDc.ToolTip = (($script:DcTrace | ForEach-Object { $_.Message }) -join "`n")
    Write-Log "Connexion établie sur $($script:DcName) ($($script:DcSource))." 'OK'
}
Write-Log "Journal d'audit : $($script:LogPath)" 'INFO'
 
Import-GroupCache
Build-Profiles
Build-Sites
Update-UserList
Update-Preview
Initialize-NasUi
[void]$script:Win.ShowDialog()
#endregion
