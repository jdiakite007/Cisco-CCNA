<#
.SYNOPSIS
    Gestionnaire-AD : console WPF d'administration des droits NAS (profils, déploiement, accès NTFS) et des utilisateurs / groupes Active Directory.

.DESCRIPTION
    Une seule interface pour gérer, avec aperçu, rollback et traçabilité, les droits d'accès aux NAS (\\SRV-CPD-DOMRGx\DOMxxx-SITE)
    et les appartenances aux groupes Active Directory.

    ONGLETS
      Gestion NAS
        - Attribuer un accès : attribue / retire les groupes AD au format g_<site>_RSS + g_<site>_<profil> (utilisateur ordinaire : RSS seul).
        - Créer un NAS     : crée l'arborescence d'un NAS et applique le modèle de droits NTFS (pré-contrôle, simulation, sauvegarde des ACL).
        - Auditer les accès : analyse en lecture seule « qui a accès à quoi » sur le NAS cible (via les groupes), export XLSX.
      Auditer un dossier : audit NTFS d'un serveur de fichiers dont on saisit le chemin réseau (\\serveur\partage[\dossier], ou chemin local) :
                        ACL lues dossier par dossier, groupes développés en utilisateurs, droits Allow / Deny / effectifs par utilisateur, filtres,
                        test d'accès, historique des chemins, export XLSX (Permissions, Synthèse, Erreurs). Lecture seule, annulable.
      Gestion des utilisateurs : recherche multi-critères (plusieurs valeurs séparées par « ; »), groupes d'un utilisateur, ajout / retrait,
                        attribution en masse (utilisateurs cochés x groupes cochés), copie de permissions, audit, exports.
      Gestion des groupes : recherche par nom / login / description / catégorie / scope, membres (directs ou effectifs, avec compteur de chargement),
                        ajout / retrait de membres, export XLSX.
      Journal & scripts : plans exécutés, script aller et rollback de chaque plan, annulation d'un plan.

    SÉCURITÉ ET TRAÇABILITÉ
      - Plan d'exécution (aperçu, script, rollback) validé par l'opérateur avant toute écriture ; simulation possible (globale ou par plan).
      - Groupes privilégiés (adminCount, RID sensibles, BUILTIN, liste configurable) BLOQUÉS par défaut, avec seconde confirmation.
      - Comptes résolus de façon exacte (jamais « premier résultat ») ; aucune substitution automatique de groupe.
      - Journal d'audit JSONL, plans et rollbacks enregistrés dans %APPDATA%\NasRights.

    PERFORMANCE
      - Tâches AD en arrière-plan (interface non bloquée, bouton Annuler), runspace unique préchargé avec le module ActiveDirectory.
      - Lectures par pages de 1000, résolution des groupes par paquets, groupes indirects via tokenGroups (option Ad.FastIndirect),
        cache de lecture de 90 secondes (les boutons Actualiser relisent l'AD).

    CONNEXION ET FICHIERS
      - Contrôleur de domaine LOCAL utilisé en priorité si le script s'exécute sur un DC ; sinon DC le plus proche (site AD), puis LOGONSERVER.
        Toutes les requêtes AD ciblent ce serveur (-Server).
      - Serveurs NAS proposés : SRV-CPD-DOMRG1 à SRV-CPD-DOMRG6. Configuration : %APPDATA%\NasRights\config.json.
      - Exports XLSX / CSV / HTML : C:\Reports (repli sur %APPDATA%\NasRights\Rapports si le dossier est inaccessible en écriture).
      - Mode démo automatique si le module ActiveDirectory ou le contrôleur de domaine est indisponible.

.PARAMETER Demo
    Force le mode démo (données fictives, aucune modification de l'AD ni du NAS).

.PARAMETER DomainController
    (alias : Server) Force un contrôleur de domaine précis, essayé avant le DC local.

.EXAMPLE
    .\Gestionnaire-AD.ps1
    Lance la console ; le script se relance seul en mode STA (exigé par WPF).

.EXAMPLE
    .\Gestionnaire-AD.ps1 -DomainController SRV-CPD-ADC2.aegide.local
    Cible explicitement un contrôleur de domaine.

.EXAMPLE
    .\Gestionnaire-AD.ps1 -Demo
    Découvre l'interface avec des données fictives, sans toucher à l'AD ni au NAS.

.NOTES
    Prérequis : Windows PowerShell 5.1+, module RSAT ActiveDirectory, droits de délégation sur les groupes concernés ;
    session élevée (administrateur) pour le déploiement NAS (icacls /setowner, SMB).
    Les groupes g_* doivent exister dans l'AD : ils ne sont PAS créés par l'outil (un groupe absent est signalé en erreur).
    Enregistrer ce fichier en UTF-8 avec BOM (accents).
    Version : v4 (remplace Gestion-DroitsNAS_v4.ps1 et Manage-NasAdPermissions.ps1). Intègre l'ancien script « Audit NTFS v7 - Hybride » (onglet Auditer un dossier ; le module ImportExcel n'est plus requis).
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
try { Add-Type -AssemblyName System.Windows.Forms } catch { }       # sélecteur de dossier (Audit NTFS)
try { [void][Windows.Controls.ToolTipService]::ShowDurationProperty.OverrideMetadata([Windows.DependencyObject], (New-Object Windows.FrameworkPropertyMetadata ([int]::MaxValue))); [void][Windows.Controls.ToolTipService]::InitialShowDelayProperty.OverrideMetadata([Windows.DependencyObject], (New-Object Windows.FrameworkPropertyMetadata 400)) } catch { }      # info-bulles : affichées tant que la souris survole le bouton (disparaissent dès qu'elle le quitte), après 0,4 s
 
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
 
// Sélection partagée : les éléments lèvent un événement, l'interface recalcule ses compteurs en différé (pas de timer permanent).
public static class NasSel {
    public static bool Suspend;
    public static event EventHandler Changed;
    public static void Raise() { if (!Suspend && Changed != null) Changed(null, EventArgs.Empty); }
}
 
public class AdUserItem : INotifyPropertyChanged {
    public string Name { get; set; }
    public string Sam { get; set; }
    public string Email { get; set; }
    public string Department { get; set; }
    public string Title { get; set; }
    public string Dn { get; set; }
    public bool Enabled { get; set; }
    public string LastLogon { get; set; }
    public string ObjectType { get; set; }     // Utilisateur | Groupe | Ordinateur | autre
    public string Membership { get; set; }     // Directe | Imbriquée
    public string State { get { return Enabled ? "Actif" : "Désactivé"; } }
    private bool _sel;
    public bool IsSelected {
        get { return _sel; }
        set { if (_sel != value) { _sel = value; if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("IsSelected")); NasSel.Raise(); } }
    }
    public event PropertyChangedEventHandler PropertyChanged;
}
 
public class AdGroupItem : INotifyPropertyChanged {
    public string Name { get; set; }
    public string Sam { get; set; }
    public string Dn { get; set; }
    public string Sid { get; set; }
    public string Scope { get; set; }
    public string Category { get; set; }
    public string Description { get; set; }
    public string ScopeColor { get; set; }
    public string Membership { get; set; }     // Directe | Indirecte | Principal
    public string MemberCount { get; set; }
    public bool Privileged { get; set; }
    public static AdGroupItem Create(string name, string sam, string dn, string sid, string scope, string category, string description, string scopeColor, string memberCount, bool privileged) {
        AdGroupItem g = new AdGroupItem();
        g.Name = name; g.Sam = sam; g.Dn = dn; g.Sid = sid; g.Scope = scope; g.Category = category; g.Description = description;
        g.ScopeColor = scopeColor; g.Membership = ""; g.MemberCount = memberCount; g.Privileged = privileged;
        return g;
    }
    public string Flag { get { return Privileged ? "⚠" : ""; } }
    private bool _sel;
    public bool IsSelected {
        get { return _sel; }
        set { if (_sel != value) { _sel = value; if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs("IsSelected")); NasSel.Raise(); } }
    }
    public event PropertyChangedEventHandler PropertyChanged;
}
 
public class ListFilter {
    public int Kind;                 // 0 = groupe (nom, description, scope) ; 1 = utilisateur (état, nom, login, e-mail, service) ; 2 = membre (nom, login, e-mail)
    public string Text = "";
    public string Scope = "";
    public string State = "";
    public Predicate<object> Accepts;
    public ListFilter(int kind) { Kind = kind; Accepts = new Predicate<object>(Accept); }
    public bool Accept(object o) {
        if (o == null) return false;
        if (Kind == 0) {
            AdGroupItem g = o as AdGroupItem; if (g == null) return false;
            if (Scope.Length > 0 && !string.Equals(g.Scope, Scope, StringComparison.OrdinalIgnoreCase)) return false;
            return Text.Length == 0 || Has(g.Name) || Has(g.Description);
        }
        AdUserItem u = o as AdUserItem; if (u == null) return false;
        if (Kind == 1) {
            if (string.Equals(State, "Actifs", StringComparison.OrdinalIgnoreCase) && !u.Enabled) return false;
            if (string.Equals(State, "Désactivés", StringComparison.OrdinalIgnoreCase) && u.Enabled) return false;
            return Text.Length == 0 || Has(u.Name) || Has(u.Sam) || Has(u.Email) || Has(u.Department);
        }
        return Text.Length == 0 || Has(u.Name) || Has(u.Sam) || Has(u.Email);
    }
    private bool Has(string s) { return s != null && s.Length > 0 && s.IndexOf(Text, StringComparison.OrdinalIgnoreCase) >= 0; }
}
 
public class NasPlanRow {
    public string Level { get; set; }          // OK | WARN | ERR | INFO
    public string Action { get; set; }
    public string Target { get; set; }
    public int Count { get; set; }
    public string Detail { get; set; }
}
 
public class NasAuditRow {
    public string Time { get; set; }
    public string User { get; set; }
    public string Op { get; set; }
    public string Target { get; set; }
    public string Result { get; set; }
    public string Detail { get; set; }
    public string PlanId { get; set; }
}
 
public class NasAccessRow {
    public string Folder { get; set; }
    public string Principal { get; set; }
    public string Rights { get; set; }
    public string Applies { get; set; }
    public string User { get; set; }
    public string Login { get; set; }
    public string Active { get; set; }
    public string Email { get; set; }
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
 
# Configuration NAS par défaut : serveurs SRV-CPD-DOMRG1 à DOMRG6, lecteur, format du dossier racine (préfixe DOM + 3
# chiffres), modèle d'arborescence et de droits.
function Get-DefaultNasConfig {
    [pscustomobject]@{
        Domain      = 'AEGIDE'               # secours si le NetBIOS n'est pas détecté via Get-ADDomain
        Server      = 'SRV-CPD-DOMRG1'
        Servers     = @(1..6 | ForEach-Object { "SRV-CPD-DOMRG$_" })      # SRV-CPD-DOMRG1 à SRV-CPD-DOMRG6
        Drive       = 'E'
        RootPrefix  = 'DOM'
        Digits      = 3
        LayoutVersion = 2                    # 2 : dossier racine DOM + 3 chiffres (DOM089) ; migre l'ancien format à 5 chiffres (DOM00089)
        MaxNumber   = 500
        ScanAccount = 'scan.admin'
        ShareABE    = $true
        TolerantAccounts = @()               # comptes acceptés par l'audit et conservés par la correction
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
    $hadLayout = [bool]$Cfg.Nas.PSObject.Properties['LayoutVersion']
    foreach ($p in $def.PSObject.Properties) {
        if (-not $Cfg.Nas.PSObject.Properties[$p.Name]) { $Cfg.Nas.PSObject.Properties.Add((New-Object Management.Automation.PSNoteProperty($p.Name, $p.Value))) }
    }
    # Migration unique : l'ancien format DOM + 5 chiffres (DOM00089) devient DOM + 3 chiffres (DOM089). Réglable ensuite dans Paramètres NAS.
    if (-not $hadLayout) { if ([int]$Cfg.Nas.Digits -eq 5) { $Cfg.Nas.Digits = 3 }; $Cfg.Nas.LayoutVersion = 2 }
    $Cfg.Nas.Tree    = @($Cfg.Nas.Tree)
    # Liste des serveurs : SRV-CPD-DOMRG1 à DOMRG6 toujours présents (anciens serveurs ajoutés par l'utilisateur conservés, ancien « DOMRGX » générique retiré)
    $std = @(1..6 | ForEach-Object { "SRV-CPD-DOMRG$_" })
    $Cfg.Nas.Servers = @($std) + @(@($Cfg.Nas.Servers) | Where-Object { $_ -and $std -notcontains "$_" -and "$_" -ne 'SRV-CPD-DOMRGX' })
    if (-not $Cfg.Nas.Server -or "$($Cfg.Nas.Server)" -eq 'SRV-CPD-DOMRGX') { $Cfg.Nas.Server = $std[0] }
    $Cfg.Nas.TolerantAccounts = @($Cfg.Nas.TolerantAccounts | Where-Object { $_ })
}
 
# Paramètres AD par défaut : groupes protégés supplémentaires, taille de lot, plafond de résultats, historique des
# chemins audités, option des groupes indirects rapides.
function Get-DefaultAdConfig {
    [pscustomobject]@{
        ProtectedGroups = @()      # noms de groupes supplémentaires traités comme privilégiés (en plus de adminCount=1 et des RID sensibles)
        BatchSize       = 200      # membres par appel Add/Remove-ADGroupMember
        MaxResults      = 5000     # plafond d'une recherche (« Charger tous » n'est pas plafonné)
        RecentAuditPaths = @()     # derniers chemins réseau audités (onglet Auditer un dossier)
        FastIndirect    = $true    # groupes indirects d'un utilisateur via tokenGroups (rapide, groupes de sécurité) ; $false = requête imbriquée complète (lente, inclut les listes de distribution)
    }
}
 
# Complète la section Ad d'une configuration ancienne avec les valeurs par défaut manquantes et normalise ses listes.
function Repair-AdConfig($Cfg) {
    $def = Get-DefaultAdConfig
    if (-not $Cfg.PSObject.Properties['Ad'] -or -not $Cfg.Ad) {
        $Cfg.PSObject.Properties.Add((New-Object Management.Automation.PSNoteProperty('Ad', $def)))
        return
    }
    foreach ($p in $def.PSObject.Properties) {
        if (-not $Cfg.Ad.PSObject.Properties[$p.Name]) { $Cfg.Ad.PSObject.Properties.Add((New-Object Management.Automation.PSNoteProperty($p.Name, $p.Value))) }
    }
    $Cfg.Ad.ProtectedGroups = @($Cfg.Ad.ProtectedGroups | Where-Object { $_ })
    $Cfg.Ad.RecentAuditPaths = @($Cfg.Ad.RecentAuditPaths | Where-Object { $_ } | Select-Object -First 10)
    $Cfg.Ad.BatchSize  = [Math]::Max(1, [int]$Cfg.Ad.BatchSize)
    $Cfg.Ad.MaxResults = [Math]::Max(100, [int]$Cfg.Ad.MaxResults)
}
 
# Configuration par défaut des profils NAS : préfixe de groupe (g), suffixe RSS et liste des profils (clé, libellé,
# suffixe).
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
        Ad        = (Get-DefaultAdConfig)
    }
}
 
# Enregistre la configuration courante dans config.json (UTF-8) ; un échec est journalisé sans interrompre l'outil.
function Save-Config {
    try { $script:Config | ConvertTo-Json -Depth 5 | Set-Content -Path $script:ConfigPath -Encoding UTF8 }
    catch { Write-Log "Sauvegarde de la configuration impossible : $($_.Exception.Message)" 'WARN' }
}
 
# Charge config.json (ou la configuration par défaut s'il est absent ou invalide), puis répare les sections Nas et Ad.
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
    Repair-AdConfig $cfg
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
 
# Ajoute une ligne à la trace de la recherche du contrôleur de domaine (restituée dans le journal au démarrage).
function Add-DcTrace([string]$Message, [string]$Level = 'INFO') {
    $script:DcTrace.Add([pscustomobject]@{ Level = $Level; Message = $Message })
}
 
# Teste un contrôleur de domaine candidat (Get-ADDomain) ; s'il répond, le retient comme serveur de toutes les
# requêtes AD (nom, source, NetBIOS, SID du domaine).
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
 
# Choisit le contrôleur de domaine utilisé par toutes les requêtes AD (voir l'ordre ci-dessous).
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
# Nom de site -> fragment de nom de groupe : sans accents, en minuscules, séparé par des tirets.
function ConvertTo-SiteSlug([string]$Site) {
    $n  = $Site.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object Text.StringBuilder
    foreach ($c in $n.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($c) }
    }
    ($sb.ToString().ToLowerInvariant() -replace '[^a-z0-9\-]+', '-').Trim('-')
}
 
# Noms des groupes AD visés pour des sites et des profils : le groupe RSS de chaque site, plus un groupe par profil
# (g_<site>_<suffixe>).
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
 
# Expression régulière qui reconnaît les groupes de profil NAS (g_<site>_RSS ou g_<site>_<suffixe de profil>).
function Get-GroupPattern {
    $suf = @($script:Config.RssSuffix) + @($script:Config.Profiles | ForEach-Object { $_.Suffix } | Where-Object { $_ })
    $suf = $suf | ForEach-Object { [regex]::Escape($_) } | Select-Object -Unique
    '(?i)^' + [regex]::Escape($script:Config.Prefix) + '_.+_(' + ($suf -join '|') + ')$'
}
 
# --- Annuaire des groupes NAS (cache) : sert aux suggestions et à l'affichage des appartenances ------
$script:GroupIndex = @{}                 # nom (insensible à la casse) -> nom exact dans l'AD
$script:GroupNames = [string[]]@()
 
# Charge en cache les noms des groupes de profil NAS existant dans l'AD (liste fictive en mode démo) pour vérifier
# leur existence sans requête.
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
 
# Recherche d'utilisateurs de Gestion NAS (nom, login ou service contenant le terme) ; données fictives en mode démo.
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
 
# Appartenances actuelles des utilisateurs aux groupes de profil NAS (selon Get-GroupPattern), pour la grille «
# Appartenances actuelles ».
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
 
# Ajoute un utilisateur à un groupe de profil NAS ; retourne ADDED ou EXISTS s'il en est déjà membre. Simulé en mode
# démo.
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
 
# Retire un utilisateur d'un groupe de profil NAS (Remove-ADGroupMember sur le serveur AD retenu).
function Remove-NasMembership([string]$Sam, [string]$Group) {
    if ($script:DemoMode) { [void]$script:DemoMembers[$Sam].Remove($Group); return }
    Remove-ADGroupMember -Identity $Group -Members $Sam -Server $script:AdServer -Confirm:$false -ErrorAction Stop
}
#endregion
 
#region ===== AD : noyau commun (audit, plans, rollback, tâches de fond, exports) ======================
$script:GlobalSim = $false
$script:AuditPath = Join-Path $script:AppDir ('audit_{0:yyyyMMdd}.jsonl' -f (Get-Date))
$script:PlanDir   = Join-Path $script:AppDir 'plans'
$script:PrivRids    = @(498, 512, 516, 518, 519, 520, 526, 527)
$script:PrivBuiltin = @('S-1-5-32-544', 'S-1-5-32-548', 'S-1-5-32-549', 'S-1-5-32-550', 'S-1-5-32-551', 'S-1-5-32-552')
if (-not (Test-Path -LiteralPath $script:PlanDir)) { New-Item -ItemType Directory -Path $script:PlanDir -Force | Out-Null }
 
# Échappement LDAP (RFC 4515) : indispensable pour toute valeur saisie ou tout DN placé dans un filtre
function Escape-Ldap([string]$s) {
    if ($null -eq $s) { return '' }
    [regex]::Replace($s, '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value })
}
 
# Texte -> littéral PowerShell entre apostrophes (apostrophes doublées), pour les scripts générés.
function ConvertTo-PsLiteral([string]$s) { "'" + ($s -replace "'", "''") + "'" }
 
# Saisie multi-valeurs -> liste de termes : séparateurs « ; » et retours à la ligne, termes vides ignorés.
function ConvertTo-TermList([string]$t) { @($t -split '[;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
 
# Groupe privilégié : adminCount=1, RID sensibles du domaine, groupes BUILTIN d'administration, liste configurable
function Test-PrivilegedGroup {
    param([string]$Sid, $AdminCount, [string]$Name, $Cfg)   # bloc param explicite : le texte de la fonction est transmis tel quel aux runspaces
    if ("$AdminCount" -eq '1') { return $true }
    if ($Cfg.Builtin -contains $Sid) { return $true }
    if ($Sid -match '^S-1-5-21-[\d-]+-(\d+)$' -and ($Cfg.Rids -contains [int]$Matches[1])) { return $true }
    if ($Name -and ($Cfg.Names -contains $Name)) { return $true }
    $false
}
# Paramètres de détection des groupes privilégiés (RID sensibles, groupes BUILTIN, noms protégés de la configuration),
# transmis aux tâches de fond.
function Get-PrivCfg { @{ Rids = $script:PrivRids; Builtin = $script:PrivBuiltin; Names = @($script:Config.Ad.ProtectedGroups) } }
 
# Journal d'audit structuré (JSON Lines) : une ligne = un événement
function Write-Audit([string]$Op, [string]$Target, [string]$Result, [string]$Detail = '', [string]$PlanId = '') {
    try {
        $o = [ordered]@{
            ts = (Get-Date).ToString('o'); user = "$env:USERDOMAIN\$env:USERNAME"; host = $env:COMPUTERNAME; dc = $script:AdServer
            op = $Op; target = $Target; result = $Result; detail = $Detail; planId = $PlanId; sim = [bool]$script:GlobalSim
        }
        Add-Content -LiteralPath $script:AuditPath -Value ($o | ConvertTo-Json -Compress) -Encoding UTF8
    } catch { }
}
 
#--- Plans d'exécution (aperçu, script, rollback) -----------------------------------------------------
# Crée un plan d'exécution vide : identifiant horodaté, titre, type (AD ou NAS), serveur, opérateur et liste
# d'opérations.
function New-Plan([string]$Title, [string]$Kind) {
    [pscustomobject]@{
        Id      = ('{0:yyyyMMdd_HHmmss}_{1}' -f (Get-Date), [guid]::NewGuid().ToString('N').Substring(0, 4))
        Title   = $Title; Kind = $Kind; Created = (Get-Date).ToString('s'); Server = $script:AdServer
        User    = "$env:USERDOMAIN\$env:USERNAME"
        Ops     = (New-Object 'System.Collections.Generic.List[object]')
    }
}
 
# Opération d'appartenance sur un groupe : Members = @( @{Dn; Sam; Name}, ... )
function New-PlanOp([string]$Type, $Group, $Members, [string]$Detail, [string]$Status = 'OK') {
    [pscustomobject]@{
        Type = $Type; GroupName = $Group.Name; GroupDn = $Group.Dn; Privileged = [bool]$Group.Privileged
        Members = @($Members); Detail = $Detail; Status = $Status; Done = @(); Failed = @()
    }
}
 
# Lignes d'aperçu d'un plan (niveau, action, cible, détail) pour la grille de la fenêtre « Plan d'exécution ».
function Get-PlanRows($Plan) {
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($op in $Plan.Ops) {
        $lvl = switch ($op.Status) { 'OK' { 'OK' } 'BLOCK' { 'ERR' } default { 'WARN' } }
        $act = switch ($op.Type) { 'AddMember' { 'Ajouter' } 'RemoveMember' { 'Retirer' } 'RestoreAcl' { 'Restaurer ACL' } default { $op.Type } }
        $tg  = if ($op.Type -eq 'RestoreAcl') { $op.Path } else { $op.GroupName }
        $n   = if ($op.Type -eq 'RestoreAcl') { 1 } else { @($op.Members).Count }
        $rows.Add((New-Object NasPlanRow -Property @{ Level = $lvl; Action = $act; Target = $tg; Count = $n; Detail = $op.Detail }))
    }
    $rows.ToArray()
}
 
# Génère le script PowerShell d'une liste d'opérations d'un plan (aller ou retour), avec en-tête : plan, date,
# opérateur, machine.
function Format-OpsScript($Plan, $Ops, [string]$Title) {
    $sb = New-Object Text.StringBuilder
    [void]$sb.AppendLine("# ===== $Title =====")
    [void]$sb.AppendLine("# Plan $($Plan.Id) : $($Plan.Title)")
    [void]$sb.AppendLine("# Généré le $($Plan.Created) par $($Plan.User) sur $env:COMPUTERNAME")
    $ops = @(foreach ($o in $Ops) { $o })
    if (@($ops | Where-Object { $_.Type -in 'AddMember', 'RemoveMember' }).Count -gt 0) {
        [void]$sb.AppendLine('Import-Module ActiveDirectory')
        [void]$sb.AppendLine("`$server = $(ConvertTo-PsLiteral $Plan.Server)")
    }
    foreach ($op in $ops) {
        [void]$sb.AppendLine('')
        if ($op.Type -in 'AddMember', 'RemoveMember') {
            $cmd  = if ($op.Type -eq 'AddMember') { 'Add-ADGroupMember' } else { 'Remove-ADGroupMember -Confirm:$false' }
            $flag = if ($op.Privileged) { '   [GROUPE PRIVILÉGIÉ]' } else { '' }
            [void]$sb.AppendLine("# $($op.GroupName) : $(@($op.Members).Count) membre(s)$flag")
            [void]$sb.AppendLine("$cmd -Identity $(ConvertTo-PsLiteral $op.GroupDn) -Server `$server -Members @(")
            $mem = @($op.Members)
            for ($i = 0; $i -lt $mem.Count; $i++) {
                $id = if ($mem[$i].Sam) { $mem[$i].Sam } else { $mem[$i].Dn }
                [void]$sb.AppendLine("    $(ConvertTo-PsLiteral $id)$(if ($i -lt $mem.Count - 1) { ',' } else { '' })   # $($mem[$i].Name)")
            }
            [void]$sb.AppendLine(')')
        }
        elseif ($op.Type -eq 'RestoreAcl') {
            [void]$sb.AppendLine("# Restauration de l'ACL (instantané SDDL) : $($op.Path)")
            [void]$sb.AppendLine("`$acl = Get-Acl -LiteralPath $(ConvertTo-PsLiteral $op.Path)")
            [void]$sb.AppendLine("`$acl.SetSecurityDescriptorSddlForm($(ConvertTo-PsLiteral $op.Sddl), 'Access')")
            [void]$sb.AppendLine("Set-Acl -LiteralPath $(ConvertTo-PsLiteral $op.Path) -AclObject `$acl")
        }
        elseif ($op.PSObject.Properties['Script'] -and $op.Script) { [void]$sb.AppendLine("$($op.Script)") }
        else { [void]$sb.AppendLine("# $($op.Type) : $($op.Detail)") }
    }
    $sb.ToString()
}
 
# Opérations inverses (uniquement ce qui a réellement été modifié si $UseDone)
function Get-RollbackOps($Ops, [bool]$UseDone) {
    $out = New-Object 'System.Collections.Generic.List[object]'
    foreach ($op in $Ops) {
        if ($op.Type -notin 'AddMember', 'RemoveMember' -or $op.Status -ne 'OK') { continue }
        $mem = @(if ($UseDone) { $op.Members | Where-Object { @($op.Done) -contains $_.Dn } } else { $op.Members })
        if ($mem.Count -eq 0) { continue }
        $out.Add([pscustomobject]@{
            Type = $(if ($op.Type -eq 'AddMember') { 'RemoveMember' } else { 'AddMember' })
            GroupName = $op.GroupName; GroupDn = $op.GroupDn; Privileged = $op.Privileged
            Members = $mem; Detail = 'rollback'; Status = 'OK'; Done = @(); Failed = @()
        })
    }
    $out.ToArray()
}
 
# Enregistre un plan exécuté dans le dossier des plans : description JSON, script aller et script de rollback.
function Save-PlanFiles($Plan, $RollbackOps, [string]$Result) {
    try {
        $base = Join-Path $script:PlanDir ('plan_' + $Plan.Id)
        $o = [ordered]@{ id = $Plan.Id; title = $Plan.Title; kind = $Plan.Kind; created = $Plan.Created; server = $Plan.Server; user = $Plan.User; result = $Result; ops = $Plan.Ops.ToArray(); rollback = @($RollbackOps) }
        $o | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath ($base + '.json') -Encoding UTF8
        (Format-OpsScript $Plan @($Plan.Ops | Where-Object { $_.Status -eq 'OK' }) "Plan d'exécution") | Set-Content -LiteralPath ($base + '.ps1') -Encoding UTF8
        (Format-OpsScript $Plan @($RollbackOps) 'ROLLBACK (annule uniquement ce qui a réellement été modifié)') | Set-Content -LiteralPath (Join-Path $script:PlanDir ('rollback_' + $Plan.Id + '.ps1')) -Encoding UTF8
        Write-Log "Plan enregistré : $base.json / .ps1 + rollback_$($Plan.Id).ps1" 'INFO'
    } catch { Write-Log "Sauvegarde du plan impossible : $($_.Exception.Message)" 'WARN' }
}
 
#--- Tâches de fond : l'interface reste réactive, progression réelle, annulation ------------------------
$script:Job = $null; $script:PendingUser = $null; $script:PendingGroupView = $false
$script:JobTimer = New-Object Windows.Threading.DispatcherTimer
$script:JobTimer.Interval = [TimeSpan]::FromMilliseconds(150)
 
# Runspace d'arrière-plan UNIQUE, créé et préchargé (Import-Module ActiveDirectory) au démarrage : chaque tâche le réutilise
# au lieu de créer un runspace + importer le module AD (plusieurs secondes) à chaque clic.
$script:BgRs = $null; $script:BgWarm = $null
# Ouvre au démarrage le runspace d'arrière-plan unique et y précharge le module ActiveDirectory (évite plusieurs
# secondes à chaque tâche).
function Initialize-BgRunspace {
    try {
        $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'MTA'; $rs.Open()
        $ps = [powershell]::Create(); $ps.Runspace = $rs
        [void]$ps.AddScript('Import-Module ActiveDirectory -ErrorAction SilentlyContinue')
        $script:BgRs = $rs; $script:BgWarm = @{ Ps = $ps; Async = $ps.BeginInvoke() }
    } catch { $script:BgRs = $null; $script:BgWarm = $null }
}
# Fournit le runspace d'arrière-plan prêt (attend la fin du préchargement, le recrée s'il est fermé) ; $null si
# indisponible, la tâche crée alors son propre runspace.
function Get-BgRunspace {
    if ($script:BgWarm) {
        if (-not $script:BgWarm.Async.IsCompleted -and -not $script:BgWarm.Async.AsyncWaitHandle.WaitOne(30000)) { return $null }     # préchauffage trop long : runspace dédié pour cette tâche
        try { [void]$script:BgWarm.Ps.EndInvoke($script:BgWarm.Async); $script:BgWarm.Ps.Dispose() } catch { }
        $script:BgWarm = $null
    }
    if ($null -eq $script:BgRs -or $script:BgRs.RunspaceStateInfo.State -ne 'Opened') {
        try { $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'MTA'; $rs.Open(); $script:BgRs = $rs } catch { return $null }
    }
    $script:BgRs
}

# Démarre une tâche de fond dans le runspace partagé, avec état partagé (annulation, progression, journal), rappel de
# fin et compteur ; une seule tâche à la fois.
function Start-BgJob {
    param([scriptblock]$Work, [hashtable]$Params, [scriptblock]$OnDone, [string]$Label, [switch]$Quiet, [scriptblock]$OnTick)
    if ($script:Job) { Write-Log 'Une opération est déjà en cours.' 'WARN'; return }
    $sync = [hashtable]::Synchronized(@{ Cancel = $false; Done = 0; Total = 0; Loaded = 0; Phase = ''; Elapsed = 0; Text = $Label; Log = (New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]') })
    $rs = Get-BgRunspace; $shared = ($null -ne $rs)
    if (-not $shared) { $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'MTA'; $rs.Open() }
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($Work.ToString(), $true).AddParameter('Sync', $sync)       # portée locale : aucune variable ne persiste d'une tâche à l'autre dans le runspace partagé
    foreach ($k in $Params.Keys) { [void]$ps.AddParameter($k, $Params[$k]) }
    $script:Job = @{ Ps = $ps; Rs = $rs; Async = $ps.BeginInvoke(); OnDone = $OnDone; Sync = $sync; Quiet = [bool]$Quiet; Started = (Get-Date); OnTick = $OnTick; Shared = $shared }
    if (-not $Quiet) { Set-NasBusy $true $Label -NoPump }       # tâche discrète : l'interface reste utilisable, aucun voile d'attente
    $script:JobTimer.Start()
}
 
# Appelée par le minuteur : vide le journal de la tâche, met à jour compteur et progression, et exécute le rappel de
# fin quand la tâche est terminée.
function Step-BgJob {
    $j = $script:Job
    if (-not $j) { $script:JobTimer.Stop(); return }
    $item = $null; $n = 0
    while ($n -lt 300 -and $j.Sync.Log.TryDequeue([ref]$item)) { Write-Log $item[1] $item[0]; $n++ }
    $sec = [int]((Get-Date) - $j.Started).TotalSeconds
    if ($j.OnTick) { try { & $j.OnTick $j.Sync $sec } catch { } }       # compteur de chargement (éléments lus + secondes écoulées)
    if (-not $j.Quiet) {
        if ($j.Sync.Total -gt 0) { $PbDeploy.Value = [Math]::Min(100, 100 * $j.Sync.Done / $j.Sync.Total) }
        $LblProgress.Text = "$($j.Sync.Text)  ($sec s)"
        if ($script:JobStatusLabel) { $script:JobStatusLabel.Text = "$($j.Sync.Text)  ($sec s)" }       # fenêtre de gestion des droits ouverte : état dans son en-tête
    }
    if (-not $j.Async.IsCompleted) { return }
    $j.Sync.Elapsed = [Math]::Round(((Get-Date) - $j.Started).TotalSeconds, 1)
    $script:JobTimer.Stop(); $script:Job = $null
    $res = $null; $err = $null
    try { $res = @($j.Ps.EndInvoke($j.Async)) } catch { $ex = $_.Exception; while ($ex.InnerException) { $ex = $ex.InnerException }; $err = $ex.Message }
    foreach ($e in @($j.Ps.Streams.Error)) { Write-Log "AD : $($e.Exception.Message)" 'ERR' }
    while ($j.Sync.Log.TryDequeue([ref]$item)) { Write-Log $item[1] $item[0] }
    try { $j.Ps.Dispose(); if (-not $j.Shared) { $j.Rs.Close(); $j.Rs.Dispose() } } catch { }
    if (-not $j.Quiet) { Set-NasBusy $false }
    if ($err) { Write-Log "Tâche en échec : $err" 'ERR' }
    try { & $j.OnDone $res $err $j.Sync } catch { Write-Log "Traitement du résultat impossible : $($_.Exception.Message)" 'ERR' }
    # clic sur un utilisateur pendant une autre tâche : on affiche le dernier cliqué dès que possible
    if ($script:PendingGroupView -and -not $script:Job) { $script:PendingGroupView = $false; try { Start-GrMembersView } catch { Write-Log $_.Exception.Message 'ERR' } }
    if ($script:PendingUser -and -not $script:Job) { $pu = $script:PendingUser; $script:PendingUser = $null; try { Show-UserDetails $pu } catch { Write-Log $_.Exception.Message 'ERR' } }
}
$script:JobTimer.Add_Tick({ try { Step-BgJob } catch { $script:JobTimer.Stop(); $script:Job = $null; Set-NasBusy $false; Write-Log "Tâche interrompue : $($_.Exception.Message)" 'ERR' } })
 
#--- Écriture XLSX native (OpenXML, sans Excel ni module) --------------------------------------------
# Texte -> texte XML sûr : caractères de contrôle supprimés, caractères spéciaux échappés.
function ConvertTo-XmlText($s) {
    if ($null -eq $s) { return '' }
    [Security.SecurityElement]::Escape([regex]::Replace("$s", '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''))
}
 
# Numéro de colonne (1, 2, ...) -> lettre de colonne Excel (A, B, ... AA).
function Get-ColLetter([int]$n) {
    $s = ''
    while ($n -gt 0) { $m = ($n - 1) % 26; $s = ([string][char](65 + $m)) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }
    $s
}
 
# Nom de feuille Excel valide et unique : caractères interdits remplacés, 31 caractères maximum, suffixe numérique si
# le nom est déjà pris.
function New-SafeSheetName([string]$Name, $Used) {
    $n = ($Name -replace '[\[\]\:\*\?/\\]', '_').Trim()
    if (-not $n) { $n = 'Feuille' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31) }
    $base = $n; $i = 2
    while ($Used.ContainsKey($n.ToLowerInvariant())) {
        $suffix = "~$i"
        $n = $base.Substring(0, [Math]::Min($base.Length, 31 - $suffix.Length)) + $suffix
        $i++
    }
    $Used[$n.ToLowerInvariant()] = $true
    $n
}
 
# Construit le XML d'une feuille XLSX (en-têtes, lignes, largeurs de colonnes calculées) à partir d'en-têtes et de
# lignes.
function New-SheetXml($Headers, $Rows) {
    $H = @($Headers); $nc = $H.Count
    $w = New-Object 'int[]' $nc
    for ($c = 0; $c -lt $nc; $c++) { $w[$c] = "$($H[$c])".Length }
    foreach ($r in $Rows) { for ($c = 0; $c -lt $nc; $c++) { if ($null -ne $r[$c]) { $l = "$($r[$c])".Length; if ($l -gt $w[$c]) { $w[$c] = $l } } } }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>')
    for ($c = 0; $c -lt $nc; $c++) {
        $cw = [Math]::Min(60, [Math]::Max(9, [Math]::Round($w[$c] * 1.15 + 2)))
        [void]$sb.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($c + 1), $cw.ToString($inv)))
    }
    [void]$sb.Append('</cols><sheetData><row r="1">')
    for ($c = 0; $c -lt $nc; $c++) { [void]$sb.Append("<c r=""$(Get-ColLetter ($c + 1))1"" s=""1"" t=""inlineStr""><is><t>$(ConvertTo-XmlText $H[$c])</t></is></c>") }
    [void]$sb.Append('</row>')
    $ri = 1
    foreach ($r in $Rows) {
        $ri++
        [void]$sb.Append("<row r=""$ri"">")
        for ($c = 0; $c -lt $nc; $c++) {
            $v = $r[$c]
            if ($null -eq $v -or "$v" -eq '') { continue }
            $ref = "$(Get-ColLetter ($c + 1))$ri"
            if ($v -is [int] -or $v -is [long] -or $v -is [double]) { [void]$sb.Append("<c r=""$ref""><v>$([string]::Format($inv, '{0}', $v))</v></c>") }
            else { [void]$sb.Append("<c r=""$ref"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-XmlText $v)</t></is></c>") }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')
    if ($ri -gt 1) { [void]$sb.Append("<autoFilter ref=""A1:$(Get-ColLetter $nc)$ri""/>") }
    [void]$sb.Append('</worksheet>')
    $sb.ToString()
}
 
# Écrit un classeur XLSX natif (OpenXML, sans Excel ni module) à partir d'une liste de feuilles (nom, en-têtes,
# lignes).
# $Sheets = @( @{ Name = 'Feuille'; Headers = @('A','B'); Rows = @( @(1,'x'), @(2,'y') ) }, ... )
function Export-Xlsx([string]$Path, $Sheets) {
    $Sheets = @($Sheets)     # un seul classeur-feuille passé seul serait déroulé en hashtable
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $enc  = New-Object Text.UTF8Encoding($false)
    $used = @{}
    $names = @(); foreach ($s in $Sheets) { $names += (New-SafeSheetName $s.Name $used) }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        $put = { param($entry, $text) $e = $zip.CreateEntry($entry, 'Optimal'); $sw = New-Object IO.StreamWriter($e.Open(), $enc); try { $sw.Write($text) } finally { $sw.Dispose() } }
        $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        for ($i = 1; $i -le $names.Count; $i++) { $ct += "<Override PartName=""/xl/worksheets/sheet$i.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" }
        & $put '[Content_Types].xml' ($ct + '</Types>')
        & $put '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        $wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>'
        $rel = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        for ($i = 1; $i -le $names.Count; $i++) {
            $wb  += "<sheet name=""$(ConvertTo-XmlText $names[$i - 1])"" sheetId=""$i"" r:id=""rId$i""/>"
            $rel += "<Relationship Id=""rId$i"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$i.xml""/>"
        }
        $rel += "<Relationship Id=""rId$($names.Count + 1)"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
        & $put 'xl/workbook.xml' ($wb + '</sheets></workbook>')
        & $put 'xl/_rels/workbook.xml.rels' $rel
        & $put 'xl/styles.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
        for ($i = 1; $i -le $names.Count; $i++) { & $put "xl/worksheets/sheet$i.xml" (New-SheetXml $Sheets[$i - 1].Headers $Sheets[$i - 1].Rows) }
    } finally { $zip.Dispose() }
}
 
# Écrit un rapport HTML autonome (titre + une table par section) ; utilisé par l'audit utilisateur.
function Export-HtmlReport([string]$Path, [string]$Title, $Sections) {
    $css = '<style>body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;margin:20px;color:#222}h1{font-size:20px}h2{font-size:15px;margin-top:24px}table{border-collapse:collapse;width:100%}th{background:#1f3a5f;color:#fff;text-align:left;padding:6px}td{border-bottom:1px solid #ddd;padding:5px;vertical-align:top}tr:nth-child(even){background:#f6f8fa}</style>'
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("<!DOCTYPE html><html><head><meta charset=""utf-8""><title>$(ConvertTo-XmlText $Title)</title>$css</head><body><h1>$(ConvertTo-XmlText $Title)</h1><p>$(Get-Date -Format 'dd/MM/yyyy HH:mm') - $(ConvertTo-XmlText "$env:USERDOMAIN\$env:USERNAME")</p>")
    foreach ($s in $Sections) {
        [void]$sb.Append("<h2>$(ConvertTo-XmlText $s.Title)</h2><table><tr>")
        foreach ($h in $s.Headers) { [void]$sb.Append("<th>$(ConvertTo-XmlText $h)</th>") }
        [void]$sb.Append('</tr>')
        foreach ($r in $s.Rows) { [void]$sb.Append('<tr>'); foreach ($c in $r) { [void]$sb.Append("<td>$(ConvertTo-XmlText $c)</td>") }; [void]$sb.Append('</tr>') }
        [void]$sb.Append('</table>')
    }
    [void]$sb.Append('</body></html>')
    Set-Content -LiteralPath $Path -Value $sb.ToString() -Encoding UTF8
}
 
# Ouvre l'explorateur Windows en sélectionnant le fichier donné (échec ignoré).
function Show-InExplorer([string]$Path) { try { Start-Process explorer.exe -ArgumentList "/select,`"$Path`"" } catch { } }
# Dossier d'export : C:\Reports (créé au besoin, écriture vérifiée) ; repli sur %APPDATA%\NasRights\Rapports avec avertissement
function Get-ReportDir {
    foreach ($d in @($script:ReportDir, $script:ReportDirFallback)) {
        try {
            if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d -Force -ErrorAction Stop) }
            $probe = Join-Path $d ('.w_' + [guid]::NewGuid().ToString('N'))
            [IO.File]::WriteAllText($probe, ''); Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
            if ($d -ne $script:ReportDir) { Write-Log "Dossier $($script:ReportDir) inaccessible en écriture : exports redirigés vers $d" 'WARN' }
            return $d
        } catch { }
    }
    throw "Aucun dossier d'export accessible en écriture ($($script:ReportDir))."
}
# Chemin complet d'un nouveau fichier d'export : <dossier d'export>\<préfixe>_<horodatage>.<extension>.
function Get-ReportPath([string]$Prefix, [string]$Ext) {
    Join-Path (Get-ReportDir) ('{0}_{1:yyyyMMdd_HHmmss}.{2}' -f $Prefix, (Get-Date), $Ext)
}
# Message de confirmation d'un export : fichier, emplacement, résultat, puis proposition d'ouvrir le dossier
function Show-ExportResult([string]$File, [string[]]$Details = @()) {
    $t = "Export réussi.`n`nFichier : $([IO.Path]::GetFileName($File))`nEmplacement : $([IO.Path]::GetDirectoryName($File))"
    if (Test-Path -LiteralPath $File) { $kb = [Math]::Max(1, [Math]::Round((Get-Item -LiteralPath $File).Length / 1KB)); $t += "`nTaille : $kb Ko" }
    if (@($Details).Count -gt 0) { $t += "`n`nRésultat :`n" + ((@($Details) | ForEach-Object { " - $_" }) -join "`n") }
    $t += "`n`nOuvrir le dossier ?"
    if ([Windows.MessageBox]::Show((Get-DlgOwner), $t, 'Export terminé', 'YesNo', 'Information') -eq 'Yes') { Show-InExplorer $File }
}
#endregion
 
#region ===== AD : scripts de fond (exécutés dans un runspace, sans accès à l'interface) ==================
# Règles : aucun accès aux contrôles WPF ni aux variables du script ; tout passe par les paramètres ; journal via $Sync.Log.
 
# ---- Audit NTFS (fusion de « Audit NTFS v7 - Hybride ») : ACL d'une arborescence, groupes développés en utilisateurs,
#      droits Allow / Deny / effectif par utilisateur. Lecture seule. Tourne dans le runspace d'arrière-plan (annulable).
$script:WkNtfsAudit = {
    param($Sync, $Server, $RootPath, $Depth = 2, $IncludeInherited = $true, $SkipBuiltin = $true, $UserScope = 'Ordinaire', $LargeGroupThreshold = 5000, $AclProvider = $null)
    $ErrorActionPreference = 'Stop'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $Sync.Loaded = 0; $Sync.LargeGroups = 0; $Sync.CancelLogged = $false

    # Écrit un message dans le journal de la tâche d'audit NTFS (file lue par l'interface ; ERROR devient ERR).
    function Write-AuditLog { param([string]$Message, [string]$Level = 'INFO') $lv = if ($Level -eq 'ERROR') { 'ERR' } else { $Level }; $Sync.Log.Enqueue(@($lv, $Message)) }
    # Indique si l'utilisateur a demandé l'annulation de l'audit (journalisée une seule fois).
    function Test-Cancelled {
        if ($Sync.Cancel) { if (-not $Sync.CancelLogged) { $Sync.CancelLogged = $true; Write-AuditLog -Level WARN -Message "Audit annulé par l'utilisateur." }; return $true }
        return $false
    }
    # Enregistre une erreur d'audit (type, détail, message) sans doublon.
    function Add-Erreur {
        param([string]$Type, [string]$Detail, [string]$Message)
        $key = "$Type|$Detail"
        if ($ErreursVues.Add($key)) { [void]$Erreurs.Add([pscustomobject]@{ Type = $Type; Detail = $Detail; Erreur = $Message }) }
    }
    # Vrai si le SID est un compte système ou BUILTIN à ignorer (SYSTEM, Tout le monde, groupes locaux...).
    function Test-BuiltInSid {
        param([string]$Sid)
        if ($BuiltInExact.Contains($Sid)) { return $true }
        foreach ($p in $BuiltInPrefixes) { if ($Sid.StartsWith($p + '-')) { return $true } }
        return $false
    }
    # SID texte -> valeur binaire échappée (\xx) utilisable dans un filtre LDAP objectSid ; $null si le SID est
    # invalide.
    function Convert-SidToLdapValue {
        param([string]$Sid)
        try {
            $s = New-Object System.Security.Principal.SecurityIdentifier($Sid)
            $bytes = New-Object byte[] $s.BinaryLength
            $s.GetBinaryForm($bytes, 0)
            return (($bytes | ForEach-Object { '\' + $_.ToString('X2') }) -join '')
        } catch { return $null }
    }
    # Ajoute un objet AD résolu au cache des SID (clé = SID).
    function Add-SidCacheObject { param($Object); if (-not $Object) { return }; $sid = [string]$Object.ObjectSid; if (-not $sid) { return }; $SidCache[$sid] = $Object }
    # Résout des SID en objets AD par lots de 80 (une requête LDAP par lot, repli unitaire en cas d'échec) et alimente
    # le cache ; un SID sans objet est tracé en erreur.
    function Resolve-SidsBatch {
        param([string[]]$Sids)
        if (-not $Sids) { return }
        $pending = New-Object System.Collections.Generic.List[string]
        foreach ($sid in ($Sids | Sort-Object -Unique)) {
            if ([string]::IsNullOrWhiteSpace($sid)) { continue }
            if ($SidCache.ContainsKey($sid)) { continue }
            if ($SkipBuiltin -and (Test-BuiltInSid $sid)) { $SidCache[$sid] = $null; continue }
            [void]$pending.Add($sid)
        }
        if ($pending.Count -eq 0) { return }
        for ($offset = 0; $offset -lt $pending.Count; $offset += 80) {
            if (Test-Cancelled) { return }
            $chunk = @($pending | Select-Object -Skip $offset -First 80)
            $parts = New-Object System.Collections.Generic.List[string]
            foreach ($sid in $chunk) {
                $v = Convert-SidToLdapValue $sid
                if ($v) { [void]$parts.Add("(objectSid=$v)") } else { $SidCache[$sid] = $null }
            }
            if ($parts.Count -eq 0) { continue }
            $filter = '(|' + ($parts -join '') + ')'
            try {
                $objects = @(Get-ADObject -LDAPFilter $filter -Properties objectClass, sAMAccountName, name, distinguishedName, objectSid, adminCount @AD -ErrorAction Stop)
                foreach ($obj in $objects) { Add-SidCacheObject $obj }
            } catch {
                Add-Erreur -Type 'Resolution SID batch' -Detail (($chunk -join ', ')) -Message $_.Exception.Message
                foreach ($sid in $chunk) {      # repli unitaire : quelques requêtes de plus plutôt que des résultats perdus
                    if ($SidCache.ContainsKey($sid)) { continue }
                    try {
                        $obj = Get-ADObject -Filter { ObjectSID -eq $sid } -Properties objectClass, sAMAccountName, name, distinguishedName, objectSid, adminCount @AD -ErrorAction Stop | Select-Object -First 1
                        if ($obj) { Add-SidCacheObject $obj } else { $SidCache[$sid] = $null }
                    } catch { $SidCache[$sid] = $null; Add-Erreur -Type 'SID non resolu' -Detail $sid -Message $_.Exception.Message }
                }
            }
        }
        foreach ($sid in $pending) {
            if (-not $SidCache.ContainsKey($sid)) {
                $SidCache[$sid] = $null
                Add-Erreur -Type 'SID non resolu' -Detail $sid -Message 'Aucun objet AD correspondant (SID orphelin ou principal hors domaine).'
            }
        }
    }
    # Échappe un DN pour un filtre LDAP (\, (, ), *, caractère nul).
    function Escape-LdapDnValue {
        param([string]$Value)
        if ($null -eq $Value) { return '' }
        return $Value -replace '\\', '\5c' -replace '\(', '\28' -replace '\)', '\29' -replace '\*', '\2a' -replace [char]0, '\00'
    }
    # Filtre LDAP des utilisateurs à conserver selon le mode (Tous, Ordinaire, OrdinaireEtTechnique) : exclut
    # adminCount=1 et les comptes adm, svc, sa, gmsa.
    function Get-LdapUserScopeFilter {
        param([string]$Scope)
        if ($Scope -eq 'Tous') { return '(&(objectCategory=person)(objectClass=user))' }
        $parts = New-Object System.Collections.Generic.List[string]
        [void]$parts.Add('(objectCategory=person)'); [void]$parts.Add('(objectClass=user)')
        if ($Scope -eq 'Ordinaire' -or $Scope -eq 'OrdinaireEtTechnique') { [void]$parts.Add('(!(adminCount=1))') }
        if ($Scope -eq 'Ordinaire') {
            foreach ($prefix in @('adm-*', 'adm_*', 'adm.*', 'adm*', 'admin-*', 'admin_*', 'admin.*', 'svc-*', 'svc_*', 'svc.*', 'service-*', 'service_*', 'service.*', 'sa-*', 'sa_*', 'sa.*', 'gmsa-*', 'gmsa_*', 'gmsa.*')) {
                [void]$parts.Add("(!(sAMAccountName=$prefix))")
            }
        }
        return '(&' + ($parts -join '') + ')'
    }
    # Vrai si un compte AD est conservé selon le mode choisi : exclut adminCount=1 et adm-, et selon le mode svc-,
    # sa-, gmsa-.
    function Test-UserIncluded {
        param($UserObject, [string]$Scope)
        if (-not $UserObject) { return $false }
        if ($Scope -eq 'Tous') { return $true }
        $sam = [string]$UserObject.sAMAccountName
        $adminCount = 0
        try { if ($null -ne $UserObject.adminCount) { $adminCount = [int]$UserObject.adminCount } } catch { }
        $isAdmin = ($adminCount -eq 1) -or ($sam -match '^(?i:adm|admin)([._-]|$)')
        if ($Scope -eq 'OrdinaireEtTechnique') { return (-not $isAdmin) }
        if ($isAdmin) { return $false }
        $isService = $sam -match '^(?i:svc|service|gmsa)([._-]|$)' -or $sam -match '^(?i:sa)([._-]|$)'
        return (-not $isService)
    }
    # Utilisateurs retenus d'un groupe, imbriqués inclus (filtrage côté LDAP), avec cache par groupe ; journalise les
    # groupes volumineux.
    function Get-GroupUsers {
        param([string]$GroupDN)
        if ($GroupUsersCache.ContainsKey($GroupDN)) { return $GroupUsersCache[$GroupDN] }
        # Filtrage côté LDAP : pour un groupe de plusieurs milliers de membres, on ne rapatrie pas les comptes explicitement exclus.
        $users = New-Object System.Collections.ArrayList
        try {
            $escaped = Escape-LdapDnValue $GroupDN
            $baseFilter = Get-LdapUserScopeFilter -Scope $UserScope
            $filter = $baseFilter.Substring(0, $baseFilter.Length - 1) + "(memberOf:1.2.840.113556.1.4.1941:=$escaped))"
            foreach ($u in Get-ADUser -LDAPFilter $filter -Properties name, sAMAccountName, distinguishedName, adminCount -ResultPageSize 1000 @AD -ErrorAction Stop) {
                if (Test-Cancelled) { break }
                if (Test-UserIncluded -UserObject $u -Scope $UserScope) {
                    [void]$users.Add([pscustomobject]@{ Sam = [string]$u.SamAccountName; Name = [string]$u.Name; DN = [string]$u.DistinguishedName; AdminCount = [int]$(if ($null -eq $u.adminCount) { 0 } else { $u.adminCount }) })
                }
            }
        } catch { Add-Erreur -Type 'Groupe AD non enumere' -Detail $GroupDN -Message $_.Exception.Message }
        $arr = $users.ToArray()
        if ($arr.Count -ge $LargeGroupThreshold) {
            $Sync.LargeGroups++
            Write-AuditLog -Level INFO -Message ("Groupe volumineux : {0} utilisateur(s) retenu(s) -- {1}" -f $arr.Count, $GroupDN)
        }
        $GroupUsersCache[$GroupDN] = $arr
        return $arr
    }
    # Fiche utilisateur de l'audit (login, nom complet, adminCount), mise en cache par DN.
    function Get-UserInfo {
        param([string]$Sam, [string]$Name, [string]$DN, [int]$AdminCount = 0)
        if ($UserInfoCache.ContainsKey($DN)) { return $UserInfoCache[$DN] }
        $info = [pscustomobject]@{ Sam = $Sam; NomComplet = $Name; AdminCount = $AdminCount }
        $UserInfoCache[$DN] = $info
        return $info
    }
    # Masque de droits NTFS -> 5 indicateurs 0/1 : lecture, écriture, modification, suppression, contrôle total.
    function Get-Flags {
        param([int]$Rights)
        $full = ([int]$Rights -band $MaskFullControl) -eq $MaskFullControl
        $read = ([int]$Rights -band $MaskLecture) -ne 0
        $write = ([int]$Rights -band $MaskEcriture) -ne 0
        $modify = ([int]$Rights -band $MaskModify) -eq $MaskModify
        $delete = ([int]$Rights -band $MaskSuppression) -ne 0
        return @([int]$read, [int]$write, [int]$modify, [int]$delete, [int]$full)
    }
    # Libellé lisible des droits EFFECTIFS (Allow net de tout Deny) : Contrôle total, liste des droits, ou « Aucun
    # accès ».
    function Format-EffectifLabel {
        # Libellé du jeu de droits EFFECTIFS (Allow net de tout Deny explicite). Les colonnes Lecture / Écriture / ... affichent les Allow bruts.
        param([int[]]$Effective)
        if ($Effective[4]) { return 'Controle total' }
        $l = New-Object System.Collections.Generic.List[string]
        if ($Effective[0]) { [void]$l.Add('Lecture') }
        if ($Effective[1]) { [void]$l.Add('Ecriture') }
        if ($Effective[2]) { [void]$l.Add('Modification') }
        if ($Effective[3]) { [void]$l.Add('Suppression') }
        if ($l.Count -eq 0) { return 'Aucun acces' }
        return ($l -join ', ')
    }
    # Cumule les droits d'un utilisateur sur un dossier : Allow et Deny suivis séparément, droit par droit, avec la
    # source (Direct ou nom du groupe).
    function Add-Access {
        param([string]$DN, $Info, [string]$Folder, [string]$Source, [int[]]$Flags, [string]$AccessType)
        # Allow et Deny sont suivis SÉPARÉMENT, droit par droit : un Deny explicite neutralise uniquement le(s) droit(s) qu'il vise.
        $key = "$DN|$Folder"
        $row = $Access[$key]
        if (-not $row) {
            $row = [pscustomobject]@{ Info = $Info; Folder = $Folder; Sources = New-Object System.Collections.Generic.HashSet[string]; Denies = New-Object System.Collections.Generic.HashSet[string]; F = @(0, 0, 0, 0, 0); DenyF = @(0, 0, 0, 0, 0) }
            $Access[$key] = $row
        }
        if ($AccessType -eq 'Allow') { [void]$row.Sources.Add($Source); for ($i = 0; $i -lt 5; $i++) { if ($Flags[$i]) { $row.F[$i] = 1 } } }
        else { [void]$row.Denies.Add($Source); for ($i = 0; $i -lt 5; $i++) { if ($Flags[$i]) { $row.DenyF[$i] = 1 } } }
    }
    # Booléen -> « Oui » ou « Non ».
    function OuiNon([object]$v) { if ([bool]$v) { return 'Oui' }; return 'Non' }

    try {
        $Sync.Phase = 'Initialisation'
        try { Import-Module ActiveDirectory -ErrorAction Stop } catch { throw "Module ActiveDirectory requis introuvable : $($_.Exception.Message)" }
        if (-not (Test-Path -LiteralPath $RootPath -PathType Container)) { throw "Chemin racine introuvable ou inaccessible : '$RootPath'" }
        $AD = @{ Server = $Server }
        Write-AuditLog -Level INFO -Message "Serveur AD : $Server"

        $SidCache = @{}; $UserInfoCache = @{}; $GroupUsersCache = @{}; $Access = @{}
        $Erreurs = New-Object System.Collections.Generic.List[object]
        $ErreursVues = New-Object System.Collections.Generic.HashSet[string]
        $BuiltInPrefixes = @('S-1-0', 'S-1-1', 'S-1-2', 'S-1-3', 'S-1-5-32', 'S-1-15', 'S-1-16')
        $BuiltInExact = New-Object System.Collections.Generic.HashSet[string]
        foreach ($x in @('S-1-5-4', 'S-1-5-6', 'S-1-5-7', 'S-1-5-9', 'S-1-5-11', 'S-1-5-13', 'S-1-5-15', 'S-1-5-17', 'S-1-5-18', 'S-1-5-19', 'S-1-5-20')) { [void]$BuiltInExact.Add($x) }
        $FSR = [System.Security.AccessControl.FileSystemRights]
        $MaskFullControl = [int]$FSR::FullControl
        $MaskModify = [int]$FSR::Modify
        $MaskLecture = [int]($FSR::ReadData -bor $FSR::ReadAttributes -bor $FSR::ReadExtendedAttributes -bor $FSR::ReadPermissions -bor $FSR::ExecuteFile)
        $MaskEcriture = [int]($FSR::WriteData -bor $FSR::AppendData -bor $FSR::WriteAttributes -bor $FSR::WriteExtendedAttributes -bor $FSR::CreateDirectories)
        $MaskSuppression = [int]($FSR::Delete -bor $FSR::DeleteSubdirectoriesAndFiles)

        Write-AuditLog -Level INFO -Message "=== Audit NTFS : '$RootPath' | N$Depth | Hérité=$IncludeInherited | Comptes=$UserScope ==="
        $Sync.Phase = 'Lecture des ACL'

        # Énumération paresseuse : aucun tableau de tous les dossiers n'est construit.
        $root = [System.IO.DirectoryInfo](Get-Item -LiteralPath $RootPath -ErrorAction Stop)
        $stack = New-Object 'System.Collections.Generic.Stack[object]'
        $stack.Push([pscustomobject]@{ Item = $root; Level = 0 })
        $analyzed = 0; $aceCount = 0; $allowCount = 0; $denyCount = 0; $excludedAdminCount = 0; $excludedServiceCount = 0

        while ($stack.Count -gt 0) {
            if (Test-Cancelled) { return @{ Cancelled = $true } }
            $node = $stack.Pop(); $dir = $node.Item; $level = [int]$node.Level
            $analyzed++
            if (($analyzed % 10) -eq 0 -or $analyzed -eq 1) {
                $Sync.Loaded = $analyzed
                $Sync.Text = "Audit NTFS : $analyzed dossier(s) - $aceCount ACE - $($Access.Count) ligne(s) - $($dir.Name)"
            }
            if (($analyzed % 500) -eq 0) { Write-AuditLog -Level INFO -Message ("ACL : {0} dossier(s) analysés -- {1}" -f $analyzed, $dir.FullName) }

            try {
                if ($AclProvider) { $aces = @(& $AclProvider $dir) }
                else { $acl = $dir.GetAccessControl('Access'); $aces = $acl.GetAccessRules($true, $IncludeInherited, [System.Security.Principal.SecurityIdentifier]) }
            } catch {
                Add-Erreur -Type 'ACL illisible' -Detail $dir.FullName -Message $_.Exception.Message
                $aces = @()
            }

            # Résolution des SID par lots au niveau du dossier : nettement moins de requêtes LDAP.
            $sidList = New-Object System.Collections.Generic.List[string]
            foreach ($ace in $aces) {
                $aceCount++
                $sid = [string]$ace.IdentityReference.Value
                if ($sid -and -not (Test-BuiltInSid $sid)) { [void]$sidList.Add($sid) }
            }
            Resolve-SidsBatch -Sids @($sidList | Sort-Object -Unique)
            if (Test-Cancelled) { return @{ Cancelled = $true } }

            foreach ($ace in $aces) {
                if (Test-Cancelled) { return @{ Cancelled = $true } }
                $sid = [string]$ace.IdentityReference.Value
                if (-not $sid) { continue }
                if ($SkipBuiltin -and (Test-BuiltInSid $sid)) { continue }
                $obj = if ($SidCache.ContainsKey($sid)) { $SidCache[$sid] } else { $null }
                $type = [string]$ace.AccessControlType
                $flags = Get-Flags -Rights ([int]$ace.FileSystemRights)
                if (-not $obj) {
                    if (-not $SkipBuiltin) {
                        $info = [pscustomobject]@{ Sam = $sid; NomComplet = $sid; AdminCount = 0 }
                        Add-Access -DN ("SID:" + $sid) -Info $info -Folder $dir.FullName -Source 'Principal non resolu' -Flags $flags -AccessType $type
                    }
                    continue
                }
                try {
                    if ($obj.objectClass -contains 'user') {
                        $ac = 0; try { if ($null -ne $obj.adminCount) { $ac = [int]$obj.adminCount } } catch { }
                        if (-not (Test-UserIncluded -UserObject $obj -Scope $UserScope)) {
                            $sam = [string]$obj.sAMAccountName
                            if (($ac -eq 1) -or ($sam -match '^(?i:adm|admin)([._-]|$)')) { $excludedAdminCount++ } else { $excludedServiceCount++ }
                            continue
                        }
                        $info = Get-UserInfo -Sam $obj.sAMAccountName -Name $obj.Name -DN $obj.DistinguishedName -AdminCount $ac
                        Add-Access -DN $obj.DistinguishedName -Info $info -Folder $dir.FullName -Source 'Direct' -Flags $flags -AccessType $type
                        if ($type -eq 'Allow') { $allowCount++ } else { $denyCount++ }
                    }
                    elseif ($obj.objectClass -contains 'group') {
                        $members = Get-GroupUsers -GroupDN $obj.DistinguishedName
                        foreach ($u in $members) {
                            $info = Get-UserInfo -Sam $u.Sam -Name $u.Name -DN $u.DN -AdminCount ([int]$u.AdminCount)
                            Add-Access -DN $u.DN -Info $info -Folder $dir.FullName -Source $obj.Name -Flags $flags -AccessType $type
                        }
                        if ($type -eq 'Allow') { $allowCount++ } else { $denyCount++ }
                    }
                } catch { Add-Erreur -Type 'ACE non traitee' -Detail "$($dir.FullName) :: SID=$sid" -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)" }
            }

            if ($level -lt $Depth) {
                try { foreach ($child in $dir.EnumerateDirectories()) { if ($Sync.Cancel) { break }; $stack.Push([pscustomobject]@{ Item = $child; Level = ($level + 1) }) } }
                catch { Add-Erreur -Type 'Dossier inaccessible' -Detail $dir.FullName -Message $_.Exception.Message }
            }
        }
        $Sync.Loaded = $analyzed
        Write-AuditLog -Level OK -Message "Lecture terminée : $analyzed dossier(s), $aceCount ACE(s), $($Access.Count) ligne(s) utilisateur."
        Write-AuditLog -Level INFO -Message "ACE Allow=$allowCount | Deny=$denyCount | SID cache=$($SidCache.Count) | groupes=$($GroupUsersCache.Count) | utilisateurs=$($UserInfoCache.Count) | exclus admin=$excludedAdminCount | exclus services=$excludedServiceCount"
        if (Test-Cancelled) { return @{ Cancelled = $true } }

        $Sync.Phase = 'Construction des résultats'; $Sync.Text = 'Audit NTFS : construction des résultats...'
        $RowsBuilder = New-Object System.Collections.ArrayList
        $rowIndex = 0
        foreach ($r in @($Access.Values)) {
            $rowIndex++
            try {
                $via = @($r.Sources | ForEach-Object { [string]$_ } | Sort-Object) -join ', '
                $deny = @($r.Denies | ForEach-Object { [string]$_ } | Sort-Object) -join ', '
                $f = @($r.F | ForEach-Object { [int]$_ }); while ($f.Count -lt 5) { $f += 0 }
                $df = @($r.DenyF | ForEach-Object { [int]$_ }); while ($df.Count -lt 5) { $df += 0 }
                # Résultat NET : Lecture/Écriture/Modification/Suppression = Allow ET NON Deny (droit par droit).
                # Contrôle total = Allow total ET aucun Deny sur la ligne (un Deny partiel neutralise le contrôle total).
                $anyDeny = [bool]($r.Denies.Count -gt 0)
                $effective = @(0, 0, 0, 0, 0)
                for ($i = 0; $i -lt 4; $i++) { $effective[$i] = [int](($f[$i] -eq 1) -and ($df[$i] -ne 1)) }
                $effective[4] = [int](($f[4] -eq 1) -and (-not $anyDeny))
                $effectifLabel = Format-EffectifLabel -Effective $effective
                $objRow = [pscustomobject][ordered]@{
                    Utilisateur = [string]$r.Info.Sam; NomComplet = [string]$r.Info.NomComplet; AccesVia = [string]$via
                    ControleTotal = (OuiNon $f[4]); DenyDetecte = (OuiNon $anyDeny); DenyVia = [string]$deny; AccesEffectif = [string]$effectifLabel
                    'Nom complet' = [string]$r.Info.NomComplet; Dossier = [string]$r.Folder; 'Acces via' = [string]$via
                    Lecture = (OuiNon $f[0]); 'Ecriture' = (OuiNon $f[1]); Modification = (OuiNon $f[2]); Suppression = (OuiNon $f[3])
                    'Controle total' = (OuiNon $f[4]); 'Deny detecte' = (OuiNon $anyDeny); 'Deny via' = [string]$deny; 'Acces effectif' = [string]$effectifLabel
                }
                [void]$RowsBuilder.Add([object]$objRow)
            } catch { Add-Erreur -Type 'Construction ligne echouee' -Detail "index=$rowIndex" -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)" }
        }
        $Rows = @($RowsBuilder.ToArray())
        if ($Rows.Count -gt 1) { $Rows = @($Rows | Sort-Object -Property Utilisateur, Dossier) }

        # Synthèse par utilisateur : table de hachage native, un seul passage (évite les ArgumentException de Group-Object sur PS 5.1).
        $SynthMap = @{}
        foreach ($row in @($Rows)) {
            try {
                $userKey = [string]$row.Utilisateur
                if (-not $SynthMap.ContainsKey($userKey)) {
                    $SynthMap[$userKey] = [ordered]@{ Utilisateur = $userKey; 'Nom complet' = [string]$row.'Nom complet'; 'Nb dossiers' = 0; Lecture = $false; 'Ecriture' = $false; Modification = $false; Suppression = $false; 'Controle total' = $false; 'Deny detecte' = $false }
                }
                $syn = $SynthMap[$userKey]
                $syn['Nb dossiers'] = [int]$syn['Nb dossiers'] + 1
                if ([string]$row.Lecture -eq 'Oui') { $syn['Lecture'] = $true }
                if ([string]$row.'Ecriture' -eq 'Oui') { $syn['Ecriture'] = $true }
                if ([string]$row.Modification -eq 'Oui') { $syn['Modification'] = $true }
                if ([string]$row.Suppression -eq 'Oui') { $syn['Suppression'] = $true }
                if ([string]$row.'Controle total' -eq 'Oui') { $syn['Controle total'] = $true }
                if ([string]$row.'Deny detecte' -eq 'Oui') { $syn['Deny detecte'] = $true }
            } catch { Add-Erreur -Type 'Construction synthese echouee' -Detail ([string]$row.Utilisateur) -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)" }
        }
        $SyntheseBuilder = New-Object System.Collections.ArrayList
        foreach ($key in @($SynthMap.Keys)) {
            $syn = $SynthMap[$key]
            [void]$SyntheseBuilder.Add([object][pscustomobject][ordered]@{
                Utilisateur = [string]$syn['Utilisateur']; 'Nom complet' = [string]$syn['Nom complet']; 'Nb dossiers' = [int]$syn['Nb dossiers']
                Lecture = (OuiNon ([bool]$syn['Lecture'])); 'Ecriture' = (OuiNon ([bool]$syn['Ecriture'])); Modification = (OuiNon ([bool]$syn['Modification']))
                Suppression = (OuiNon ([bool]$syn['Suppression'])); 'Controle total' = (OuiNon ([bool]$syn['Controle total'])); 'Deny detecte' = (OuiNon ([bool]$syn['Deny detecte']))
            })
        }
        $Synthese = @($SyntheseBuilder.ToArray())
        if ($Synthese.Count -gt 1) { $Synthese = @($Synthese | Sort-Object -Property Utilisateur) }
        $sw.Stop()
        Write-AuditLog -Level OK -Message ("Audit NTFS terminé : {0} dossier(s), {1} utilisateur(s), {2} ligne(s), {3} erreur(s), durée {4}" -f $analyzed, $Synthese.Count, $Rows.Count, $Erreurs.Count, $sw.Elapsed.ToString('hh\:mm\:ss'))
        return @{
            Cancelled = $false; Rows = [object[]]@($Rows); Synthese = [object[]]@($Synthese); Errors = @($Erreurs | ForEach-Object { $_ })
            Stats = [pscustomobject]@{ Racine = $RootPath; Profondeur = [int]$Depth; Dossiers = [int]$analyzed; ACE = [int]$aceCount; Lignes = [int]$Rows.Count; Utilisateurs = [int]$Synthese.Count
                SIDs = [int]$SidCache.Count; Groupes = [int]$GroupUsersCache.Count; ExclusAdmin = [int]$excludedAdminCount; ExclusService = [int]$excludedServiceCount
                ModeComptes = [string]$UserScope; GroupesVolumineux = [int]$Sync.LargeGroups; Erreurs = [int]$Erreurs.Count; Duree = $sw.Elapsed.ToString('hh\:mm\:ss') }
        }
    } catch {
        Write-AuditLog -Level ERROR -Message "Erreur moteur : $($_.Exception.GetType().Name): $($_.Exception.Message)"
        throw
    }
}

$script:WkSearchUsers = {
    param($Sync, $Server, $Filter, $Max)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    $Sync.Text = "Interrogation de l'AD..."
    $props = 'displayName', 'mail', 'department', 'title', 'lastLogonTimestamp'
    $Sync.Loaded = 0
    $res = @(Get-ADUser -LDAPFilter $Filter -Properties $props -Server $Server -ResultSetSize ($Max + 1) -ResultPageSize 1000 | ForEach-Object { $Sync.Loaded++; if (($Sync.Loaded % 250) -eq 0) { $Sync.Text = "Interrogation de l'AD : $($Sync.Loaded) utilisateurs lus..." }; $_ })
    $items = New-Object 'System.Collections.Generic.List[object]'
    $n = 0
    foreach ($u in $res) {
        if ($Sync.Cancel -or $n -ge $Max) { break }
        $n++
        $ll = ''
        if ($u.lastLogonTimestamp) { try { $ll = [DateTime]::FromFileTime([int64]$u.lastLogonTimestamp).ToString('yyyy-MM-dd') } catch { } }
        $items.Add((New-Object AdUserItem -Property @{
            Name = $(if ($u.displayName) { "$($u.displayName)" } else { "$($u.Name)" }); Sam = "$($u.SamAccountName)"; Email = "$($u.mail)"
            Department = "$($u.department)"; Title = "$($u.title)"; Dn = "$($u.DistinguishedName)"; Enabled = [bool]$u.Enabled
            LastLogon = $ll; ObjectType = 'Utilisateur'; Membership = ''
        }))
        if ($n % 250 -eq 0) { $Sync.Text = "Chargement : $n" }
    }
    @{ Items = $items.ToArray(); Truncated = ($res.Count -gt $Max) }
}
 
$script:WkSearchGroups = {
    param($Sync, $Server, $Filter, $Max, $PrivCfg, $PrivFn, $WithCounts)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    Set-Item -Path function:Test-PrivilegedGroup -Value ([scriptblock]::Create($PrivFn))
    $Sync.Text = "Interrogation de l'AD..."
    $props = @('description', 'adminCount')
    $withMember = $false
    if ($WithCounts) {      # effectifs réels uniquement si le résultat reste raisonnable (<= 400 groupes) : sinon « … » (calculé au clic)
        $probe = @(Get-ADGroup -LDAPFilter $Filter -Server $Server -ResultSetSize 401 -ResultPageSize 1000)
        if ($probe.Count -le 400) { $withMember = $true; $props += 'member' }
    }
    $Sync.Loaded = 0
    # Groupe privilégié : mêmes règles que Test-PrivilegedGroup, évaluées par ensembles (sans appel de fonction par groupe)
    $bset = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase); foreach ($x in @($PrivCfg.Builtin)) { if ($x) { [void]$bset.Add("$x") } }
    $nset = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase); foreach ($x in @($PrivCfg.Names)) { if ($x) { [void]$nset.Add("$x") } }
    $rset = New-Object 'System.Collections.Generic.HashSet[int]'; foreach ($x in @($PrivCfg.Rids)) { $ri = 0; if ([int]::TryParse("$x", [ref]$ri)) { [void]$rset.Add($ri) } }
    $ridRx = [regex]::new('^S-1-5-21-[\d-]+-(\d+)$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)      # -match de PowerShell ignore la casse : même comportement
    $items = New-Object 'System.Collections.Generic.List[object]'
    $seen = 0
    Get-ADGroup -LDAPFilter $Filter -Properties $props -Server $Server -ResultSetSize ($Max + 1) -ResultPageSize 1000 | ForEach-Object {
        $Sync.Loaded++
        if (($Sync.Loaded % 250) -eq 0) { $Sync.Text = "Interrogation de l'AD : $($Sync.Loaded) groupes lus..." }
        $seen++
        if ($Sync.Cancel -or $items.Count -ge $Max) { return }
        $g = $_
        $sc = "$($g.GroupScope)"
        $col = switch ($sc) { 'Global' { '#3B82F6' } 'Universal' { '#A855F7' } 'DomainLocal' { '#10B981' } default { '#6B7280' } }
        $sid = "$($g.SID.Value)"; $nm = "$($g.Name)"
        $priv = ("$($g.adminCount)" -eq '1') -or $bset.Contains($sid) -or ($nm.Length -gt 0 -and $nset.Contains($nm))
        if (-not $priv) { $m = $ridRx.Match($sid); if ($m.Success) { $rid = 0; if ([int]::TryParse($m.Groups[1].Value, [ref]$rid) -and $rset.Contains($rid)) { $priv = $true } } }
        $mc = if ($withMember) { $c = @($g.member).Count; if ($c -ge 1500) { '1500+' } else { "$c" } } else { '…' }
        $items.Add([AdGroupItem]::Create($nm, "$($g.SamAccountName)", "$($g.DistinguishedName)", $sid, $sc, "$($g.GroupCategory)", "$($g.description)", $col, $mc, [bool]$priv))
    }
    @{ Items = $items.ToArray(); Truncated = ($seen -gt $Max) }
}
 
# Membres directs (et effectifs via LDAP_MATCHING_RULE_IN_CHAIN) de N groupes : une requête paginée par groupe (pas de N+1, pas de limite 5000)
$script:WkMembers = {
    param($Sync, $Server, $Groups, $Effective)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    $props = 'objectClass', 'sAMAccountName', 'mail', 'department', 'title', 'userAccountControl', 'lastLogonTimestamp', 'displayName'
    $Sync.Total = @($Groups).Count
    $out = New-Object 'System.Collections.Generic.List[object]'
    foreach ($g in $Groups) {
        if ($Sync.Cancel) { break }
        $Sync.Text = "Membres de $($g.Name)..."; $Sync.Phase = 'directs'; $Sync.Loaded = 0
        $q = @{ LDAPFilter = "(memberOf=$($g.DnEsc))"; Server = $Server; ResultPageSize = 1000 }
        if (-not $Effective) { $q.Properties = $props }      # mode effectif : cette requête ne sert qu'à marquer « Directe » (DN seul, léger) ; les attributs viennent de la requête imbriquée
        $direct = @(Get-ADObject @q | ForEach-Object { $Sync.Loaded++; if (($Sync.Loaded % 25) -eq 0) { $Sync.Text = "Membres de $($g.Name) : $($Sync.Loaded) lus..." }; $_ })
        $directSet = @{}; foreach ($d in $direct) { $directSet[$d.DistinguishedName] = $true }
        $all = $direct
        if ($Effective) {
            $Sync.Phase = 'effectifs (groupes imbriqués inclus)'; $Sync.Loaded = 0
            $all = @(Get-ADObject -LDAPFilter "(memberOf:1.2.840.113556.1.4.1941:=$($g.DnEsc))" -Properties $props -Server $Server -ResultPageSize 1000 | ForEach-Object { $Sync.Loaded++; if (($Sync.Loaded % 25) -eq 0) { $Sync.Text = "Membres de $($g.Name) : $($Sync.Loaded) lus..." }; $_ })
        }
        $items = New-Object 'System.Collections.Generic.List[object]'
        foreach ($o in $all) {
            $cls = "$($o.objectClass)"
            $type = switch ($cls) { 'computer' { 'Ordinateur' } 'group' { 'Groupe' } 'user' { 'Utilisateur' } 'inetOrgPerson' { 'Utilisateur' } default { $cls } }
            $ll = ''
            if ($o.lastLogonTimestamp) { try { $ll = [DateTime]::FromFileTime([int64]$o.lastLogonTimestamp).ToString('yyyy-MM-dd') } catch { } }
            $enabled = $true
            if ($null -ne $o.userAccountControl) { $enabled = -not ([int]$o.userAccountControl -band 2) }
            $items.Add((New-Object AdUserItem -Property @{
                Name = $(if ($o.displayName) { "$($o.displayName)" } else { "$($o.Name)" }); Sam = "$($o.sAMAccountName)"; Email = "$($o.mail)"
                Department = "$($o.department)"; Title = "$($o.title)"; Dn = "$($o.DistinguishedName)"; Enabled = $enabled; LastLogon = $ll
                ObjectType = $type; Membership = $(if ($directSet.ContainsKey($o.DistinguishedName)) { 'Directe' } else { 'Imbriquée' })
            }))
        }
        $out.Add(@{ GroupDn = $g.Dn; GroupName = $g.Name; Eff = [bool]$Effective; Direct = $direct.Count; Effective = $all.Count; Items = $items.ToArray() })
        $Sync.Done++
    }
    $out.ToArray()
}
 
# Groupes de N utilisateurs : directs, indirects (chaîne) et groupe principal, avec marquage « privilégié »
$script:WkUserGroups = {
    param($Sync, $Server, $Users, $DomainSid, $PrivCfg, $PrivFn, $DirectOnly, $FastIndirect)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    Set-Item -Path function:Test-PrivilegedGroup -Value ([scriptblock]::Create($PrivFn))
    $Sync.Total = @($Users).Count
    $out = New-Object 'System.Collections.Generic.List[object]'
    # Construit la ligne de liste d'un groupe AD (nom, scope et sa couleur, catégorie, SID, privilégié ou non, type
    # d'appartenance).
    function New-GroupItem2($g, $membership) {
        $sc = "$($g.GroupScope)"
        $col = switch ($sc) { 'Global' { '#3B82F6' } 'Universal' { '#A855F7' } 'DomainLocal' { '#10B981' } default { '#6B7280' } }
        $sid = "$($g.SID.Value)"
        New-Object AdGroupItem -Property @{
            Name = "$($g.Name)"; Sam = "$($g.SamAccountName)"; Dn = "$($g.DistinguishedName)"; Sid = $sid; Scope = $sc; Category = "$($g.GroupCategory)"
            Description = "$($g.description)"; ScopeColor = $col; Membership = $membership; MemberCount = ''
            Privileged = (Test-PrivilegedGroup $sid $g.adminCount "$($g.Name)" $PrivCfg)
        }
    }
    # Résout par paquets de 40 valeurs (DN ou SID) des groupes AD : une requête LDAP par paquet.
    function Get-GroupsBatch([string[]]$Values, [string]$Attr) {      # résolution par paquets de 40 valeurs : une requête par paquet
        $out = New-Object 'System.Collections.Generic.List[object]'
        for ($i = 0; $i -lt $Values.Count; $i += 40) {
            $last = [Math]::Min($i + 39, $Values.Count - 1)
            $f = '(|' + ((@($Values[$i..$last]) | ForEach-Object { "($Attr=" + [regex]::Replace($_, '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value }) + ')' }) -join '') + ')'
            foreach ($g in @(Get-ADGroup -LDAPFilter $f -Properties description, adminCount -Server $Server -ResultPageSize 1000)) { $out.Add($g) }
        }
        $out.ToArray()
    }
    foreach ($usr in $Users) {
        if ($Sync.Cancel) { break }
        $Sync.Text = "Groupes de $($usr.Name)..."
        # DirectOnly (fenêtre « Gérer les droits », copie de droits) : memberOf + groupe principal seulement, sans groupes imbriqués ni attribut calculé (LockedOut) très lent.
        # FastIndirect : groupes indirects via tokenGroups (calculé côté serveur) au lieu de la requête imbriquée member:1.2.840.113556.1.4.1941: qui parcourt tout l'annuaire.
        $props = @('memberOf', 'primaryGroupID', 'displayName', 'mail', 'department', 'title', 'manager', 'lastLogonTimestamp', 'passwordLastSet', 'PasswordNeverExpires', 'whenCreated', 'UserPrincipalName')
        if (-not $DirectOnly) { $props += 'LockedOut'; if ($FastIndirect) { $props += 'tokenGroups' } }
        $u = Get-ADUser -Identity $usr.Dn -Properties $props -Server $Server
        $direct = @{}; foreach ($d in @($u.memberOf)) { if ($d) { $direct["$d"] = $true } }
        $esc = [regex]::Replace("$($usr.Dn)", '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value })
        $mode = 'chain'; $groups = $null
        if ($DirectOnly -or $FastIndirect) {
            $dns = @($u.memberOf | Where-Object { $_ } | ForEach-Object { "$_" })
            $Sync.Text = "Groupes de $($usr.Name) : $($dns.Count) groupe(s) direct(s)..."
            $gl = New-Object 'System.Collections.Generic.List[object]'; $found = @{}
            foreach ($g in @(Get-GroupsBatch $dns 'distinguishedName')) { $found["$($g.DistinguishedName)"] = $true; $gl.Add($g); $Sync.Loaded++ }
            foreach ($dn in $dns) {      # groupe non résolu sur ce contrôleur (autre domaine de la forêt) : affiché quand même
                if (-not $found.ContainsKey($dn)) {
                    $cn = ([regex]::Match($dn, '^CN=((?:\\.|[^,])+)')).Groups[1].Value -replace '\\(.)', '$1'
                    $gl.Add([pscustomobject]@{ Name = $cn; SamAccountName = ''; DistinguishedName = $dn; SID = $null; GroupScope = 'Inconnu'; GroupCategory = ''; description = 'Non résolu sur ce contrôleur (groupe d''un autre domaine ?)'; adminCount = 0 })
                }
            }
            if ($DirectOnly) { $groups = $gl.ToArray(); $mode = 'direct' }
            else {
                try {
                    $tg = @($u.tokenGroups | ForEach-Object { if ($_ -is [byte[]]) { (New-Object Security.Principal.SecurityIdentifier($_, 0)).Value } else { "$($_.Value)" } } | Where-Object { $_ })
                    if ($tg.Count -eq 0) { throw 'tokenGroups vide' }
                    $have = @{}; foreach ($g in $gl) { if ($g.SID) { $have["$($g.SID.Value)"] = $true } }
                    $pgSid = if ($DomainSid -and $u.primaryGroupID) { "$DomainSid-$($u.primaryGroupID)" } else { '' }
                    $need = @($tg | Where-Object { -not $have.ContainsKey($_) -and $_ -ne $pgSid } | Select-Object -Unique)
                    $Sync.Text = "Groupes de $($usr.Name) : $($need.Count) groupe(s) indirect(s)..."
                    foreach ($g in @(Get-GroupsBatch $need 'objectSid')) { $gl.Add($g); $Sync.Loaded++ }
                    $groups = $gl.ToArray(); $mode = 'token'
                } catch {
                    $groups = $null
                    if ($Sync.Log) { $Sync.Log.Enqueue(@('WARN', "tokenGroups indisponible pour $($usr.Name) ($($_.Exception.Message)) : repli sur la requête imbriquée (plus lente).")) }
                }
            }
        }
        if ($null -eq $groups) {
            $Sync.Text = "Groupes de $($usr.Name) : calcul des groupes imbriqués..."
            $groups = @(Get-ADGroup -LDAPFilter "(member:1.2.840.113556.1.4.1941:=$esc)" -Properties description, adminCount -Server $Server -ResultPageSize 1000); $mode = 'chain'
        }
        $items = New-Object 'System.Collections.Generic.List[object]'
        $seen = @{}
        foreach ($g in $groups) {
            $seen["$($g.DistinguishedName)"] = $true
            $items.Add((New-GroupItem2 $g $(if ($direct.ContainsKey("$($g.DistinguishedName)")) { 'Directe' } else { 'Indirecte' })))
        }
        if ($DomainSid -and $u.primaryGroupID) {
            try {
                $pg = Get-ADGroup -Identity "$DomainSid-$($u.primaryGroupID)" -Properties description, adminCount -Server $Server
                if (-not $seen.ContainsKey("$($pg.DistinguishedName)")) { $items.Add((New-GroupItem2 $pg 'Principal')) }
            } catch { }
        }
        $ll = ''
        if ($u.lastLogonTimestamp) { try { $ll = [DateTime]::FromFileTime([int64]$u.lastLogonTimestamp).ToString('yyyy-MM-dd HH:mm') } catch { } }
        $info = [ordered]@{
            'Nom' = "$($u.Name)"; 'Login' = "$($u.SamAccountName)"; 'UPN' = "$($u.UserPrincipalName)"; 'E-mail' = "$($u.mail)"; 'Département' = "$($u.department)"
            'Titre' = "$($u.title)"; 'Manager' = "$($u.manager)"; 'Compte actif' = $(if ($u.Enabled) { 'Oui' } else { 'Non' }); 'Verrouillé' = $(if ($u.LockedOut) { 'Oui' } else { 'Non' })
            'Dernière connexion' = $ll; 'Mot de passe modifié' = "$($u.passwordLastSet)"; 'Mot de passe n''expire jamais' = $(if ($u.PasswordNeverExpires) { 'Oui' } else { 'Non' })
            'Créé le' = "$($u.whenCreated)"; 'Groupes indirects' = $(switch ($mode) { 'direct' { 'non calculés (lecture directe)' } 'token' { 'tokenGroups (groupes de sécurité)' } default { 'requête imbriquée complète (sécurité + distribution)' } }); 'DN' = "$($u.DistinguishedName)"
        }
        $out.Add(@{ UserDn = $usr.Dn; UserName = $usr.Name; Sam = $usr.Sam; Info = $info; Groups = $items.ToArray() })
        $Sync.Done++
    }
    $out.ToArray()
}
 
# Résolution EXACTE (sAMAccountName, UPN, e-mail, cn, displayName, DN) : jamais de « premier résultat » silencieux
$script:WkResolve = {
    param($Sync, $Server, $Lines)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    $Sync.Total = @($Lines).Count
    $out = New-Object 'System.Collections.Generic.List[object]'
    foreach ($line in $Lines) {
        if ($Sync.Cancel) { break }
        $e = [regex]::Replace("$line", '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value })
        $flt = "(&(objectCategory=person)(objectClass=user)(|(sAMAccountName=$e)(userPrincipalName=$e)(mail=$e)(cn=$e)(displayName=$e)(distinguishedName=$e)))"
        $found = @(Get-ADUser -LDAPFilter $flt -Properties displayName, mail, department, title -Server $Server -ResultSetSize 6)
        $items = @($found | ForEach-Object {
            New-Object AdUserItem -Property @{ Name = $(if ($_.displayName) { "$($_.displayName)" } else { "$($_.Name)" }); Sam = "$($_.SamAccountName)"; Email = "$($_.mail)"
                Department = "$($_.department)"; Title = "$($_.title)"; Dn = "$($_.DistinguishedName)"; Enabled = [bool]$_.Enabled; ObjectType = 'Utilisateur' } })
        $status = if ($items.Count -eq 0) { 'Introuvable' } elseif ($items.Count -gt 1) { 'Ambigu' } else { 'Résolu' }
        $out.Add(@{ Input = "$line"; Status = $status; Items = $items })
        $Sync.Done++
    }
    $out.ToArray()
}
 
# Appartenances actuelles (pré-contrôle « déjà membre » par comparaison de DN, indépendant de la langue)
$script:WkMemberOf = {
    param($Sync, $Server, $Dns)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    $Sync.Total = @($Dns).Count
    $map = @{}
    $list = @($Dns | Where-Object { $_ })
    $Sync.Text = 'Lecture des appartenances...'
    for ($i = 0; $i -lt $list.Count; $i += 40) {          # paquets de 40 DN : une requête par paquet au lieu d'une par utilisateur
        if ($Sync.Cancel) { break }
        $last = [Math]::Min($i + 39, $list.Count - 1)
        $f = '(|' + ((@($list[$i..$last]) | ForEach-Object { '(distinguishedName=' + [regex]::Replace($_, '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value }) + ')' }) -join '') + ')'
        foreach ($u in @(Get-ADObject -LDAPFilter $f -Properties memberOf, primaryGroupID -Server $Server)) {
            $map["$($u.DistinguishedName)"] = @{ MemberOf = @($u.memberOf | ForEach-Object { "$_" }); PrimaryGroupId = $(if ($u.primaryGroupID) { [int]$u.primaryGroupID } else { 0 }) }
        }
        $Sync.Done = [Math]::Min($i + 40, $list.Count)
    }
    foreach ($dn in $list) {      # DN non retrouvé par le paquet : lecture individuelle (lève l'erreur réelle si l'objet n'existe pas)
        if ($Sync.Cancel) { break }
        if (-not $map.ContainsKey($dn)) {
            $u = Get-ADObject -Identity $dn -Properties memberOf, primaryGroupID -Server $Server
            $map[$dn] = @{ MemberOf = @($u.memberOf | ForEach-Object { "$_" }); PrimaryGroupId = $(if ($u.primaryGroupID) { [int]$u.primaryGroupID } else { 0 }) }
        }
    }
    $map
}
 
# Exécution d'un plan : un appel par groupe et par lot ; en cas d'échec, isolement membre par membre avec vérification de l'état dans l'AD
$script:WkExecPlan = {
    param($Sync, $Server, $Ops, $Sim, $Batch, $AuditPath, $PlanId, $User, $HostName)
    $ErrorActionPreference = 'Stop'
    # Écrit un message dans le journal de la tâche d'exécution (file lue par l'interface).
    function WLog($l, $m) { $Sync.Log.Enqueue(@($l, $m)) }
    # Ajoute une ligne au journal d'audit JSON depuis la tâche d'exécution d'un plan (échec ignoré).
    function WAudit($op, $target, $res, $detail) {
        try {
            $o = [ordered]@{ ts = (Get-Date).ToString('o'); user = $User; host = $HostName; dc = $Server; op = $op; target = $target; result = $res; detail = $detail; planId = $PlanId; sim = [bool]$Sim }
            Add-Content -LiteralPath $AuditPath -Value ($o | ConvertTo-Json -Compress) -Encoding UTF8
        } catch { }
    }
    if (-not $Sim) { Import-Module ActiveDirectory }
    $total = 0; foreach ($o in $Ops) { $total += @($o.Members).Count }
    $Sync.Total = $total
    $results = New-Object 'System.Collections.Generic.List[object]'
    for ($k = 0; $k -lt @($Ops).Count; $k++) {
        $op = $Ops[$k]
        if ($Sync.Cancel) { WLog 'WARN' 'Annulation demandée : arrêt avant le groupe suivant.'; break }
        $verb = if ($op.Type -eq 'AddMember') { 'ajout' } else { 'retrait' }
        $members = @($op.Members)
        $done = New-Object 'System.Collections.Generic.List[string]'
        $failed = New-Object 'System.Collections.Generic.List[string]'
        for ($i = 0; $i -lt $members.Count; $i += $Batch) {
            if ($Sync.Cancel) { break }
            $last = [Math]::Min($i + $Batch, $members.Count) - 1
            $chunk = @($members[$i..$last])
            $dns = @($chunk | ForEach-Object { $_.Dn })
            $Sync.Text = "$($op.GroupName) : $verb $($i + 1)-$($last + 1)/$($members.Count)"
            if ($Sim) {
                foreach ($d in $dns) { $done.Add($d) }
                WLog 'INFO' "[SIMULATION] $verb de $($dns.Count) membre(s) : $($op.GroupName)"
            } else {
                try {
                    if ($op.Type -eq 'AddMember') { Add-ADGroupMember -Identity $op.GroupDn -Members $dns -Server $Server -ErrorAction Stop }
                    else { Remove-ADGroupMember -Identity $op.GroupDn -Members $dns -Server $Server -Confirm:$false -ErrorAction Stop }
                    foreach ($d in $dns) { $done.Add($d) }
                    WLog 'OK' "$verb de $($dns.Count) membre(s) : $($op.GroupName)"
                } catch {
                    WLog 'WARN' "Lot refusé pour $($op.GroupName) ($($_.Exception.Message)) : isolement membre par membre."
                    foreach ($m in $chunk) {
                        try {
                            if ($op.Type -eq 'AddMember') { Add-ADGroupMember -Identity $op.GroupDn -Members $m.Dn -Server $Server -ErrorAction Stop }
                            else { Remove-ADGroupMember -Identity $op.GroupDn -Members $m.Dn -Server $Server -Confirm:$false -ErrorAction Stop }
                            $done.Add($m.Dn)
                        } catch {
                            $in = $null
                            try { $in = [bool](@((Get-ADObject -Identity $m.Dn -Properties memberOf -Server $Server).memberOf) -contains $op.GroupDn) } catch { }
                            if (($op.Type -eq 'AddMember' -and $in -eq $true) -or ($op.Type -eq 'RemoveMember' -and $in -eq $false)) {
                                WLog 'WARN' "$($m.Name) : déjà dans l'état voulu pour $($op.GroupName)."
                            } else {
                                $failed.Add($m.Dn); WLog 'ERR' "$($m.Name) -> $($op.GroupName) : $($_.Exception.Message)"
                            }
                        }
                    }
                }
            }
            $Sync.Done = $Sync.Done + $chunk.Count
        }
        WAudit $op.Type $op.GroupName $(if ($failed.Count -gt 0) { 'PARTIEL' } elseif ($Sim) { 'SIMULATION' } else { 'OK' }) "$($done.Count) réussi(s), $($failed.Count) échec(s) sur $($members.Count)"
        $results.Add(@{ Index = $k; Done = $done.ToArray(); Failed = $failed.ToArray() })
    }
    $results.ToArray()
}
 
# Expansion des groupes présents dans une ACL NAS : membres effectifs (utilisateurs) de chaque groupe
$script:WkNasAccess = {
    param($Sync, $Server, $Sids)
    $ErrorActionPreference = 'Stop'
    Import-Module ActiveDirectory
    $Sync.Total = @($Sids).Count
    $map = @{}
    foreach ($sid in $Sids) {
        if ($Sync.Cancel) { break }
        $Sync.Text = "Expansion de $sid..."
        $entry = @{ Name = $sid; Type = 'Inconnu'; Users = @() }
        $g = $null
        try { $g = Get-ADGroup -Identity $sid -Server $Server -ErrorAction Stop } catch { }
        if ($g) {
            $entry.Name = "$($g.Name)"; $entry.Type = 'Groupe'
            $esc = [regex]::Replace("$($g.DistinguishedName)", '[\\*()\x00]', { param($m) '\{0:x2}' -f [int][char]$m.Value })
            $entry.Users = @(Get-ADUser -LDAPFilter "(memberOf:1.2.840.113556.1.4.1941:=$esc)" -Properties displayName, mail -Server $Server -ResultSetSize 3000 |
                ForEach-Object { @{ Name = $(if ($_.displayName) { "$($_.displayName)" } else { "$($_.Name)" }); Sam = "$($_.SamAccountName)"; Email = "$($_.mail)"; Enabled = [bool]$_.Enabled } })
        } else {
            try {
                $u = Get-ADUser -Identity $sid -Properties displayName, mail -Server $Server -ErrorAction Stop
                $entry.Name = "$($u.SamAccountName)"; $entry.Type = 'Utilisateur'
                $entry.Users = @(@{ Name = $(if ($u.displayName) { "$($u.displayName)" } else { "$($u.Name)" }); Sam = "$($u.SamAccountName)"; Email = "$($u.mail)"; Enabled = [bool]$u.Enabled })
            } catch { }
        }
        $map[$sid] = $entry
        $Sync.Done++
    }
    $map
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
$script:ReportDir   = 'C:\Reports'                                   # dossier unique des exports
$script:ReportDirFallback = Join-Path $script:AppDir 'Rapports'       # repli si C:\Reports n'est pas accessible en écriture
$script:RXW = [Security.AccessControl.FileSystemRights]'ReadAndExecute, ListDirectory, CreateFiles, CreateDirectories, WriteData, AppendData, WriteAttributes, WriteExtendedAttributes'
 
# Nom NetBIOS du domaine (détecté, sinon celui de la configuration NAS).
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
 
# Comptes tolérés (Paramètres NAS) -> table SID -> libellé. Accepte DOMAINE\compte, compte seul ou SID.
function Get-TolerantSids {
    $map = @{}
    foreach ($a in @($script:Config.Nas.TolerantAccounts)) {
        $a = "$a".Trim()
        if (-not $a) { continue }
        if ($a -match '^S-1-\d+(-\d+)+$') { $map[$a] = $a; continue }
        $sid = Resolve-AccountSid $(if ($a -match '\\') { $a } else { "$(Get-NasDomainName)\$a" })
        if ($sid) { $map[$sid.Value] = $a } else { Write-Log "Compte toléré introuvable (ignoré) : $a" 'WARN' }
    }
    $map
}
 
# SID du groupe Admins du domaine : SID du domaine + RID 512, sinon résolution du compte par son nom.
function Get-DomainAdminsSid {
    if ($script:DomainSid) { return (New-Object Security.Principal.SecurityIdentifier("$($script:DomainSid)-512")) }
    $d = Get-NasDomainName
    $s = Resolve-AccountSid "$d\Domain Admins"
    if (-not $s) { $s = Resolve-AccountSid "$d\Admins du domaine" }
    $s
}
 
# Vrai si le nom de serveur désigne la machine locale (localhost, ., nom court ou nom complet).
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
 
# Construit une règle d'accès NTFS (SID + préréglage de droits) avec l'héritage et la propagation adaptés.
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
 
# Remplace la DACL du dossier : héritage coupé + règles explicites exactement égales au modèle (1 seule écriture)
function Set-NasAcl([string]$Path, $Rules, $KeepSids = @{}) {
    $acl = Get-Acl -LiteralPath $Path
    $acl.SetAccessRuleProtection($true, $false)
    foreach ($r in @($acl.GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))) {
        if ($r.AccessControlType -eq 'Allow' -and $KeepSids.ContainsKey($r.IdentityReference.Value)) { continue }   # compte toléré : droit conservé
        [void]$acl.RemoveAccessRuleSpecific($r)
    }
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
 
# Crée un dossier du NAS (sauf en simulation) ; retourne Path, Success, Exists et Error.
function New-NasFolder([string]$Path, [bool]$Sim) {
    try {
        if ([IO.Directory]::Exists($Path)) { return [pscustomobject]@{ Path = $Path; Success = $true; Exists = $true; Error = '' } }
        if (-not $Sim) { [void][IO.Directory]::CreateDirectory($Path) }
        [pscustomobject]@{ Path = $Path; Success = $true; Exists = $false; Error = '' }
    } catch { [pscustomobject]@{ Path = $Path; Success = $false; Exists = $false; Error = $_.Exception.Message } }
}
 
# Table {nom normalisé -> nom réel} des sous-dossiers d'un dossier (mise en cache) : base de la résolution tolérante
# de Resolve-NasPath.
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
 
# Résolution tolérante d'un chemin relatif : accents, casse, espaces / underscores / tirets ignorés (ex : "Système Qualité" = "Systeme_Qualite").
# Retourne le chemin RÉEL s'il existe ; sinon le chemin réel du dernier parent trouvé + noms standard (pas de doublon à la création).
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
 
# Ferme les sessions CIM ouvertes vers les serveurs NAS.
function Close-NasCim {
    foreach ($s in @($script:CimSessions.Values)) { Remove-CimSession -CimSession $s -ErrorAction SilentlyContinue }
    $script:CimSessions = @{}
}
 
# Nom lisible d'un SID connu (traduit par Windows), ou le libellé de secours.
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
 
# Liste les dossiers racine DOM<n>-<site> déjà présents sur un serveur NAS (test SMB 445 d'abord) ; liste fictive en
# mode démo.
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
    $snap = New-Object 'System.Collections.Generic.List[object]'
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
        $keep = Get-TolerantSids
        if ($keep.Count -gt 0) { Write-Log "Comptes tolérés conservés : $(($keep.Values | Sort-Object) -join ', ')" 'INFO' }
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
                    if (-not $sim) {
                        try { $snap.Add(@{ Path = $p; Sddl = (Get-Acl -LiteralPath $p).GetSecurityDescriptorSddlForm('Access') }) } catch { Write-Log "Instantané ACL impossible sur $p : $($_.Exception.Message)" 'WARN' }
                        Set-NasAcl $p $br.Rules $keep
                    }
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
            $f = Join-Path (Get-ReportDir) ('Rapport_NAS_{0}_{1:yyyyMMdd_HHmmss}{2}.csv' -f $T.Root, (Get-Date), $(if ($sim) { '_SIMULATION' } else { '' }))
            $res | Export-Csv -LiteralPath $f -NoTypeInformation -Delimiter ';' -Encoding UTF8
            Write-Log "Rapport CSV : $f" 'INFO'
        } catch { Write-Log "Rapport CSV impossible : $($_.Exception.Message)" 'ERR' }
    }
    Complete-NasDeploy $Plan $snap.ToArray() $res.ToArray() $sim
    $res.ToArray()
}
 
#endregion
 
#region ===== Interface : XAML ==================================================================
# Charge une chaîne XAML et retourne l'objet WPF (fenêtre ou contrôle).
function New-XamlObject([string]$Xaml) {
    [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader ([xml]$Xaml)))
}
 
$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gestionnaire-AD" Width="1280" Height="880" MinWidth="1020" MinHeight="640"
        WindowStartupLocation="CenterScreen" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <BooleanToVisibilityConverter x:Key="B2V"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
    <Style TargetType="TabControl">
      <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0,1,0,0"/><Setter Property="BorderBrush" Value="#E5E5E5"/><Setter Property="Padding" Value="0"/>
    </Style>
    <Style TargetType="TabItem">
      <Setter Property="Padding" Value="14,8"/><Setter Property="Margin" Value="0,0,2,0"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#484644"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TabItem">
          <Border x:Name="tb" Background="Transparent" BorderBrush="Transparent" BorderThickness="0,0,0,3" CornerRadius="4,4,0,0" Padding="{TemplateBinding Padding}">
            <ContentPresenter ContentSource="Header" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="tb" Property="Background" Value="#EAEAEA"/></Trigger>
            <Trigger Property="IsSelected" Value="True">
              <Setter TargetName="tb" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="tb" Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#0067C0"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="DataGrid">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#E5E5E5"/><Setter Property="GridLinesVisibility" Value="Horizontal"/>
      <Setter Property="HorizontalGridLinesBrush" Value="#EDEDED"/><Setter Property="VerticalGridLinesBrush" Value="#EDEDED"/><Setter Property="ColumnHeaderHeight" Value="36"/><Setter Property="RowHeight" Value="30"/>
    </Style>
    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background" Value="#F9F9F9"/><Setter Property="Foreground" Value="#323130"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="10,0"/><Setter Property="BorderBrush" Value="#E5E5E5"/><Setter Property="BorderThickness" Value="0,0,1,1"/>
    </Style>
    <Style TargetType="DataGridCell">
      <Setter Property="Padding" Value="8,4"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
    <Style TargetType="GridViewColumnHeader">
      <Setter Property="Background" Value="#F9F9F9"/><Setter Property="Foreground" Value="#323130"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="8,6"/><Setter Property="BorderBrush" Value="#E5E5E5"/><Setter Property="HorizontalContentAlignment" Value="Left"/>
    </Style>
    <Style x:Key="LevelIcon" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="Bold"/><Setter Property="Text" Value="•"/><Setter Property="Foreground" Value="#605E5C"/>
      <Style.Triggers>
        <DataTrigger Binding="{Binding Level}" Value="OK"><Setter Property="Text" Value="✔"/><Setter Property="Foreground" Value="#0F7B0F"/></DataTrigger>
        <DataTrigger Binding="{Binding Level}" Value="WARN"><Setter Property="Text" Value="⚠"/><Setter Property="Foreground" Value="#B45309"/></DataTrigger>
        <DataTrigger Binding="{Binding Level}" Value="ERR"><Setter Property="Text" Value="✖"/><Setter Property="Foreground" Value="#C42B1C"/></DataTrigger>
      </Style.Triggers>
    </Style>

    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#E5E5E5"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="16"/><Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="CardTitle" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="Bold"/><Setter Property="FontSize" Value="14"/>
      <Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="VerticalAlignment" Value="Center"/>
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
      <Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border x:Name="b" Background="White" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="5" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#E5F1FB"/></Trigger>
            <Trigger Property="IsChecked" Value="True">
              <Setter TargetName="b" Property="Background" Value="#0067C0"/><Setter TargetName="b" Property="BorderBrush" Value="#0067C0"/>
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
    <Border Grid.Row="0" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="0,0,0,1" Padding="20,12">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock x:Name="LblSim" Foreground="#9D5D00" FontWeight="Bold" FontSize="12" Margin="0,0,16,0"/>
          <Ellipse x:Name="DotStatus" Width="8" Height="8" Fill="#22C55E" Margin="0,0,8,0"/>
          <TextBlock x:Name="LblDc" Foreground="#323130" FontSize="12"/>
        </StackPanel>
        <Border DockPanel.Dock="Left" Width="40" Height="40" CornerRadius="8" Background="#0067C0">
          <TextBlock Text="🗄" FontSize="20" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
          <TextBlock Text="Gestionnaire-AD" FontSize="18" FontWeight="SemiBold" Foreground="#1B1B1B"/>
          <TextBlock Text="Attribution des groupes Active Directory · format g_site_profil" Foreground="#605E5C" FontSize="11"/>
        </StackPanel>
      </DockPanel>
    </Border>
 
        <Menu x:Name="MenuMain" Grid.Row="1" Background="#F9F9F9" Padding="8,2">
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
        <MenuItem x:Name="MnuAdSettings" Header="Paramètres AD (groupes protégés, lots)..."/>
        <MenuItem x:Name="MnuGlobalSim" Header="Simulation globale (aucune écriture)" IsCheckable="True"/>
        <Separator/>
        <MenuItem x:Name="MnuReloadGroups" Header="Recharger les groupes AD"/>
        <MenuItem x:Name="MnuTestAd" Header="Tester la connexion AD"/>
      </MenuItem>
      <MenuItem Header="_Affichage">
        <MenuItem x:Name="MnuClearLog" Header="Vider le journal affiché"/>
      </MenuItem>
      <MenuItem Header="_Aide">
        <MenuItem x:Name="MnuHelpTab" Header="Aide de l'onglet actif" InputGestureText="F1"/>
        <Separator/>
        <MenuItem Header="📘  Guide par onglet">
          <MenuItem x:Name="MnuHelpAcces" Header="Gestion NAS : Attribuer un accès"/>
          <MenuItem x:Name="MnuHelpDeploy" Header="Gestion NAS : Créer un NAS"/>
          <MenuItem x:Name="MnuHelpNasAcces" Header="Gestion NAS : Auditer les accès"/>
          <MenuItem x:Name="MnuHelpAudit" Header="Auditer un dossier"/>
          <MenuItem x:Name="MnuHelpUsers" Header="Gestion des utilisateurs"/>
          <MenuItem x:Name="MnuHelpGroups" Header="Gestion des groupes"/>
          <MenuItem x:Name="MnuHelpJournal" Header="Journal &amp; scripts"/>
        </MenuItem>
        <MenuItem Header="💡  Comprendre">
          <MenuItem x:Name="MnuHelpSearch" Header="Syntaxe de recherche et sélection"/>
          <MenuItem x:Name="MnuHelpSecurity" Header="Sécurité : plan, simulation, rollback"/>
          <MenuItem x:Name="MnuHelpFiles" Header="Où sont mes fichiers ?"/>
          <MenuItem x:Name="MnuAbout" Header="Modèle de droits NAS appliqué..."/>
        </MenuItem>
        <MenuItem Header="🧰  Dépannage">
          <MenuItem x:Name="MnuHelpTrouble" Header="Problèmes courants et solutions"/>
          <MenuItem x:Name="MnuPrereq" Header="Vérifier les prérequis..."/>
          <MenuItem x:Name="MnuDiag" Header="Copier les informations de diagnostic"/>
          <Separator/>
          <MenuItem x:Name="MnuOpenCfg" Header="Ouvrir config.json"/>
          <MenuItem x:Name="MnuOpenAudit" Header="Ouvrir le journal d'audit du jour"/>
        </MenuItem>
        <Separator/>
        <MenuItem x:Name="MnuAboutApp" Header="À propos de Gestionnaire-AD..."/>
      </MenuItem>
    </Menu>
    
    <Grid Grid.Row="2">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="360"/></Grid.ColumnDefinitions>
 
      <Grid Grid.Column="0">
      <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <TabControl x:Name="TabMain" Grid.Row="0" Background="Transparent" BorderThickness="0" Padding="0">
        <!-- ===== Gestion NAS : menu déroulant (Attribuer un accès / Créer un NAS / Auditer les accès) ===== -->
        <TabItem Header="🗄  Gestion NAS">
          <Grid>
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
            <Border Grid.Row="0" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="0,0,0,1" Padding="16,8">
              <DockPanel>
                <TextBlock Text="Action :" Foreground="#605E5C" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,10,0"/>
                <ComboBox x:Name="CmbNasView" Width="300" DockPanel.Dock="Left" VerticalAlignment="Center" ToolTip="Choisit l'action de Gestion NAS :&#10;• Attribuer un accès : attribuer les groupes d'un profil NAS aux utilisateurs&#10;• Créer un NAS : créer l'arborescence d'un NAS et appliquer les droits NTFS&#10;• Auditer les accès : analyser en lecture seule qui a accès à quoi sur le NAS cible">
                  <ComboBoxItem>👤  Attribuer un accès</ComboBoxItem>
                  <ComboBoxItem>🏗  Créer un NAS</ComboBoxItem>
                  <ComboBoxItem>🧭  Auditer les accès</ComboBoxItem>
                </ComboBox>
                <TextBlock x:Name="LblNasViewHint" Foreground="#605E5C" FontSize="12" VerticalAlignment="Center" Margin="16,0,0,0" TextTrimming="CharacterEllipsis"/>
              </DockPanel>
            </Border>
          <TabControl Grid.Row="1" x:Name="TabNas" Background="Transparent" BorderThickness="0" Padding="0" Margin="0">
            <TabItem Header="👤  Attribuer un accès" Visibility="Collapsed">
            <ScrollViewer VerticalScrollBarVisibility="Auto">
            <StackPanel Margin="16,16,16,4">
 
              <!-- 1. Utilisateurs -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel Margin="0,0,0,10">
                    <TextBlock x:Name="LblSelCount" DockPanel.Dock="Right" Text="0 sélectionné(s)" Foreground="#605E5C" VerticalAlignment="Center"/>
                    <StackPanel Orientation="Horizontal">
                      <Border Width="24" Height="24" CornerRadius="12" Background="#0067C0" Margin="0,0,8,0"><TextBlock Text="1" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                      <TextBlock Style="{StaticResource CardTitle}" Text="Recherche d'utilisateur (Get-ADUser)"/>
                    </StackPanel>
                  </DockPanel>
                  <Grid>
                    <TextBox x:Name="TxtSearch" Padding="30,8,8,8" Background="#F3F3F3" BorderBrush="#E5E5E5"/>
                    <TextBlock Text="🔍" Margin="9,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#605E5C"/>
                    <TextBlock Text="Nom, identifiant (sAMAccountName) ou service..." Margin="32,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                      <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                        <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtSearch}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                    </TextBlock>
                  </Grid>
                  <Border BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="6" Margin="0,10,0,0">
                    <ScrollViewer Height="220" VerticalScrollBarVisibility="Auto">
                      <ItemsControl x:Name="LstUsers">
                        <ItemsControl.ItemTemplate><DataTemplate>
                          <Border BorderBrush="#EDEDED" BorderThickness="0,0,0,1">
                            <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Margin="10,7" HorizontalContentAlignment="Stretch" VerticalContentAlignment="Center">
                              <DockPanel LastChildFill="False">
                                <Border DockPanel.Dock="Right" Background="#DCEBF9" CornerRadius="3" Padding="8,2"><TextBlock Text="{Binding Dept}" Foreground="#005A9E" FontSize="11"/></Border>
                                <TextBlock DockPanel.Dock="Left" Text="{Binding Name}" FontWeight="SemiBold" Margin="6,0,10,0"/>
                                <TextBlock DockPanel.Dock="Left" Text="{Binding Sam}" FontFamily="Consolas" Foreground="#605E5C"/>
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
                      <TextBlock x:Name="LblSiteCount" DockPanel.Dock="Right" Foreground="#605E5C" VerticalAlignment="Center"/>
                      <StackPanel Orientation="Horizontal">
                        <Border Width="24" Height="24" CornerRadius="12" Background="#0067C0" Margin="0,0,8,0"><TextBlock Text="2" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                        <TextBlock Style="{StaticResource CardTitle}" Text="Sélection du site"/>
                      </StackPanel>
                    </DockPanel>
                    <Button x:Name="BtnManageSites" Style="{StaticResource Btn}" Background="#E5E5E5" Foreground="#1B1B1B" HorizontalAlignment="Right" Padding="12,6" Content="⚙ Gérer les sites" ToolTip="Gérer la liste des sites (villes).&#10;Elle sert à construire les noms de groupes g_site_profil."/>
                    <Grid Margin="0,10,0,0">
                      <TextBox x:Name="TxtSiteSearch" Padding="30,8,8,8" Background="#F3F3F3" BorderBrush="#E5E5E5"/>
                      <TextBlock Text="🔍" Margin="9,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#605E5C"/>
                      <TextBlock Text="Rechercher un site..." Margin="32,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtSiteSearch}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                    </Grid>
                    <Border BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="6" Margin="0,10,0,10" Padding="4">
                      <ScrollViewer MaxHeight="170" VerticalScrollBarVisibility="Auto"><WrapPanel x:Name="WrapSites"/></ScrollViewer>
                    </Border>
                    <DockPanel>
                      <Button x:Name="BtnAddSite" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#0067C0" Margin="8,0,0,0" Content="＋ Ajouter" ToolTip="Ajoute le site saisi à gauche à la liste des villes."/>
                      <Grid>
                        <TextBox x:Name="TxtNewSite" Padding="8,8" Background="#F3F3F3" BorderBrush="#E5E5E5"/>
                        <TextBlock Text="Ajouter un site (ex : TOULOUSE)..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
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
                      <Button x:Name="BtnSettings" DockPanel.Dock="Right" Background="Transparent" BorderThickness="0" Foreground="#0067C0" FontWeight="SemiBold" Cursor="Hand" Content="⚙ Paramétrer" ToolTip="Paramétrer les profils (Directeur, Commercial...) :&#10;libellé et suffixe utilisés pour nommer les groupes g_site_profil."/>
                      <StackPanel Orientation="Horizontal">
                        <Border Width="24" Height="24" CornerRadius="12" Background="#0067C0" Margin="0,0,8,0"><TextBlock Text="3" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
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
                      <Button x:Name="BtnRefreshGroups" Style="{StaticResource Btn}" Background="#605E5C" Margin="0,0,8,0" Content="↻ Actualiser" ToolTip="Recharge les groupes depuis l'AD.&#10;Utile après une création ou une modification faite en dehors de l'outil."/>
                      <Button x:Name="BtnAssign" Style="{StaticResource Btn}" Background="#0067C0" Content="➕ Attribuer" IsEnabled="False" ToolTip="Ajoute les utilisateurs cochés aux groupes du profil sélectionné pour la ville choisie.&#10;Une confirmation détaille les opérations avant exécution."/>
                    </StackPanel>
                    <StackPanel Orientation="Horizontal">
                      <Border Width="24" Height="24" CornerRadius="12" Background="#0067C0" Margin="0,0,8,0"><TextBlock Text="4" Foreground="White" FontWeight="Bold" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                      <TextBlock Style="{StaticResource CardTitle}" Text="Groupes AD à attribuer (vérifiés)"/>
                    </StackPanel>
                  </DockPanel>
                  <TextBlock x:Name="LblGroupsHint" Foreground="#605E5C" Margin="0,0,0,8" TextWrapping="Wrap"/>
                  <ItemsControl x:Name="ItemsGroups" Margin="0,0,0,8">
                    <ItemsControl.ItemTemplate><DataTemplate>
                      <Border Background="#F9F9F9" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="6" Padding="10,7" Margin="0,0,0,6">
                        <Grid>
                          <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="Auto"/><ColumnDefinition Width="26"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/>
                          </Grid.ColumnDefinitions>
                          <CheckBox Grid.Column="0" IsChecked="{Binding Include, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" IsEnabled="{Binding Usable}" VerticalAlignment="Center" Margin="0,0,8,0"/>
                          <TextBlock Grid.Column="1" FontWeight="Bold" FontSize="14" VerticalAlignment="Center" HorizontalAlignment="Center">
                            <TextBlock.Style>
                              <Style TargetType="TextBlock">
                                <Setter Property="Text" Value="✖"/><Setter Property="Foreground" Value="#C42B1C"/>
                                <Style.Triggers>
                                  <DataTrigger Binding="{Binding State}" Value="OK"><Setter Property="Text" Value="✔"/><Setter Property="Foreground" Value="#0F7B0F"/></DataTrigger>
                                  <DataTrigger Binding="{Binding State}" Value="FIXED"><Setter Property="Text" Value="↪"/><Setter Property="Foreground" Value="#B45309"/></DataTrigger>
                                </Style.Triggers>
                              </Style>
                            </TextBlock.Style>
                          </TextBlock>
                          <StackPanel Grid.Column="2" VerticalAlignment="Center" Margin="4,0,8,0">
                            <TextBlock Text="{Binding Display}" FontFamily="Consolas" FontWeight="SemiBold" Foreground="#1B1B1B"/>
                            <TextBlock Text="{Binding Detail}" Foreground="#605E5C" FontSize="11" TextWrapping="Wrap"/>
                          </StackPanel>
                          <Grid Grid.Column="3" Width="300" VerticalAlignment="Center" Visibility="{Binding ShowCombo, Converter={StaticResource B2V}}">
                            <ComboBox x:Name="CmbSug" ItemsSource="{Binding Suggestions}" SelectedItem="{Binding Chosen, Mode=TwoWay}" DisplayMemberPath="Label"/>
                            <TextBlock Text="Suggestions proches..." Margin="8,0,28,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                              <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                                <Style.Triggers><DataTrigger Binding="{Binding SelectedItem, ElementName=CmbSug}" Value="{x:Null}"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                            </TextBlock>
                          </Grid>
                        </Grid>
                      </Border>
                    </DataTemplate></ItemsControl.ItemTemplate>
                  </ItemsControl>
                  <Grid>
                    <TextBox x:Name="TxtScript" IsReadOnly="True" Background="#1F1F1F" Foreground="#E5E5E5" FontFamily="Consolas" FontSize="12"
                             Padding="12,10,44,10" BorderThickness="0" TextWrapping="NoWrap" MaxHeight="200"
                             VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
                    <Button x:Name="BtnCopy" Style="{StaticResource Btn}" Background="#0067C0" Padding="8,4" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,8,8,0" Content="⧉" ToolTip="Copie dans le presse-papiers le script PowerShell&#10;équivalent aux opérations affichées."/>
                  </Grid>
                </StackPanel>
              </Border>
 
              <!-- Appartenances actuelles -->
              <Border Style="{StaticResource Card}">
                <StackPanel>
                  <DockPanel Margin="0,0,0,10">
                    <Button x:Name="BtnRemove" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#C42B1C" Content="Retirer (0)" IsEnabled="False" ToolTip="Retire les appartenances cochées dans « Appartenances actuelles ».&#10;Le nombre entre parenthèses = lignes cochées. Confirmation avant exécution."/>
                    <TextBlock Style="{StaticResource CardTitle}" Text="Appartenances actuelles"/>
                  </DockPanel>
                  <TextBlock x:Name="LblMembersHint" Foreground="#605E5C" Margin="0,0,0,6" Text="Sélectionnez un utilisateur pour voir ses groupes NAS."/>
                  <DataGrid x:Name="GridMembers" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                            GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EDEDED" BorderThickness="0" Background="White" RowBackground="White" MaxHeight="260">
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

            <TabItem Header="🏗  Créer un NAS" Visibility="Collapsed">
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
                          <TextBlock Text="Serveur" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                          <ComboBox x:Name="CmbServer" IsEditable="True" Width="240"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,14,10">
                          <TextBlock Text="Lecteur" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                          <ComboBox x:Name="CmbDrive" Width="70"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,14,10">
                          <TextBlock Text="Ville / site AD (nom des groupes)" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                          <ComboBox x:Name="CmbVille" IsEditable="True" Width="230"/>
                        </StackPanel>
                        <StackPanel x:Name="PnlNewName" Orientation="Horizontal">
                          <StackPanel Margin="0,0,14,10">
                            <TextBlock Text="N° du NAS" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                            <StackPanel Orientation="Horizontal">
                              <Slider x:Name="SldNum" Minimum="1" Maximum="500" Value="1" TickFrequency="1" IsSnapToTickEnabled="True" Width="170" VerticalAlignment="Center"/>
                              <TextBox x:Name="TxtNum" Width="50" Margin="8,0,0,0" Padding="4,4" HorizontalContentAlignment="Center"
                                       Text="{Binding Value, ElementName=SldNum, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged, StringFormat=0}"/>
                            </StackPanel>
                          </StackPanel>
                          <StackPanel Margin="0,0,14,10">
                            <TextBlock Text="Code site (ex : ECOUF)" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                            <TextBox x:Name="TxtSiteCode" Width="130" Padding="6,5" CharacterCasing="Upper"/>
                          </StackPanel>
                        </StackPanel>
                      </WrapPanel>
                      <StackPanel x:Name="PnlExisting" Orientation="Horizontal" Visibility="Collapsed" Margin="0,0,0,10">
                        <StackPanel Margin="0,0,10,0">
                          <TextBlock Text="Dossier racine du NAS existant" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                          <ComboBox x:Name="CmbExisting" IsEditable="True" Width="320"/>
                        </StackPanel>
                        <Button x:Name="BtnScanRoots" Style="{StaticResource Btn}" Background="#605E5C" Content="↻ Détecter" VerticalAlignment="Bottom" Padding="12,6" ToolTip="Détecte sur le serveur et le lecteur choisis les NAS existants&#10;(dossiers DOMxxx-SITE) pour les proposer dans la liste."/>
                      </StackPanel>
                      <Border Background="#1F1F1F" CornerRadius="6" Padding="12,10">
                        <StackPanel>
                          <TextBlock x:Name="LblNasTarget" FontFamily="Consolas" FontSize="16" FontWeight="Bold" Foreground="#4ADE80"/>
                          <TextBlock x:Name="LblNasTarget2" FontFamily="Consolas" FontSize="11" Foreground="#8A8886" Margin="0,4,0,0" TextWrapping="Wrap"/>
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
                      <TextBlock x:Name="LblNasGroupsHint" Foreground="#605E5C" Margin="0,0,0,8" TextWrapping="Wrap"/>
                      <ItemsControl x:Name="ItemsNasGroups"/>
                    </StackPanel>
                  </Border>

                  <!-- Pré-contrôle / déploiement -->
                  <Border Style="{StaticResource Card}">
                    <StackPanel>
                      <DockPanel Margin="0,0,0,10">
                        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                          <Button x:Name="BtnPrecheck" Style="{StaticResource Btn}" Background="#605E5C" Margin="0,0,8,0" Content="✔ Pré-contrôle" IsEnabled="False" ToolTip="Contrôles préalables SANS aucune modification :&#10;session administrateur, accès au serveur (SMB 445), dossier cible, groupes AD attendus."/>
                          <Button x:Name="BtnDeploy" Style="{StaticResource Btn}" Background="#0067C0" Content="▶ Déployer" IsEnabled="False" ToolTip="Crée l'arborescence du NAS et applique le modèle de droits.&#10;Un plan détaillé (script aller/retour, sauvegarde des ACL) s'affiche pour validation ;&#10;vous pouvez simuler avant d'exécuter."/>
                        </StackPanel>
                        <TextBlock Style="{StaticResource CardTitle}" Text="Pré-contrôle et déploiement"/>
                      </DockPanel>
                      <TextBlock Text="Le pré-contrôle vérifie : élévation, accès au serveur et au lecteur, racine, arborescence, groupes et comptes, partage SMB existant." Foreground="#605E5C" FontSize="11" TextWrapping="Wrap" Margin="0,0,0,8"/>
                      <ItemsControl x:Name="ItemsChecks">
                        <ItemsControl.ItemTemplate><DataTemplate>
                          <DockPanel Margin="0,0,0,4">
                            <TextBlock DockPanel.Dock="Left" Style="{StaticResource LevelIcon}" Width="22"/>
                            <TextBlock DockPanel.Dock="Left" Text="{Binding Scope}" FontFamily="Consolas" FontWeight="SemiBold" Margin="0,0,10,0"/>
                            <TextBlock Text="{Binding Message}" TextWrapping="Wrap" Foreground="#323130"/>
                          </DockPanel>
                        </DataTemplate></ItemsControl.ItemTemplate>
                      </ItemsControl>
                    </StackPanel>
                  </Border>
                </StackPanel>
              </ScrollViewer>
            </TabItem>

            <TabItem Header="🧭  Auditer les accès" Visibility="Collapsed">
              <ScrollViewer VerticalScrollBarVisibility="Auto">
                <StackPanel Margin="16,16,16,4">
                  <Border Style="{StaticResource Card}">
                    <StackPanel>
                      <DockPanel Margin="0,0,0,10">
                        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                          <Button x:Name="BtnAccRun" Style="{StaticResource Btn}" Background="#0067C0" Margin="0,0,8,0" Content="🧭 Analyser" IsEnabled="False" ToolTip="Analyse en LECTURE SEULE les droits NTFS du NAS cible :&#10;qui a accès à quel dossier et avec quel niveau, y compris via les groupes.&#10;Ne modifie rien."/>
                          <Button x:Name="BtnAccExport" Style="{StaticResource Btn}" Background="#0F7B0F" Content="📊 Export XLSX" IsEnabled="False" ToolTip="Exporte le résultat de l'analyse d'accès en XLSX dans C:\Reports.&#10;Un message confirme l'emplacement du fichier."/>
                        </StackPanel>
                        <TextBlock Style="{StaticResource CardTitle}" Text="Qui a accès à quel dossier du NAS ?"/>
                      </DockPanel>
                      <TextBlock x:Name="LblAccTarget" Foreground="#323130" FontFamily="Consolas" TextWrapping="Wrap" Margin="0,0,0,6"/>
                      <TextBlock Text="Croise l'ACL réelle des dossiers du modèle (cible choisie dans l'action « Créer un NAS »), les groupes qui y figurent et leurs membres effectifs (groupes imbriqués inclus)." Foreground="#605E5C" FontSize="11" TextWrapping="Wrap"/>
                    </StackPanel>
                  </Border>
                  <Border Style="{StaticResource Card}">
                    <StackPanel>
                      <TextBlock x:Name="LblAccSummary" Foreground="#323130" FontWeight="SemiBold" Margin="0,0,0,8" Text="Aucune analyse exécutée."/>
                      <DataGrid x:Name="GridAccess" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                                GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EDEDED" BorderThickness="0" Background="White" RowBackground="White" MinHeight="260" MaxHeight="600">
                        <DataGrid.Columns>
                          <DataGridTextColumn Header="Dossier" Binding="{Binding Folder}" Width="150"/>
                          <DataGridTextColumn Header="Groupe / compte" Binding="{Binding Principal}" Width="170"/>
                          <DataGridTextColumn Header="Droits" Binding="{Binding Rights}" Width="150"/>
                          <DataGridTextColumn Header="S'applique à" Binding="{Binding Applies}" Width="140"/>
                          <DataGridTextColumn Header="Utilisateur" Binding="{Binding User}" Width="160"/>
                          <DataGridTextColumn Header="Login" Binding="{Binding Login}" Width="100"/>
                          <DataGridTextColumn Header="Actif" Binding="{Binding Active}" Width="50"/>
                          <DataGridTextColumn Header="E-mail" Binding="{Binding Email}" Width="*"/>
                        </DataGrid.Columns>
                      </DataGrid>
                    </StackPanel>
                  </Border>
                </StackPanel>
              </ScrollViewer>
            </TabItem>
          </TabControl>
          </Grid>
        </TabItem>

        <!-- ===== Auditer un dossier : audit NTFS d'un serveur de fichiers (chemin réseau saisi) ===== -->
        <TabItem Header="🔎  Auditer un dossier">
          <Grid Margin="16,16,16,8">
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
            <Border Grid.Row="0" Style="{StaticResource Card}">
              <StackPanel>
                <DockPanel Margin="0,0,0,10">
                  <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button x:Name="BtnNtfsRun" Style="{StaticResource Btn}" Background="#0067C0" Margin="0,0,8,0" Content="▶ Lancer l'audit" ToolTip="Lit les ACL NTFS du dossier racine et de ses sous-dossiers (jusqu'à la profondeur choisie),&#10;développe les groupes en utilisateurs et calcule les droits Allow / Deny / effectifs par utilisateur.&#10;Lecture seule : rien n'est modifié. Le bouton Annuler du bandeau d'avancement arrête l'audit."/>
                    <Button x:Name="BtnNtfsExport" Style="{StaticResource Btn}" Background="#0F7B0F" Margin="0,0,8,0" Content="📊 Export XLSX" IsEnabled="False" ToolTip="Exporte tous les résultats (feuilles Permissions, Synthèse, Erreurs) en XLSX dans C:\Reports.&#10;L'export contient l'intégralité des lignes, même si l'affichage est limité à 50 000."/>
                    <Button x:Name="BtnNtfsClear" Style="{StaticResource Btn}" Background="#605E5C" Content="🗑 Effacer" ToolTip="Efface les résultats affichés et les filtres.&#10;Les fichiers déjà exportés ne sont pas touchés."/>
                  </StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Audit NTFS d'un serveur de fichiers : qui a accès à quoi, utilisateur par utilisateur"/>
                </DockPanel>
                <TextBlock Text="Chemin réseau du dossier ou du partage à auditer :  \\serveur\partage[\dossier]  (ou chemin local, ex. D:\Partage)" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                <Grid Margin="0,0,0,10">
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                  <ComboBox x:Name="CmbNtfsRoot" Grid.Column="0" IsEditable="True" Padding="6,5" ToolTip="Saisissez ou collez le chemin réseau :  \\SRV-FICHIERS\Partage  ou  \\SRV-FICHIERS\Partage\Direction&#10;(un chemin local comme D:\Partage fonctionne aussi). La liste propose les 10 derniers chemins audités.&#10;Le serveur doit être joignable en SMB (TCP 445) et le compte qui lance l'outil doit pouvoir lire les ACL."/>
                  <Button x:Name="BtnNtfsBrowse" Grid.Column="1" Style="{StaticResource Btn}" Background="#605E5C" Margin="6,0,0,0" Content="📂 Parcourir…" ToolTip="Choisit le dossier racine dans une fenêtre de sélection."/>
                  <Button x:Name="BtnNtfsTest" Grid.Column="2" Style="{StaticResource Btn}" Background="#605E5C" Margin="6,0,0,0" Content="🔌 Tester l'accès" ToolTip="Vérifie sans rien modifier : serveur joignable (SMB 445), dossier lisible,&#10;ACL de la racine lisible, nombre de sous-dossiers directs."/>
                </Grid>
                <Grid>
                  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                  <StackPanel Grid.Column="0" Margin="0,0,10,0">
                    <TextBlock Text="Profondeur d'analyse" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                    <ComboBox x:Name="CmbNtfsDepth" ToolTip="N0 = le dossier racine seul ; N1 = + ses sous-dossiers directs ; etc.&#10;Plus la profondeur est grande, plus l'audit est long."><ComboBoxItem>N0 (racine seule)</ComboBoxItem><ComboBoxItem>N1 (+1 niveau)</ComboBoxItem><ComboBoxItem>N2 (+2 niveaux)</ComboBoxItem><ComboBoxItem>N3 (+3 niveaux)</ComboBoxItem><ComboBoxItem>N4 (+4 niveaux)</ComboBoxItem><ComboBoxItem>N5 (+5 niveaux)</ComboBoxItem><ComboBoxItem>N6 (+6 niveaux)</ComboBoxItem><ComboBoxItem>N7 (+7 niveaux)</ComboBoxItem><ComboBoxItem>N8 (+8 niveaux)</ComboBoxItem><ComboBoxItem>N9 (+9 niveaux)</ComboBoxItem><ComboBoxItem>N10 (+10 niveaux)</ComboBoxItem></ComboBox>
                  </StackPanel>
                  <StackPanel Grid.Column="1" Margin="0,0,10,0">
                    <TextBlock Text="Comptes à conserver" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                    <ComboBox x:Name="CmbNtfsScope" ToolTip="Ordinaires : exclut les comptes à privilèges (adminCount=1) et les comptes adm / svc / sa / gmsa.&#10;Ordinaires + techniques : exclut seulement les comptes d'administration.&#10;Tous : aucun filtrage des comptes."><ComboBoxItem>Utilisateurs ordinaires</ComboBoxItem><ComboBoxItem>Ordinaires + techniques</ComboBoxItem><ComboBoxItem>Tous les comptes</ComboBoxItem></ComboBox>
                  </StackPanel>
                  <StackPanel Grid.Column="2" Margin="0,0,10,0">
                    <TextBlock Text="Serveur AD / GC (optionnel)" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/>
                    <TextBox x:Name="TxtNtfsServer" Padding="6,5" ToolTip="Vide = contrôleur de domaine de l'application.&#10;Pour une forêt multi-domaines, saisir un catalogue global (ex. SRV-DC1.aegide.local:3268)."/>
                  </StackPanel>
                  <StackPanel Grid.Column="3" VerticalAlignment="Bottom">
                    <CheckBox x:Name="ChkNtfsInherit" Content="Inclure les droits hérités" IsChecked="True" Margin="0,0,0,4" ToolTip="Décoché : seules les autorisations posées explicitement sur chaque dossier sont lues."/>
                    <CheckBox x:Name="ChkNtfsSkipBuiltin" Content="Ignorer les comptes système (BUILTIN)" IsChecked="True" ToolTip="Ignore SYSTEM, Administrateurs locaux, Tout le monde, Utilisateurs authentifiés, etc."/>
                  </StackPanel>
                </Grid>
              </StackPanel>
            </Border>
            <Border Grid.Row="1" Style="{StaticResource Card}">
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0" Margin="0,0,8,0"><TextBlock Text="Filtrer : dossier" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/><TextBox x:Name="FilterNtfsFolder" Padding="6,4" ToolTip="Garde les lignes dont le chemin du dossier contient ce texte."/></StackPanel>
                <StackPanel Grid.Column="1" Margin="0,0,8,0"><TextBlock Text="Filtrer : groupe (accès via)" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/><TextBox x:Name="FilterNtfsGroup" Padding="6,4" ToolTip="Garde les lignes dont l'accès passe par un groupe contenant ce texte."/></StackPanel>
                <StackPanel Grid.Column="2" Margin="0,0,8,0"><TextBlock Text="Filtrer : utilisateur" Foreground="#605E5C" FontSize="11" Margin="0,0,0,3"/><TextBox x:Name="FilterNtfsUser" Padding="6,4" ToolTip="Garde les lignes dont le nom complet ou le login contient ce texte."/></StackPanel>
                <Button x:Name="BtnNtfsResetFilters" Grid.Column="3" Style="{StaticResource Btn}" Background="#605E5C" VerticalAlignment="Bottom" Content="Réinitialiser" ToolTip="Vide les trois filtres et réaffiche toutes les lignes."/>
              </Grid>
            </Border>
            <Border Grid.Row="2" Style="{StaticResource Card}">
              <DockPanel>
                <TextBlock x:Name="LblNtfsStats" DockPanel.Dock="Top" Foreground="#323130" FontWeight="SemiBold" Margin="0,0,0,8" Text="Aucun audit exécuté."/>
                <DataGrid x:Name="DgNtfs" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                          GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EDEDED" BorderThickness="0" Background="White" RowBackground="White" AlternatingRowBackground="#F9F9F9" MinHeight="200">
                  <DataGrid.Columns>
                    <DataGridTextColumn Header="Dossier" Binding="{Binding Dossier}" Width="2.3*"/>
                    <DataGridTextColumn Header="Nom complet" Binding="{Binding NomComplet}" Width="1.5*"/>
                    <DataGridTextColumn Header="Accès via" Binding="{Binding AccesVia}" Width="1.5*"/>
                    <DataGridTextColumn Header="Lecture" Binding="{Binding Lecture}" Width="70"/>
                    <DataGridTextColumn Header="Écriture" Binding="{Binding Ecriture}" Width="75"/>
                    <DataGridTextColumn Header="Modification" Binding="{Binding Modification}" Width="95"/>
                    <DataGridTextColumn Header="Suppression" Binding="{Binding Suppression}" Width="95"/>
                    <DataGridTextColumn Header="Contrôle total" Binding="{Binding ControleTotal}" Width="100"/>
                    <DataGridTextColumn Header="Deny" Binding="{Binding DenyDetecte}" Width="55"/>
                    <DataGridTextColumn Header="Deny via" Binding="{Binding DenyVia}" Width="1.2*"/>
                    <DataGridTextColumn Header="Accès effectif" Binding="{Binding AccesEffectif}" Width="1.4*"/>
                  </DataGrid.Columns>
                </DataGrid>
              </DockPanel>
            </Border>
          </Grid>
        </TabItem>

        <!-- ===== Gestion des utilisateurs ===== -->
        <TabItem Header="👥  Gestion des utilisateurs">
          <Grid Margin="16,12,16,8">
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>

            <Border Grid.Row="0" Style="{StaticResource Card}" Padding="12" Margin="0,0,0,10">
              <StackPanel>
                <DockPanel Margin="0,0,0,8">
                  <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button x:Name="BtnAdLoadAll" Style="{StaticResource Btn}" Background="#605E5C" Margin="0,0,8,0" Padding="12,6" Content="📥 Charger tous" ToolTip="Charge TOUS les utilisateurs du domaine (confirmation demandée,&#10;peut être long sur un grand annuaire).&#10;Les utilisateurs déjà cochés sont conservés."/>
                    <Button x:Name="BtnAdSearch" Style="{StaticResource Btn}" Background="#0067C0" Padding="12,6" Content="🔎 Rechercher" ToolTip="Lance la recherche avec les critères saisis.&#10;Plusieurs valeurs par champ : séparez par ;  (ex. Dupont; Martin).&#10;Un utilisateur qui correspond à l'un des critères est affiché.&#10;Les utilisateurs déjà cochés sont conservés d'une recherche à l'autre."/>
                  </StackPanel>
                  <TextBlock Style="{StaticResource CardTitle}" Text="Recherche multi-critères (séparez les valeurs par « ; »)"/>
                </DockPanel>
                <UniformGrid Columns="4">
                  <StackPanel Margin="0,0,8,0"><TextBlock Text="Nom / prénom" Foreground="#605E5C" FontSize="11"/><TextBox x:Name="TxtAdNames" Padding="6,5" ToolTip="Plusieurs personnes : séparez par ;  (ex. Dupont; Martin; Durand).&#10;Les utilisateurs déjà COCHÉS sont conservés d'une recherche à l'autre : enchaînez les recherches et cochez.&#10;Pour repartir de zéro : ✗ Aucun, puis une nouvelle recherche."/></StackPanel>
                  <StackPanel Margin="0,0,8,0"><TextBlock Text="E-mail" Foreground="#605E5C" FontSize="11"/><TextBox x:Name="TxtAdEmails" Padding="6,5"/></StackPanel>
                  <StackPanel Margin="0,0,8,0"><TextBlock Text="Département" Foreground="#605E5C" FontSize="11"/><TextBox x:Name="TxtAdDepts" Padding="6,5"/></StackPanel>
                  <StackPanel><TextBlock Text="Login (SAM)" Foreground="#605E5C" FontSize="11"/><TextBox x:Name="TxtAdLogins" Padding="6,5" ToolTip="Plusieurs logins : séparez par ;  (ex. jdupont; mmartin).&#10;Joker accepté : j*dupont."/></StackPanel>
                </UniformGrid>
                <CheckBox x:Name="ChkAdActive" Content="Comptes actifs uniquement" IsChecked="True" Margin="0,8,0,0"/>
              </StackPanel>
            </Border>

            <Grid Grid.Row="1">
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>

              <Border Grid.Column="0" Style="{StaticResource Card}" Padding="12" Margin="0,0,6,10">
                <DockPanel>
                  <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                      <Button x:Name="BtnAdUsersAll" Content="✓ Tous" Padding="8,3" Margin="0,0,4,0" ToolTip="Coche tous les utilisateurs de la liste."/>
                      <Button x:Name="BtnAdUsersNone" Content="✗ Aucun" Padding="8,3" ToolTip="Décoche tous les utilisateurs de la liste.&#10;Utile avant une nouvelle recherche pour repartir de zéro."/>
                    </StackPanel>
                    <TextBlock x:Name="LblAdUsers" Style="{StaticResource CardTitle}" Text="Utilisateurs : 0"/>
                  </DockPanel>
                  <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                    <ComboBox x:Name="CmbAdUserState" DockPanel.Dock="Right" Width="110" SelectedIndex="0" Margin="8,0,0,0">
                      <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Actifs"/><ComboBoxItem Content="Désactivés"/>
                    </ComboBox>
                    <Grid>
                      <TextBox x:Name="TxtAdUserFilter" Padding="8,6"/>
                      <TextBlock Text="Filtrer la liste (nom, login, e-mail, service)..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtAdUserFilter}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                    </Grid>
                  </DockPanel>
                  <ListView x:Name="LvAdUsers" BorderBrush="#E5E5E5" VirtualizingStackPanel.IsVirtualizing="True">
                    <ListView.View><GridView>
                      <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="Nom" DisplayMemberBinding="{Binding Name}" Width="170"/>
                      <GridViewColumn Header="Login" DisplayMemberBinding="{Binding Sam}" Width="100"/>
                      <GridViewColumn Header="E-mail" DisplayMemberBinding="{Binding Email}" Width="170"/>
                      <GridViewColumn Header="Service" DisplayMemberBinding="{Binding Department}" Width="110"/>
                      <GridViewColumn Header="État" DisplayMemberBinding="{Binding State}" Width="70"/>
                    </GridView></ListView.View>
                  </ListView>
                </DockPanel>
              </Border>

              <TabControl x:Name="TabAdRight" Grid.Column="1" Margin="6,0,0,10" Background="Transparent" BorderThickness="0" Padding="0">
                <TabItem Header="👤  Droits de l'utilisateur">
                  <Border Style="{StaticResource Card}" Padding="12" Margin="0,4,0,0">
                    <Grid>
                      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                      <StackPanel Grid.Row="0" Margin="0,0,0,8">
                        <TextBlock x:Name="LblUsrName" Style="{StaticResource CardTitle}" Text="Cliquez sur un utilisateur de la liste"/>
                        <TextBlock x:Name="LblUsrInfo" Foreground="#605E5C" FontSize="11" TextWrapping="Wrap" Margin="0,2,0,0"/>
                        <TextBlock x:Name="LblUsrCount" Foreground="#323130" FontWeight="SemiBold" Margin="0,4,0,0"/>
                      </StackPanel>
                      <ListView x:Name="LvUsrGroups" Grid.Row="1" BorderBrush="#E5E5E5" MinHeight="90" VirtualizingStackPanel.IsVirtualizing="True">
                        <ListView.View><GridView>
                          <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                            <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                          </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                          <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="26"/>
                          <GridViewColumn Header="Groupe" DisplayMemberBinding="{Binding Name}" Width="190"/>
                          <GridViewColumn Header="Lien" DisplayMemberBinding="{Binding Membership}" Width="70"/>
                          <GridViewColumn Header="Scope" DisplayMemberBinding="{Binding Scope}" Width="85"/>
                          <GridViewColumn Header="Description" DisplayMemberBinding="{Binding Description}" Width="160"/>
                        </GridView></ListView.View>
                      </ListView>
                      <DockPanel Grid.Row="2" Margin="0,8,0,12">
                        <Button x:Name="BtnUsrRefresh" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#00778E" Padding="10,5" Margin="8,0,0,0" Content="🔄" ToolTip="Relit les groupes de l'utilisateur depuis l'AD&#10;(ignore le cache de 90 secondes)."/>
                        <Button x:Name="BtnUsrRemove" Style="{StaticResource Btn}" Background="#C42B1C" Padding="12,6" HorizontalAlignment="Left" Content="➖ Retirer les groupes cochés" ToolTip="Retire l'utilisateur des groupes directs cochés ci-dessus.&#10;⚠ = groupe privilégié, bloqué par défaut.&#10;Aperçu, script et rollback avant exécution."/>
                      </DockPanel>
                      <DockPanel Grid.Row="3" Margin="0,0,0,6">
                        <Button x:Name="BtnUsrFind" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#0067C0" Padding="12,6" Margin="8,0,0,0" Content="🔎 Chercher" ToolTip="Cherche des groupes par nom ou partie du nom (plusieurs : séparez par ;)&#10;pour les ajouter à l'utilisateur.&#10;Les groupes dont il est déjà membre direct sont masqués."/>
                        <Grid>
                          <TextBox x:Name="TxtUsrFind" Padding="8,6"/>
                          <TextBlock Text="Groupe à ajouter : nom contient... (Entrée)" Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                            <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                              <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtUsrFind}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                          </TextBlock>
                        </Grid>
                      </DockPanel>
                      <ListView x:Name="LvUsrAvail" Grid.Row="4" BorderBrush="#E5E5E5" MinHeight="90" VirtualizingStackPanel.IsVirtualizing="True">
                        <ListView.View><GridView>
                          <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                            <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                          </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                          <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="26"/>
                          <GridViewColumn Header="Groupe" DisplayMemberBinding="{Binding Name}" Width="200"/>
                          <GridViewColumn Header="Scope" DisplayMemberBinding="{Binding Scope}" Width="85"/>
                          <GridViewColumn Header="Description" DisplayMemberBinding="{Binding Description}" Width="200"/>
                        </GridView></ListView.View>
                      </ListView>
                      <DockPanel Grid.Row="5" Margin="0,8,0,0">
                        <TextBlock x:Name="LblUsrAvail" DockPanel.Dock="Right" Foreground="#605E5C" FontSize="11" VerticalAlignment="Center"/>
                        <Button x:Name="BtnUsrAdd" Style="{StaticResource Btn}" Background="#0F7B0F" Padding="12,6" HorizontalAlignment="Left" Content="➕ Ajouter les groupes cochés" ToolTip="Ajoute l'utilisateur aux groupes cochés dans la liste de recherche.&#10;Aperçu, script et rollback avant exécution."/>
                      </DockPanel>
                    </Grid>
                  </Border>
                </TabItem>
                <TabItem Header="➕  Attribution en masse">
                  <Border Style="{StaticResource Card}" Padding="12" Margin="0,4,0,0">
                <DockPanel>
                  <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                      <Button x:Name="BtnAdGroupsAll" Content="✓ Tous" Padding="8,3" Margin="0,0,4,0" ToolTip="Coche tous les groupes de la liste d'attribution en masse."/>
                      <Button x:Name="BtnAdGroupsNone" Content="✗ Aucun" Padding="8,3" ToolTip="Décoche tous les groupes de la liste.&#10;Utile avant une nouvelle recherche pour repartir de zéro."/>
                    </StackPanel>
                    <TextBlock x:Name="LblAdGroups" Style="{StaticResource CardTitle}" Text="Groupes : 0"/>
                  </DockPanel>
                  <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                    <Button x:Name="BtnAdGroupAll" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#605E5C" Padding="10,5" Margin="6,0,0,0" Content="Tout" ToolTip="Liste tous les groupes de l'annuaire (selon le scope choisi).&#10;Les groupes déjà cochés sont conservés en tête."/>
                    <Button x:Name="BtnAdGroupSearch" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#0067C0" Padding="10,5" Margin="6,0,0,0" Content="🔎" ToolTip="Cherche les groupes dont le nom ou le login contient le texte saisi.&#10;Plusieurs noms : séparez par ;  Joker * accepté.&#10;Les groupes déjà cochés sont conservés d'une recherche à l'autre."/>
                    <ComboBox x:Name="CmbAdGroupScope" DockPanel.Dock="Right" Width="110" SelectedIndex="0" Margin="8,0,0,0">
                      <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Global"/><ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/>
                    </ComboBox>
                    <Grid>
                      <TextBox x:Name="TxtAdGroupQuery" Padding="8,6" ToolTip="Nom ou partie du nom (ou du login) du groupe.&#10;Plusieurs groupes : séparez les noms par ;  (ex. g_lyon; g_cluses; g_lille).&#10;Joker accepté : g_*_RSS.&#10;Les groupes déjà COCHÉS sont conservés d'une recherche à l'autre : enchaînez les recherches, cochez, puis Attribuer / Retirer."/>
                      <TextBlock Text="Nom contient... (plusieurs : g_lyon; g_cluses) - Entrée" Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtAdGroupQuery}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                    </Grid>
                  </DockPanel>
                  <ListView x:Name="LvAdGroups" BorderBrush="#E5E5E5" VirtualizingStackPanel.IsVirtualizing="True">
                    <ListView.View><GridView>
                      <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="26"/>
                      <GridViewColumn Header="Groupe" DisplayMemberBinding="{Binding Name}" Width="210"/>
                      <GridViewColumn Header="Scope" Width="90"><GridViewColumn.CellTemplate><DataTemplate>
                        <Border Background="{Binding ScopeColor}" CornerRadius="3" Padding="5,1"><TextBlock Text="{Binding Scope}" Foreground="White" FontSize="10" HorizontalAlignment="Center"/></Border>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="80"/>
                    </GridView></ListView.View>
                  </ListView>
                </DockPanel>
              </Border>
                </TabItem>
              </TabControl>
            </Grid>

            <Border Grid.Row="2" Style="{StaticResource Card}" Padding="12" Margin="0,0,0,0">
              <StackPanel>
                <TextBlock x:Name="LblAdStats" Foreground="#323130" FontWeight="SemiBold" Margin="0,0,0,8" Text="Utilisateurs : 0   |   Groupes : 0   |   Opérations : 0"/>
                <WrapPanel>
                  <Button x:Name="BtnAdAssign" Style="{StaticResource Btn}" Background="#0F7B0F" Margin="0,0,8,6" Content="➕ Attribuer" ToolTip="Ajoute CHAQUE utilisateur coché à CHAQUE groupe coché (N utilisateurs x M groupes).&#10;Les membres déjà présents sont ignorés.&#10;Aperçu, script et rollback avant exécution ; groupes privilégiés bloqués par défaut."/>
                  <Button x:Name="BtnAdRemove" Style="{StaticResource Btn}" Background="#C42B1C" Margin="0,0,8,6" Content="➖ Retirer" ToolTip="Retire CHAQUE utilisateur coché de CHAQUE groupe coché&#10;(les non-membres sont ignorés).&#10;Aperçu, script et rollback avant exécution."/>
                  <Button x:Name="BtnAdCopy" Style="{StaticResource Btn}" Background="#6B4FBB" Margin="0,0,8,6" Content="📋 Copier permissions" ToolTip="Copie les groupes DIRECTS d'un utilisateur source (saisi dans une fenêtre)&#10;vers les utilisateurs cochés. Le groupe principal n'est pas copié.&#10;Aperçu et rollback avant exécution."/>
                  <Button x:Name="BtnAdManage" Style="{StaticResource Btn}" Background="#4F52B2" Margin="0,0,8,6" Content="👤 Gérer les droits" ToolTip="Ouvre la gestion des droits de l'utilisateur coché (un seul) :&#10;groupes actuels à gauche, groupes disponibles à droite,&#10;ajout, retrait et copie vers d'autres utilisateurs."/>
                  <Button x:Name="BtnAdAudit" Style="{StaticResource Btn}" Background="#00778E" Margin="0,0,8,6" Content="🔍 Audit utilisateur" ToolTip="Audit de l'utilisateur coché (un seul) : groupes directs, indirects et principal,&#10;groupes privilégiés, état du compte.&#10;Export XLSX ou HTML depuis la fenêtre d'audit."/>
                  <Button x:Name="BtnAdExportGroups" Style="{StaticResource Btn}" Background="#0F7B0F" Margin="0,0,8,6" Content="📊 Export XLSX : groupes" ToolTip="Exporte les groupes de chaque utilisateur coché en XLSX :&#10;une feuille par utilisateur + une synthèse.&#10;Fichier créé dans C:\Reports."/>
                  <Button x:Name="BtnAdExportUsers" Style="{StaticResource Btn}" Background="#605E5C" Margin="0,0,8,6" Content="💾 Export sélection" ToolTip="Exporte la liste des utilisateurs cochés (nom, login, e-mail, département...)&#10;en XLSX et CSV dans C:\Reports."/>
                  <Button x:Name="BtnAdToNas" Style="{StaticResource Btn}" Background="#B45309" Margin="0,0,8,6" Content="🗄 Attribuer un profil NAS…" ToolTip="Envoie les utilisateurs cochés vers Gestion NAS › Attribuer un accès&#10;pour leur attribuer un profil NAS (groupes g_site_profil)."/>
                </WrapPanel>
              </StackPanel>
            </Border>
          </Grid>
        </TabItem>

        <!-- ===== Gestion des groupes (disposition d'origine : recherche | groupes trouvés | membres) ===== -->
        <TabItem Header="🔐  Gestion des groupes">
          <Grid Margin="16,12,16,8">
            <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
            <Grid Grid.Row="0">
              <Grid.ColumnDefinitions><ColumnDefinition Width="250"/><ColumnDefinition Width="*"/><ColumnDefinition Width="1.15*"/></Grid.ColumnDefinitions>

              <!-- Recherche multi-critères -->
              <Border Grid.Column="0" Style="{StaticResource Card}" Padding="14" Margin="0,0,8,10">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                  <StackPanel>
                    <TextBlock Text="RECHERCHE MULTI-CRITÈRES" FontSize="11" FontWeight="SemiBold" Foreground="#484644"/>
                    <TextBlock Text="Critères (séparez par ;)" FontSize="11" Foreground="#8A8886" Margin="0,2,0,10"/>
                    <TextBlock Text="Nom du groupe" FontWeight="SemiBold" Margin="0,0,0,3"/>
                    <TextBox x:Name="TxtGrName" Padding="8,7" Margin="0,0,0,10" ToolTip="Ex : manuel; g_lyon"/>
                    <TextBlock Text="Description" FontWeight="SemiBold" Margin="0,0,0,3"/>
                    <TextBox x:Name="TxtGrDesc" Padding="8,7" Margin="0,0,0,10"/>
                    <TextBlock Text="Catégorie" FontWeight="SemiBold" Margin="0,0,0,3"/>
                    <ComboBox x:Name="CmbGrCat" SelectedIndex="0" Margin="0,0,0,10"><ComboBoxItem Content="Toutes"/><ComboBoxItem Content="Security"/><ComboBoxItem Content="Distribution"/></ComboBox>
                    <TextBlock Text="Scope" FontWeight="SemiBold" Margin="0,0,0,3"/>
                    <ComboBox x:Name="CmbGrScope" SelectedIndex="0" Margin="0,0,0,12"><ComboBoxItem Content="Tous"/><ComboBoxItem Content="Global"/><ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/></ComboBox>
                    <Grid Margin="0,0,0,12">
                      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="8"/><ColumnDefinition Width="80"/></Grid.ColumnDefinitions>
                      <Button x:Name="BtnGrSearch" Grid.Column="0" Style="{StaticResource Btn}" Background="#0067C0" Padding="10,8" Content="🔎 Rechercher" ToolTip="Cherche les groupes par nom ou partie du nom (ou login), description,&#10;catégorie et scope.&#10;Plusieurs noms : séparez par ;  Joker * accepté (ex. g_*_RSS)."/>
                      <Button x:Name="BtnGrAll" Grid.Column="2" Style="{StaticResource Btn}" Background="#605E5C" Padding="8,8" Content="↓ Tous" ToolTip="Liste tous les groupes de l'annuaire sans critère&#10;(dans la limite du nombre maximum de résultats)."/>
                    </Grid>
                    <Border Background="#F9F9F9" CornerRadius="6" Padding="10">
                      <StackPanel>
                        <TextBlock x:Name="LblGrFound" Foreground="#0067C0" FontWeight="SemiBold" Text="0 résultat(s)"/>
                        <TextBlock x:Name="LblGrSelected" Foreground="#0F7B0F" FontSize="12" Margin="0,4,0,0" TextWrapping="Wrap" Text="Sélectionné : aucun"/>
                      </StackPanel>
                    </Border>
                    <Button x:Name="BtnGrClear" Style="{StaticResource Btn}" Background="#8A8886" Padding="10,6" Margin="0,12,0,0" Content="🗑 Effacer la recherche" ToolTip="Efface les critères de recherche, la liste des groupes trouvés&#10;et la liste des membres affichée."/>
                  </StackPanel>
                </ScrollViewer>
              </Border>

              <!-- Groupes trouvés -->
              <Border Grid.Column="1" Style="{StaticResource Card}" Padding="14" Margin="0,0,8,10">
                <DockPanel>
                  <TextBlock DockPanel.Dock="Top" Text="GROUPES TROUVÉS" FontSize="11" FontWeight="SemiBold" Foreground="#484644" Margin="0,0,0,8"/>
                  <Grid DockPanel.Dock="Top" Margin="0,0,0,8">
                    <TextBox x:Name="TxtGrFoundFilter" Padding="8,6"/>
                    <TextBlock Text="Filtrer la liste..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                      <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                        <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtGrFoundFilter}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                    </TextBlock>
                  </Grid>
                  <ListView x:Name="LvGrFound" BorderBrush="#E5E5E5" SelectionMode="Single" VirtualizingStackPanel.IsVirtualizing="True">
                    <ListView.View><GridView>
                      <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center" ToolTip="Cocher pour les exports"/>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="24"/>
                      <GridViewColumn Header="Nom du groupe" DisplayMemberBinding="{Binding Name}" Width="200"/>
                      <GridViewColumn Header="Scope" Width="82"><GridViewColumn.CellTemplate><DataTemplate>
                        <Border Background="{Binding ScopeColor}" CornerRadius="9" Padding="8,2"><TextBlock Text="{Binding Scope}" Foreground="White" FontSize="10" FontWeight="SemiBold" HorizontalAlignment="Center"/></Border>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="85"/>
                      <GridViewColumn Header="Membres" DisplayMemberBinding="{Binding MemberCount}" Width="68"/>
                      <GridViewColumn Header="Description" DisplayMemberBinding="{Binding Description}" Width="160"/>
                    </GridView></ListView.View>
                  </ListView>
                </DockPanel>
              </Border>

              <!-- Membres du groupe -->
              <Border Grid.Column="2" Style="{StaticResource Card}" Padding="14" Margin="0,0,0,10">
                <DockPanel>
                  <TextBlock DockPanel.Dock="Top" Text="MEMBRES DU GROUPE" FontSize="11" FontWeight="SemiBold" Foreground="#484644" Margin="0,0,0,8"/>
                  <Border DockPanel.Dock="Top" Background="#E5F1FB" CornerRadius="6" Padding="10,8" Margin="0,0,0,8">
                    <DockPanel>
                      <CheckBox x:Name="ChkGrEffective" DockPanel.Dock="Right" Content="Membres effectifs (imbriqués)" VerticalAlignment="Center"/>
                      <StackPanel>
                        <TextBlock x:Name="LblGrMemName" FontWeight="Bold" Foreground="#005A9E" Text="Aucun groupe sélectionné" TextWrapping="Wrap"/>
                        <TextBlock x:Name="LblGrMembers" Foreground="#605E5C" FontSize="12" Text="0 membre(s)"/>
                      </StackPanel>
                    </DockPanel>
                  </Border>
                  <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                      <Button x:Name="BtnGrMembersAll" Content="✓ Tous" Padding="8,3" Margin="8,0,4,0" ToolTip="Coche tous les membres affichés du groupe sélectionné."/>
                      <Button x:Name="BtnGrMembersNone" Content="✗ Aucun" Padding="8,3" ToolTip="Décoche tous les membres affichés."/>
                    </StackPanel>
                    <Grid>
                      <TextBox x:Name="TxtGrMemberFilter" Padding="8,6"/>
                      <TextBlock Text="Filtrer les membres..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                        <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                          <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtGrMemberFilter}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                      </TextBlock>
                    </Grid>
                  </DockPanel>
                  <ListView x:Name="LvGrMembers" BorderBrush="#E5E5E5" VirtualizingStackPanel.IsVirtualizing="True">
                    <ListView.View><GridView>
                      <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate>
                        <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                      </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
                      <GridViewColumn Header="Nom" DisplayMemberBinding="{Binding Name}" Width="170"/>
                      <GridViewColumn Header="Login" DisplayMemberBinding="{Binding Sam}" Width="100"/>
                      <GridViewColumn Header="E-mail" DisplayMemberBinding="{Binding Email}" Width="170"/>
                      <GridViewColumn Header="Type" DisplayMemberBinding="{Binding ObjectType}" Width="80"/>
                      <GridViewColumn Header="Lien" DisplayMemberBinding="{Binding Membership}" Width="70"/>
                      <GridViewColumn Header="État" DisplayMemberBinding="{Binding State}" Width="65"/>
                    </GridView></ListView.View>
                  </ListView>
                </DockPanel>
              </Border>
            </Grid>

            <Border Grid.Row="1" Style="{StaticResource Card}" Padding="12" Margin="0">
              <WrapPanel>
                <Button x:Name="BtnGrAddUsers" Style="{StaticResource Btn}" Background="#0F7B0F" Margin="0,0,8,0" Content="➕ Ajouter des utilisateurs…" ToolTip="Ajoute des utilisateurs (logins ou noms saisis) au groupe sélectionné.&#10;Les comptes sont résolus exactement, puis un aperçu s'affiche avant exécution."/>
                <Button x:Name="BtnGrRemove" Style="{StaticResource Btn}" Background="#C42B1C" Margin="0,0,8,0" Content="➖ Retirer les membres cochés" ToolTip="Retire du groupe sélectionné les membres cochés.&#10;Aperçu, script et rollback avant exécution."/>
                <Button x:Name="BtnGrRefresh" Style="{StaticResource Btn}" Background="#00778E" Margin="0,0,8,0" Content="🔄 Actualiser les membres" ToolTip="Relit les membres du groupe sélectionné depuis l'AD&#10;(ignore le cache de 90 secondes)."/>
                <Button x:Name="BtnGrExport" Style="{StaticResource Btn}" Background="#0F7B0F" Margin="0,0,8,0" Content="📊 Export XLSX : membres" ToolTip="Exporte les membres des groupes cochés (ou du groupe affiché) en XLSX :&#10;une feuille par groupe + une synthèse, dans C:\Reports.&#10;Un message confirme l'emplacement et le résultat."/>
              </WrapPanel>
            </Border>
          </Grid>
        </TabItem>

        <!-- ===== Journal & scripts ===== -->
        <TabItem Header="📜  Journal &amp; scripts">
          <Grid Margin="16,12,16,8">
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="170"/></Grid.RowDefinitions>
            <Border Grid.Row="0" Style="{StaticResource Card}" Padding="12" Margin="0,0,0,10">
              <DockPanel>
                <Button x:Name="BtnJrFolder" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#605E5C" Margin="8,0,0,0" Padding="12,6" Content="📂 Dossier" ToolTip="Ouvre le dossier de travail de l'outil (%APPDATA%\NasRights) :&#10;journaux d'audit, plans, scripts et rollbacks."/>
                <Button x:Name="BtnJrRefresh" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#0067C0" Margin="8,0,0,0" Padding="12,6" Content="↻ Actualiser" ToolTip="Recharge la liste des plans exécutés."/>
                <DatePicker x:Name="DpJournal" DockPanel.Dock="Left" Width="140" Margin="0,0,10,0"/>
                <Grid>
                  <TextBox x:Name="TxtJrFilter" Padding="8,6"/>
                  <TextBlock Text="Filtrer (opération, cible, résultat, utilisateur...)" Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                    <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                      <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtJrFilter}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
                  </TextBlock>
                </Grid>
              </DockPanel>
            </Border>
            <DataGrid x:Name="GridJournal" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                      GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EDEDED" BorderThickness="1" BorderBrush="#E5E5E5" Background="White" RowBackground="White">
              <DataGrid.Columns>
                <DataGridTextColumn Header="Heure" Binding="{Binding Time}" Width="70"/>
                <DataGridTextColumn Header="Utilisateur" Binding="{Binding User}" Width="140"/>
                <DataGridTextColumn Header="Opération" Binding="{Binding Op}" Width="110"/>
                <DataGridTextColumn Header="Cible" Binding="{Binding Target}" Width="200"/>
                <DataGridTextColumn Header="Résultat" Binding="{Binding Result}" Width="90"/>
                <DataGridTextColumn Header="Détail" Binding="{Binding Detail}" Width="*"/>
                <DataGridTextColumn Header="Plan" Binding="{Binding PlanId}" Width="150"/>
              </DataGrid.Columns>
            </DataGrid>
            <DockPanel Grid.Row="2" Margin="0,10,0,6">
              <TextBlock Style="{StaticResource CardTitle}" Text="Plans enregistrés (script + rollback)"/>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button x:Name="BtnJrView" Style="{StaticResource Btn}" Background="#00778E" Margin="0,0,8,0" Padding="12,6" Content="👁 Voir script / rollback" ToolTip="Affiche le script PowerShell (aller) et le rollback du plan sélectionné."/>
                <Button x:Name="BtnJrRollback" Style="{StaticResource Btn}" Background="#B45309" Padding="12,6" Content="↩ Annuler ce plan" ToolTip="Prépare l'annulation du plan sélectionné (opérations inverses).&#10;Un aperçu s'affiche avant exécution."/>
              </StackPanel>
            </DockPanel>
            <ListBox x:Name="LbPlans" Grid.Row="3" BorderBrush="#E5E5E5" FontFamily="Consolas"/>
          </Grid>
        </TabItem>
      </TabControl>

      <!-- Barre d'exécution (visible pendant un déploiement / audit) -->
      <Border x:Name="PnlRun" Grid.Row="1" Visibility="Collapsed" Background="White" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="12" Margin="16,0,16,12">
        <DockPanel>
          <Button x:Name="BtnCancel" DockPanel.Dock="Right" Style="{StaticResource Btn}" Background="#C42B1C" Content="■ Annuler" Margin="12,0,0,0" IsEnabled="False" ToolTip="Demande l'arrêt de l'opération en cours après l'étape en cours.&#10;Les étapes déjà réalisées restent appliquées (voir le rollback)."/>
          <StackPanel>
            <TextBlock x:Name="LblProgress" Foreground="#323130" Margin="0,0,0,6"/>
            <ProgressBar x:Name="PbDeploy" Height="10" Minimum="0" Maximum="100"/>
          </StackPanel>
        </DockPanel>
      </Border>
    </Grid>

 
      <!-- Journal d'activité -->
      <Border Grid.Column="1" Background="#1F1F1F">
        <DockPanel Margin="16,14">
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
            <Button x:Name="BtnClearLog" DockPanel.Dock="Right" Background="Transparent" BorderThickness="0" Foreground="#8A8886" Cursor="Hand" Content="🗑" ToolTip="Vide l'affichage du journal à l'écran.&#10;Le journal d'audit enregistré sur disque n'est pas modifié."/>
            <TextBlock Text="&gt;_  Journal d'activité" Foreground="White" FontWeight="Bold" FontSize="14" VerticalAlignment="Center"/>
          </DockPanel>
          <ScrollViewer x:Name="LogScroll" VerticalScrollBarVisibility="Auto">
            <TextBlock x:Name="LogText" FontFamily="Consolas" FontSize="12" Foreground="#D1D1D1" TextWrapping="Wrap"/>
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
               'TabMain','TabNas','CmbNasView','LblNasViewHint','MnuHelpTab','MnuHelpAcces','MnuHelpDeploy','MnuHelpNasAcces','MnuHelpAudit','MnuHelpUsers','MnuHelpGroups','MnuHelpJournal','MnuHelpSearch','MnuHelpSecurity','MnuHelpFiles','MnuHelpTrouble','MnuPrereq','MnuDiag','MnuOpenCfg','MnuOpenAudit','MnuAboutApp','CmbNtfsRoot','BtnNtfsBrowse','BtnNtfsTest','CmbNtfsDepth','CmbNtfsScope','TxtNtfsServer','ChkNtfsInherit','ChkNtfsSkipBuiltin','BtnNtfsRun','BtnNtfsExport','BtnNtfsClear','FilterNtfsFolder','FilterNtfsGroup','FilterNtfsUser','BtnNtfsResetFilters','LblNtfsStats','DgNtfs','MenuMain','MnuLogs','MnuReports','MnuExportLog','MnuExit','MnuProfiles','MnuNasSettings','MnuTree','MnuReloadGroups','MnuTestAd','MnuClearLog','MnuAbout',
               'RbNew','RbExisting','CmbServer','CmbDrive','CmbVille','PnlNewName','TxtSiteCode','SldNum','PnlExisting','CmbExisting','BtnScanRoots','LblNasTarget','LblNasTarget2',
               'ChkTree','ChkAcl','ChkOwner','ChkShare','ChkAbe','ChkReport','ChkSim','ChkSkipMissing','LblNasGroupsHint','ItemsNasGroups','ItemsChecks','BtnPrecheck','BtnDeploy',
               'PnlRun','BtnCancel','PbDeploy','LblProgress',
               'BtnAdLoadAll','BtnAdSearch','TxtAdNames','TxtAdEmails','TxtAdDepts','TxtAdLogins','ChkAdActive','BtnAdUsersAll','BtnAdUsersNone','LblAdUsers','CmbAdUserState','TxtAdUserFilter','LvAdUsers','TabAdRight','LblUsrName','LblUsrInfo','LblUsrCount','LvUsrGroups','BtnUsrRefresh','BtnUsrRemove','BtnUsrFind','TxtUsrFind','LvUsrAvail','LblUsrAvail','BtnUsrAdd','BtnAdGroupsAll','BtnAdGroupsNone','LblAdGroups','BtnAdGroupAll','BtnAdGroupSearch','CmbAdGroupScope','TxtAdGroupQuery','LvAdGroups','LblAdStats','BtnAdAssign','BtnAdRemove','BtnAdCopy','BtnAdManage','BtnAdAudit','BtnAdExportGroups','BtnAdExportUsers','BtnAdToNas','TxtGrName','TxtGrDesc','CmbGrCat','CmbGrScope','BtnGrSearch','BtnGrAll','LblGrFound','LblGrSelected','BtnGrClear','TxtGrFoundFilter','LvGrFound','ChkGrEffective','LblGrMemName','LblGrMembers','BtnGrMembersAll','BtnGrMembersNone','TxtGrMemberFilter','LvGrMembers','BtnGrAddUsers','BtnGrRemove','BtnGrRefresh','BtnGrExport','BtnAccRun','BtnAccExport','LblAccTarget','LblAccSummary','GridAccess','BtnJrFolder','BtnJrRefresh','DpJournal','TxtJrFilter','GridJournal','BtnJrView','BtnJrRollback','LbPlans','MnuAdSettings','MnuGlobalSim','LblSim') {
    Set-Variable -Name $n -Value $script:Win.FindName($n) -Scope Script
}
#endregion
 
#region ===== Journal ===========================================================================
$script:Busy = $false
$script:BrushConv = New-Object Windows.Media.BrushConverter
# Laisse WPF traiter les évènements en attente (rafraîchit l'écran pendant une opération longue).
function Update-UI {
    $f = New-Object Windows.Threading.DispatcherFrame
    [void][Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [Windows.Threading.DispatcherPriority]::Background,
        [Windows.Threading.DispatcherOperationCallback]{ param($x) $x.Continue = $false; $null }, $f)
    [Windows.Threading.Dispatcher]::PushFrame($f)
}
 
# Écrit une ligne horodatée et colorée (INFO, OK, WARN, ERR) dans le journal de la fenêtre et dans le fichier journal
# du jour.
function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERR')][string]$Level = 'INFO')
    $colors = @{ INFO = '#D1D1D1'; OK = '#4ADE80'; WARN = '#FBBF24'; ERR = '#F87171' }
    $ts = Get-Date -Format 'HH:mm:ss'
    if ($script:LogText) {
        $r1 = New-Object Windows.Documents.Run("[$ts] "); $r1.Foreground = $script:BrushConv.ConvertFromString('#605E5C')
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
 
# Recherche des utilisateurs (zone de recherche de Gestion NAS) et affiche la liste en conservant les utilisateurs
# déjà cochés.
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
 
# Synchronise les cases cochées de la liste avec la sélection mémorisée et met à jour le compteur.
function Sync-Selection {
    foreach ($u in $script:VisibleUsers) {
        $k = $u.Sam.ToLower()
        if ($u.IsSelected) { $script:Selected[$k] = $u } elseif ($script:Selected.Contains($k)) { $script:Selected.Remove($k) }
    }
    $LblSelCount.Text = "$($script:Selected.Count) sélectionné(s)"
}
 
# Recharge dans la grille les appartenances aux groupes de profil NAS des utilisateurs sélectionnés.
function Update-Memberships {
    $script:Members = Get-NasMemberships @($script:Selected.Values)
    $GridMembers.ItemsSource = $script:Members
    $LblMembersHint.Visibility = if ($script:Selected.Count -eq 0) { 'Visible' } else { 'Collapsed' }
    Update-RemoveButton
}
 
# Met à jour le bouton « Retirer (n) » : nombre d'appartenances cochées, activé s'il y en a.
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
    $LblGroupsHint.Foreground = $script:BrushConv.ConvertFromString($(if ($miss -gt 0) { '#B45309' } else { '#605E5C' }))
 
    if ($groups.Count -eq 0 -or $users.Count -eq 0) {
        $TxtScript.Text = '# Sélectionnez au moins un utilisateur, un site et un profil (et au moins un groupe existant).'
    } else {
        $ignored = @($items | Where-Object { -not $_.Include } | ForEach-Object { $_.Target })
        $sb = New-Object Text.StringBuilder
        [void]$sb.AppendLine("# Généré par Gestionnaire-AD - $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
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
 
# Filtre les boutons de sites selon le texte saisi (affiche ou masque).
function Update-SiteFilter {
    $t = $TxtSiteSearch.Text.Trim()
    foreach ($c in $WrapSites.Children) {
        $c.Visibility = if (-not $t -or $c.Tag.IndexOf($t, [StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' }
    }
}
 
# Reconstruit les boutons à bascule des sites (villes) à partir de la configuration et retire de la sélection les
# sites supprimés.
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
 
# Reconstruit les cases à cocher des profils NAS à partir de la configuration.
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
        $bd.BorderBrush = $script:BrushConv.ConvertFromString('#D1D1D1'); $bd.BorderThickness = New-Object Windows.Thickness(1)
        $bd.CornerRadius = New-Object Windows.CornerRadius(6); $bd.Margin = New-Object Windows.Thickness(0, 0, 0, 8)
        $bd.Child = $cb
        [void]$PnlProfiles.Children.Add($bd)
    }
    Update-Preview
}
 
# Ajoute un site (ville) à la configuration après normalisation et contrôle (nom valide, pas de doublon) ; retourne
# $true si ajouté.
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
# Fenêtre « Paramétrer les profils » : préfixe des groupes, suffixe RSS, libellés et suffixes des profils ; enregistre
# dans la configuration.
function Show-SettingsDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paramétrer les profils" Width="520" SizeToContent="Height" ResizeMode="NoResize" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <StackPanel Margin="20">
    <TextBlock Text="Format du nom de groupe : {préfixe}_{site}_{suffixe}" FontWeight="Bold" Margin="0,0,0,12"/>
    <StackPanel x:Name="Rows"/>
    <TextBlock x:Name="Ex" Foreground="#484644" FontFamily="Consolas" Margin="0,10,0,0"/>
    <TextBlock Text="Un suffixe vide = le profil ne reçoit que le groupe commun (RSS)." Foreground="#605E5C" FontSize="11" Margin="0,6,0,0"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Ferme sans enregistrer."/>
      <Button x:Name="BtnOk" Content="Enregistrer" ToolTip="Enregistre les profils dans la configuration."/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $rows = $w.FindName('Rows'); $ex = $w.FindName('Ex'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel')
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0067C0'); $cancel.Background = $script:BrushConv.ConvertFromString('#605E5C')
 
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
 
# Fenêtre « Gérer les sites » : ajouter ou supprimer des sites (villes) de la configuration.
function Show-SitesDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gérer les sites" Width="420" Height="430" ResizeMode="NoResize" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <DockPanel Margin="20">
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="BtnDel" Content="Supprimer la sélection" Margin="0,0,8,0" ToolTip="Supprime de la liste les sites sélectionnés.&#10;Les groupes AD déjà créés ne sont pas touchés."/>
      <Button x:Name="BtnClose" Content="Fermer" ToolTip="Ferme la fenêtre."/>
    </StackPanel>
    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
      <Button x:Name="BtnAdd" DockPanel.Dock="Right" Content="Ajouter" Margin="8,0,0,0" ToolTip="Ajoute le site saisi à la liste."/>
      <TextBox x:Name="TxtNew" Padding="6,6"/>
    </DockPanel>
    <ListBox x:Name="LbSites" SelectionMode="Extended"/>
  </DockPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $lb = $w.FindName('LbSites'); $txt = $w.FindName('TxtNew')
    $btns = @{ Add = $w.FindName('BtnAdd'); Del = $w.FindName('BtnDel'); Close = $w.FindName('BtnClose') }
    $cols = @{ Add = '#0067C0'; Del = '#C42B1C'; Close = '#605E5C' }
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
# Attribue les utilisateurs sélectionnés aux groupes de profil NAS cochés : confirmation (dont les substitutions de
# groupes), ajouts dans l'AD, journal et audit.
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
 
# Retire les appartenances cochées (utilisateur -> groupe) après confirmation, avec journal et audit.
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
$script:NasTargetText  = ''
$script:CodeEdited    = $false
$script:NasRunning    = $false
 
# Affiche un message à l'utilisateur au-dessus de la fenêtre active.
function Show-Msg([string]$Text, [string]$Title = 'Information', [string]$Icon = 'Warning') {
    [void][Windows.MessageBox]::Show((Get-DlgOwner), $Text, $Title, 'OK', $Icon)
}
 
# Avance d'une étape la barre de progression du déploiement NAS et affiche le texte donné.
function Step-Ui([string]$Text = '') {
    $script:StepDone++
    if ($script:StepTotal -gt 0) { $PbDeploy.Value = [Math]::Min(100, 100 * $script:StepDone / $script:StepTotal) }
    if ($Text) { $LblProgress.Text = $Text }
    Update-UI
}
 
# Nom du dossier racine du NAS : celui du NAS existant choisi, ou préfixe + numéro sur le nombre de chiffres configuré
# + code site (ex. DOM089-ECOUF).
function Get-NasRootName {
    if ($RbExisting.IsChecked) { return $CmbExisting.Text.Trim() }
    $n = [int][Math]::Round($SldNum.Value)
    '{0}{1}-{2}' -f $script:Config.Nas.RootPrefix, $n.ToString("D$($script:Config.Nas.Digits)"), $TxtSiteCode.Text.Trim().ToUpperInvariant()
}
 
# Propose un code site de 5 lettres maximum, en majuscules, à partir du nom de la ville.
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
 
# Rassemble les saisies de l'action « Créer un NAS » (serveur, lecteur, nom du dossier, groupes) en un plan de
# déploiement, ou une erreur si la saisie est invalide.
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
        Sim = ([bool]$ChkSim.IsChecked -or $script:DemoMode -or $script:GlobalSim); SkipMissing = [bool]$ChkSkipMissing.IsChecked; OnlyKeys = $null
    }
}
 
# Recharge la liste déroulante des villes depuis la configuration en conservant le texte saisi.
function Update-NasVilleList {
    if (-not $CmbVille) { return }
    $t = $CmbVille.Text
    $CmbVille.ItemsSource = @($script:Config.Sites)
    $CmbVille.Text = $t
}
 
# Restaure le choix mémorisé d'une ligne de groupe (suggestion retenue, inclusion) après un recalcul du tableau.
function Restore-GroupChoice($It) {
    $mem = $script:ChoiceMemory[$It.Target]
    if (-not $mem) { return }
    if (-not $It.Found -and $mem.Chosen) {
        $m = @($It.Suggestions | Where-Object { $_.Name -ieq $mem.Chosen }) | Select-Object -First 1
        if ($m) { $It.Chosen = $m }
    }
    $It.UserInclude = [bool]$mem.Include
}
 
# Mémorise le choix fait sur une ligne de groupe (suggestion retenue, inclusion) pour le retrouver après un recalcul.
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
 
# Affiche la cible du déploiement (chemin UNC, lecteur local, ville) et la mémorise pour l'écran d'audit du NAS.
function Update-NasTarget {
    if (-not $LblNasTarget) { return }
    $srv = $CmbServer.Text.Trim(); $drv = "$($CmbDrive.SelectedItem)"
    $root = Get-NasRootName
    $loc  = "$drv`:\$root"
    $LblNasTarget.Text  = "\\$srv\$root"
    $LblNasTarget2.Text = "Dossier sur le serveur : $loc   |   Accès administratif : \\$srv\$drv`$\$root"
    $script:NasTargetText = "Cible : \\$srv\$root ($loc)   -   ville / groupes : $($CmbVille.Text.Trim())"
    Update-NasState
}
 
# Active ou désactive les boutons de l'action « Créer un NAS » selon la saisie, l'état des groupes AD et les
# opérations en cours.
function Update-NasState {
    if (-not $BtnDeploy) { return }
    if ($script:NasTargetText) { $LblAccTarget.Text = $script:NasTargetText }
    $items = @($script:NasGroupItems)
    $unres = @($items | Where-Object { -not $_.Resolved }).Count
    $okN   = @($items | Where-Object { $_.Found }).Count
    $fxN   = @($items | Where-Object { -not $_.Found -and $_.Chosen }).Count
    $LblNasGroupsHint.Text = if ($items.Count -eq 0) { 'Renseignez la ville pour vérifier les groupes AD requis.' }
                             else { "$($items.Count) groupe(s) requis : $okN trouvé(s), $fxN remplacé(s) par suggestion, $unres introuvable(s)." }
    $LblNasGroupsHint.Foreground = $script:BrushConv.ConvertFromString($(if ($unres -gt 0) { '#B45309' } else { '#605E5C' }))
    $valid = ($null -eq (Test-NasInputs))
    $gate  = (-not $ChkAcl.IsChecked) -or ($items.Count -gt 0 -and ($unres -eq 0 -or $ChkSkipMissing.IsChecked))
    $steps = [bool]($ChkTree.IsChecked -or $ChkAcl.IsChecked -or $ChkShare.IsChecked)
    $idle  = -not $script:NasRunning
    $BtnDeploy.IsEnabled   = ($valid -and $gate -and $steps -and $idle)
    $BtnPrecheck.IsEnabled = ($valid -and $idle)
    $BtnAccRun.IsEnabled   = ($valid -and $idle)
}
 
# Bascule entre « Nouveau NAS » (création) et « NAS existant » : panneaux visibles et étapes cochées par défaut.
function Set-NasMode {
    $new = [bool]$RbNew.IsChecked
    $PnlExisting.Visibility = if ($new) { 'Collapsed' } else { 'Visible' }
    $PnlNewName.Visibility  = if ($new) { 'Visible' } else { 'Collapsed' }
    $ChkTree.IsChecked = $new; $ChkAcl.IsChecked = $true; $ChkOwner.IsChecked = $new; $ChkShare.IsChecked = $true
    Update-NasTarget
}
 
# Cache court (90 s) des lectures AD : un clic de retour sur un utilisateur / groupe déjà lu s'affiche instantanément.
# Vidé après l'exécution d'un plan, à chaque nouvelle recherche et par ACTUALISER.
$script:LoadCache = @{}
# Lit le cache des résultats AD (validité 90 s) : retourne le résultat mémorisé pour la clé, ou rien s'il est absent
# ou expiré.
function Get-LoadCache([string]$Key) { $e = $script:LoadCache[$Key]; if ($e -and ((Get-Date) - $e.At).TotalSeconds -lt 90) { , $e.Res } }
# Mémorise un résultat AD dans le cache (vidé au-delà de 40 entrées).
function Set-LoadCache([string]$Key, $Res) { if ($script:LoadCache.Count -gt 40) { $script:LoadCache.Clear() }; $script:LoadCache[$Key] = @{ At = (Get-Date); Res = $Res } }
# Vide le cache des lectures AD (après une modification, une nouvelle recherche ou un « Actualiser »).
function Clear-LoadCache { $script:LoadCache.Clear() }
# Décoche les éléments d'un résultat mis en cache avant de le réafficher, sans déclencher les compteurs.
function Reset-CachedSelection($Items) {
    [NasSel]::Suspend = $true
    try { foreach ($i in @($Items)) { if ($null -ne $i) { $i.IsSelected = $false } } } finally { [NasSel]::Suspend = $false }
}
# Option Ad.FastIndirect : groupes indirects via tokenGroups (rapide) ; vraie par défaut si la clé est absente de la
# configuration.
function Get-FastIndirect { $v = $script:Config.Ad.FastIndirect; if ($null -eq $v) { $true } else { [bool]$v } }

# Verrouille ou déverrouille l'interface pendant une opération (onglets et menu désactivés, bandeau d'avancement
# affiché) ; -NoPump évite de traiter les évènements d'interface.
function Set-NasBusy([bool]$On, [string]$Label = '', [switch]$NoPump) {
    $script:NasRunning = $On; $script:Busy = ($On -and -not $NoPump)
    $TabMain.IsEnabled = -not $On; $MenuMain.IsEnabled = -not $On
    if ($script:ManagerWin) { $script:ManagerWin.IsEnabled = -not $On }       # fenêtre de gestion des droits : verrouillée pendant une tâche
    $PnlRun.Visibility = if ($On) { 'Visible' } else { 'Collapsed' }
    $BtnCancel.IsEnabled = $On
    if ($On) { $PbDeploy.Value = 0; $LblProgress.Text = $Label; $script:Cancel = $false }
    Update-NasState
    Update-UI
}
 
# Détecte les NAS déjà présents sur le serveur et le lecteur choisis et remplit la liste « NAS existant ».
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
 
# Pré-contrôle d'un plan de déploiement NAS, sans rien modifier (session administrateur, accès SMB, dossier cible,
# groupes AD attendus) ; retourne la liste des contrôles.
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
 
# Bouton « Pré-contrôle » : construit le plan, lance Invoke-NasPrecheck avec l'indicateur d'occupation et affiche le
# résultat.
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
 
# Bouton « Déployer » : construit le plan, affiche l'aperçu (New-NasPlanView) puis lance Invoke-NasDeploy selon le
# choix fait dans la fenêtre de plan.
function Start-NasDeploy {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    $np = New-NasPlanView $plan
    $script:LastNasPlan = $np
    Write-Audit 'NAS-PLAN' $np.Title 'APERÇU' $plan.Target.SharePath $np.Id
    $ret = Show-PlanDialog $np
    if ($ret.Choice -eq 'Cancel') { Write-Audit 'NAS-PLAN' $np.Title 'ANNULÉ' '' $np.Id; $script:LastNasPlan = $null; return }
    if ($ret.Choice -eq 'Sim') { $plan.Sim = $true }
    Set-NasBusy $true 'Déploiement en cours...'
    try { [void](Invoke-NasDeploy $plan) }
    catch { Write-Log "Déploiement interrompu : $($_.Exception.Message)" 'ERR' }
    finally { Set-NasBusy $false }
}
 
# Texte lisible du modèle de droits appliqué (libellés des profils et des préréglages), affiché par Aide > Modèle de
# droits NAS appliqué.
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
# Initialise l'écran « Créer un NAS » depuis la configuration (serveurs, lecteurs, bornes du numéro, nombre de
# chiffres) ; -KeepValues conserve les saisies en cours.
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
# Fenêtre « Paramètres NAS » : réglages du déploiement (serveurs, lecteur, format du dossier racine, comptes
# tolérés...) enregistrés dans config.json.
function Show-NasSettingsDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paramètres NAS" Width="580" SizeToContent="Height" ResizeMode="NoResize" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <StackPanel Margin="20">
    <StackPanel x:Name="Rows"/>
    <TextBlock Text="Comptes tolérés (un par ligne : DOMAINE\compte, compte seul ou SID). Acceptés par l'audit et conservés par la correction et le déploiement (droits Autoriser uniquement)." TextWrapping="Wrap" Margin="0,8,0,4" Foreground="#323130"/>
    <TextBox x:Name="TxtTolerant" AcceptsReturn="True" Height="92" FontFamily="Consolas" VerticalScrollBarVisibility="Auto" Padding="6,5"/>
    <CheckBox x:Name="ChkAbeDef" Content="Énumération basée sur l'accès (ABE) cochée par défaut" Margin="0,10,0,0"/>
    <TextBlock Text="Le domaine NetBIOS est détecté automatiquement (Get-ADDomain) ; la valeur ci-dessus ne sert qu'en secours." Foreground="#605E5C" FontSize="11" Margin="0,8,0,0" TextWrapping="Wrap"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Ferme sans enregistrer."/>
      <Button x:Name="BtnOk" Content="Enregistrer" ToolTip="Enregistre les paramètres NAS (serveur, lecteur, préfixes...) dans config.json."/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $rows = $w.FindName('Rows'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel'); $abe = $w.FindName('ChkAbeDef'); $tol = $w.FindName('TxtTolerant')
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0067C0'); $cancel.Background = $script:BrushConv.ConvertFromString('#605E5C')
    $n = $script:Config.Nas
    $abe.IsChecked = [bool]$n.ShareABE
    $tol.Text = (@($n.TolerantAccounts) -join "`r`n")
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
        $tl = @($tol.Text -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if (-not $msg) {
            $badT = @($tl | Where-Object { $_ -notmatch '^S-1-\d+(-\d+)+$' -and $_ -notmatch '^[^\\/\[\]:;|=,+*?<>"@]+(\\[^\\/\[\]:;|=,+*?<>"@]+)?$' })
            if ($badT.Count -gt 0) { $msg = "Compte toléré invalide : $($badT[0])" }
        }
        if ($msg) { [void][Windows.MessageBox]::Show($w, $msg, 'Valeur invalide', 'OK', 'Warning'); return }
        if ($list -notcontains $v.Server) { $list = @($v.Server) + $list }
        $c = $script:Config.Nas
        $c.Domain = $v.Domain; $c.Server = $v.Server; $c.Servers = $list; $c.Drive = $v.Drive.ToUpperInvariant()
        $c.RootPrefix = $v.RootPrefix; $c.Digits = [int]$v.Digits; $c.MaxNumber = [int]$v.MaxNumber; $c.ScanAccount = $v.ScanAccount
        $c.ShareABE = [bool]$abe.IsChecked
        $c.TolerantAccounts = @($tl | Select-Object -Unique)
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
 
# Fenêtre « Modèle d'arborescence NAS » : édition des dossiers du modèle et de leurs droits, avec retour au modèle
# d'origine.
function Show-TreeDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Modèle d'arborescence NAS" Width="780" Height="660" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <DockPanel Margin="16">
    <TextBlock DockPanel.Dock="Top" Text="Un chemin relatif par ligne (séparateur \). Les droits portent sur les 7 dossiers de premier niveau du modèle (Comptabilite, Commercial, Scan, ScanDirection, Systeme_Qualite, Maintenance_et_Securite, Pilotage_Qualite) : ne les renommez pas." TextWrapping="Wrap" Foreground="#484644" Margin="0,0,0,8"/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="BtnReset" Content="Valeurs d'origine" Margin="0,0,8,0" ToolTip="Rétablit l'arborescence et les droits du modèle d'origine."/>
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Ferme sans enregistrer."/>
      <Button x:Name="BtnOk" Content="Enregistrer" ToolTip="Enregistre le modèle.&#10;Il est utilisé par le pré-contrôle, le déploiement et l'analyse d'accès."/>
    </StackPanel>
    <TextBox x:Name="TxtTree" AcceptsReturn="True" FontFamily="Consolas" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
  </DockPanel>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    $tx = $w.FindName('TxtTree'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel'); $reset = $w.FindName('BtnReset')
    foreach ($b in $ok, $cancel, $reset) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0067C0'); $cancel.Background = $script:BrushConv.ConvertFromString('#605E5C'); $reset.Background = $script:BrushConv.ConvertFromString('#B45309')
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
 
#region ===== AD : interface (utilisateurs, groupes, plans, exports, accès NAS, journal) ===============
$script:PrivFnText = ${function:Test-PrivilegedGroup}.ToString()
$script:AdUsers = $null; $script:AdGroups = $null; $script:GrFound = $null; $script:GrMembers = $null
$script:GrCurrent = $null; $script:AccRows = @(); $script:PlanAfter = $null; $script:JobCtx = @{}
$script:LastNasPlan = $null; $script:PlanDlg = @{ Choice = 'Cancel'; AllowPriv = $false }
$script:StatsTimer = New-Object Windows.Threading.DispatcherTimer
$script:StatsTimer.Interval = [TimeSpan]::FromMilliseconds(120)
$script:StatsTimer.Add_Tick({ $script:StatsTimer.Stop(); try { Update-AdStats } catch { } })
 
$script:AllGroupsCache = $null; $script:Mgr = $null; $script:ManagerWin = $null; $script:JobStatusLabel = $null; $script:GrCtx = @{}
# Les dialogues et messages s'ouvrent au-dessus de la fenêtre « Gestion des droits utilisateur » quand elle est ouverte
function Get-DlgOwner { if ($script:ManagerWin) { $script:ManagerWin } else { $script:Win } }
# Recherche d'un terme dans un texte sans tenir compte de la casse ; faux si le texte est vide.
function Test-Contains([string]$Text, [string]$Term) { $Text -and ($Text.IndexOf($Term, [StringComparison]::OrdinalIgnoreCase) -ge 0) }
# Vue par défaut (ICollectionView) d'une collection, pour filtrer l'affichage sans recréer les lignes.
# Attention : une collection VIDE est « fausse » en PowerShell -> test explicite sur $null
# La virgule empêche PowerShell de « dérouler » la vue (sinon l'appelant reçoit les éléments, pas la vue)
function Get-View($Coll) { if ($null -ne $Coll) { , [System.Windows.Data.CollectionViewSource]::GetDefaultView($Coll) } }
 
# Liste WPF liée à une ObservableCollection filtrée par ICollectionView (aucune recréation de lignes lors d'un filtre)
function Set-ListSource($Lv, $Items, $Predicate) {
    $l = New-Object 'System.Collections.Generic.List[object]'
    if ($null -ne $Items) { foreach ($i in $Items) { if ($null -ne $i) { $l.Add($i) } } }
    $oc = [System.Collections.ObjectModel.ObservableCollection[object]]::new($l)
    $Lv.ItemsSource = $oc
    if ($null -ne $Predicate) { (Get-View $oc).Filter = $(if ($Predicate -is [scriptblock]) { [Predicate[object]]$Predicate } else { $Predicate }) }
    , $oc     # la virgule garde l'ObservableCollection (sinon déroulée en tableau d'éléments, ou $null si vide)
}
 
# Coche ou décoche tous les éléments visibles d'une liste (vue filtrée) sans recalcul par élément, puis met à jour les
# compteurs.
function Set-AllSelected($Coll, [bool]$Value) {
    if ($null -eq $Coll) { return }
    [NasSel]::Suspend = $true
    try { foreach ($i in (Get-View $Coll)) { $i.IsSelected = $Value } } finally { [NasSel]::Suspend = $false }
    [NasSel]::Raise()
}
 
# Filtres de listes : prédicats COMPILÉS (C#). L'ancien bloc PowerShell était évalué par WPF pour chaque ligne et à chaque frappe (0,8 s pour 10 000 lignes).
$script:FUser = New-Object ListFilter 1; $script:FFound = New-Object ListFilter 0; $script:FMember = New-Object ListFilter 2
$script:UserPred = $script:FUser.Accepts; $script:FoundPred = $script:FFound.Accepts; $script:MemberPred = $script:FMember.Accepts
 
# Met à jour la ligne de compteurs : utilisateurs cochés, groupes cochés et nombre d'opérations (leur produit).
function Update-AdStats {
    $u = 0; $g = 0
    if ($null -ne $script:AdUsers)  { foreach ($i in $script:AdUsers)  { if ($i.IsSelected) { $u++ } } }
    if ($null -ne $script:AdGroups) { foreach ($i in $script:AdGroups) { if ($i.IsSelected) { $g++ } } }
    $LblAdStats.Text = "Utilisateurs cochés : $u   |   Groupes cochés : $g   |   Opérations : $($u * $g)"
    $BtnAdAssign.IsEnabled = ($u -gt 0 -and $g -gt 0); $BtnAdRemove.IsEnabled = ($u -gt 0 -and $g -gt 0)
    $BtnAdCopy.IsEnabled = ($u -gt 0); $BtnAdExportGroups.IsEnabled = ($u -gt 0); $BtnAdExportUsers.IsEnabled = ($u -gt 0); $BtnAdToNas.IsEnabled = ($u -gt 0)
    $BtnAdManage.IsEnabled = ($u -eq 1); $BtnAdAudit.IsEnabled = ($u -eq 1)
}
 
#--- Jeux de données de démonstration (mode démo : aucune requête AD) -----------------------------------
# Jeux de données fictifs du mode démo (utilisateurs, groupes, membres, appartenances) renvoyés à la place des
# requêtes AD.
function Get-DemoData([string]$Kind, $P) {
    switch ($Kind) {
        'SearchUsers' {
            $items = @($script:DemoUsers | ForEach-Object { New-Object AdUserItem -Property @{ Name = $_[0]; Sam = $_[1]; Department = $_[2]; Email = "$($_[1])@demo.local"; Dn = "CN=$($_[0]),OU=Demo,DC=demo,DC=local"; Enabled = $true; ObjectType = 'Utilisateur'; LastLogon = '2026-10-01' } })
            return , @(@{ Items = $items; Truncated = $false })
        }
        'SearchGroups' {
            $items = @($script:DemoGroups | ForEach-Object { New-Object AdGroupItem -Property @{ Name = $_; Sam = $_; Dn = "CN=$_,OU=Groupes,DC=demo,DC=local"; Sid = 'S-1-5-21-1-2-3-2000'; Scope = 'Global'; Category = 'Security'; ScopeColor = '#3B82F6'; Description = 'Groupe de démonstration'; MemberCount = '…'; Privileged = $false } })
            $items += New-Object AdGroupItem -Property @{ Name = 'Domain Admins (démo)'; Sam = 'Domain Admins'; Dn = 'CN=Domain Admins,CN=Users,DC=demo,DC=local'; Sid = 'S-1-5-21-1-2-3-512'; Scope = 'Global'; Category = 'Security'; ScopeColor = '#3B82F6'; Description = 'Groupe privilégié de démonstration'; MemberCount = '…'; Privileged = $true }
            return , @(@{ Items = $items; Truncated = $false })
        }
        'MemberOf' { $m = @{}; foreach ($d in @($P.Dns)) { $m[$d] = @{ MemberOf = @(); PrimaryGroupId = 513 } }; return , @($m) }
        'Resolve' {
            $r = @(); foreach ($l in @($P.Lines)) { $r += @{ Input = $l; Status = 'Résolu'; Items = @(New-Object AdUserItem -Property @{ Name = "Démo $l"; Sam = $l; Dn = "CN=$l,OU=Demo,DC=demo,DC=local"; Enabled = $true; ObjectType = 'Utilisateur' }) } }
            return , $r
        }
        'Members' {
            $r = @(); foreach ($g in @($P.Groups)) {
                $it = @($script:DemoUsers | Select-Object -First 3 | ForEach-Object { New-Object AdUserItem -Property @{ Name = $_[0]; Sam = $_[1]; Email = "$($_[1])@demo.local"; Department = $_[2]; Dn = "CN=$($_[0]),OU=Demo,DC=demo,DC=local"; Enabled = $true; ObjectType = 'Utilisateur'; Membership = 'Directe' } })
                $r += @{ GroupDn = $g.Dn; GroupName = $g.Name; Direct = $it.Count; Effective = $it.Count; Items = $it }
            }
            return , $r
        }
        'UserGroups' {
            $r = @(); foreach ($u in @($P.Users)) {
                $gs = @($script:DemoGroups | Select-Object -First 3 | ForEach-Object { New-Object AdGroupItem -Property @{ Name = $_; Sam = $_; Dn = "CN=$_,OU=Groupes,DC=demo,DC=local"; Sid = 'S-1-5-21-1-2-3-2000'; Scope = 'Global'; Category = 'Security'; ScopeColor = '#3B82F6'; Description = 'démo'; Membership = 'Directe'; Privileged = $false } })
                $r += @{ UserDn = $u.Dn; UserName = $u.Name; Sam = $u.Sam; Info = ([ordered]@{ 'Nom' = $u.Name; 'Login' = $u.Sam; 'Mode' = 'démonstration' }); Groups = $gs }
            }
            return , $r
        }
        'ExecPlan' {
            $r = @(); for ($i = 0; $i -lt @($P.Ops).Count; $i++) { $r += @{ Index = $i; Done = @($P.Ops[$i].Members | ForEach-Object { $_.Dn }); Failed = @() } }
            return , $r
        }
        'NasAccess' { return , @(@{}) }
    }
}
 
# Lance une tâche de fond (ou renvoie des données fictives en mode démo)
function Start-AdJob([string]$Kind, [scriptblock]$Work, [hashtable]$Params, [scriptblock]$OnDone, [string]$Label, [switch]$Quiet, [scriptblock]$OnTick) {
    if ($script:DemoMode) { & $OnDone (Get-DemoData $Kind $Params) $null $null; return }
    if (-not $Params.ContainsKey('Server')) { $Params['Server'] = $script:AdServer }
    if ($Params.ContainsKey('Filter')) { Write-Log "Filtre LDAP ($Kind) : $($Params['Filter'])" 'INFO' }       # tracé pour analyse
    Start-BgJob -Work $Work -Params $Params -OnDone $OnDone -Label $Label -Quiet:$Quiet -OnTick $OnTick
}
 
#--- Filtres LDAP (échappés) ----------------------------------------------------------------------------
# Terme saisi -> motif LDAP de sous-chaîne : un « * » saisi est un joker (g_*_RSS), tout le reste est échappé ; jamais de « ** » ni de motif vide
function ConvertTo-LdapPattern([string]$Term) {
    $parts = @("$Term" -split '\*' | Where-Object { $_.Trim() -ne '' } | ForEach-Object { Escape-Ldap $_.Trim() })
    if ($parts.Count -eq 0) { return $null }
    '*' + ($parts -join '*') + '*'
}
 
# Filtre LDAP de recherche d'utilisateurs : noms, e-mails, services et logins (valeurs multiples, jokers), comptes
# actifs seulement si demandé ; $null si aucun critère.
function New-UserLdapFilter($Names, $Emails, $Depts, $Logins, [bool]$ActiveOnly) {
    $or = New-Object 'System.Collections.Generic.List[string]'
    foreach ($n in @($Names))  { $p = ConvertTo-LdapPattern "$n"; if ($p) { $or.Add("(|(cn=$p)(displayName=$p)(givenName=$p)(sn=$p))") } }
    foreach ($m in @($Emails)) { $p = ConvertTo-LdapPattern "$m"; if ($p) { $or.Add("(mail=$p)") } }
    foreach ($d in @($Depts))  { $p = ConvertTo-LdapPattern "$d"; if ($p) { $or.Add("(department=$p)") } }
    foreach ($l in @($Logins)) { $p = ConvertTo-LdapPattern "$l"; if ($p) { $or.Add("(sAMAccountName=$p)") } }
    if ($or.Count -eq 0) { return $null }
    $act = if ($ActiveOnly) { '(!(userAccountControl:1.2.840.113556.1.4.803:=2))' } else { '' }
    $clause = if ($or.Count -eq 1) { $or[0] } else { '(|' + ($or -join '') + ')' }
    '(&(objectCategory=person)(objectClass=user)' + $act + $clause + ')'
}
 
# Filtre LDAP de recherche de groupes : nom ou login, description, catégorie et scope ; jamais de motif vide.
function New-GroupLdapFilter($Names, $Descs, [string]$Cat, [string]$Scope) {
    # Un critère vide (ou $null une fois passé en paramètre : @($null).Count vaut 1) ne produit JAMAIS « (name=**) » : l'AD rejette ce filtre.
    # Le nom est cherché dans le nom (cn) ET dans le login du groupe (sAMAccountName).
    $np = @(@($Names) | ForEach-Object { ConvertTo-LdapPattern "$_" } | Where-Object { $_ })
    $dp = @(@($Descs) | ForEach-Object { ConvertTo-LdapPattern "$_" } | Where-Object { $_ })
    $p = New-Object 'System.Collections.Generic.List[string]'
    $p.Add('(objectCategory=group)')
    if ($np.Count) { $p.Add('(|' + (($np | ForEach-Object { "(name=$_)(sAMAccountName=$_)" }) -join '') + ')') }
    if ($dp.Count) { $dc = ($dp | ForEach-Object { "(description=$_)" }) -join ''; $p.Add($(if ($dp.Count -eq 1) { $dc } else { "(|$dc)" })) }
    switch ($Scope) { 'Global' { $p.Add('(groupType:1.2.840.113556.1.4.803:=2)') } 'DomainLocal' { $p.Add('(groupType:1.2.840.113556.1.4.803:=4)') } 'Universal' { $p.Add('(groupType:1.2.840.113556.1.4.803:=8)') } }
    switch ($Cat) { 'Security' { $p.Add('(groupType:1.2.840.113556.1.4.803:=2147483648)') } 'Distribution' { $p.Add('(!(groupType:1.2.840.113556.1.4.803:=2147483648))') } }
    if ($p.Count -eq 1) { $p[0] } else { '(&' + ($p -join '') + ')' }
}
 
#--- Recherches -------------------------------------------------------------------------------------------
# Recherche d'utilisateurs de l'onglet Gestion des utilisateurs (ou « Charger tous » après confirmation) en tâche de
# fond ; les utilisateurs cochés sont conservés.
function Start-AdUserSearch([bool]$All) {
    $active = [bool]$ChkAdActive.IsChecked
    if ($All) {
        if ([Windows.MessageBox]::Show((Get-DlgOwner), "Charger TOUS les utilisateurs du domaine ?`nCela peut prendre du temps sur un grand annuaire.", 'Confirmation', 'YesNo', 'Question') -ne 'Yes') { return }
        $filter = '(&(objectCategory=person)(objectClass=user)' + $(if ($active) { '(!(userAccountControl:1.2.840.113556.1.4.803:=2))' } else { '' }) + ')'
        $max = 200000
    } else {
        $filter = New-UserLdapFilter (ConvertTo-TermList $TxtAdNames.Text) (ConvertTo-TermList $TxtAdEmails.Text) (ConvertTo-TermList $TxtAdDepts.Text) (ConvertTo-TermList $TxtAdLogins.Text) $active
        if (-not $filter) { Show-Msg 'Saisissez au moins un critère (nom, e-mail, département ou login).' 'Critère requis'; return }
        $max = [int]$script:Config.Ad.MaxResults
    }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $r = $res[0]
        # Les utilisateurs déjà COCHÉS sont conservés (en tête) : on peut enchaîner plusieurs recherches et cumuler la sélection
        $kept = @($script:AdUsers | Where-Object { $null -ne $_ -and $_.IsSelected })
        $have = @{}; foreach ($k in $kept) { $have["$($k.Dn)"] = $true }
        $new = @($r.Items | Where-Object { $null -ne $_ -and -not $have.ContainsKey("$($_.Dn)") })
        $script:AdUsers = Set-ListSource $LvAdUsers (@($kept) + @($new)) $script:UserPred
        $LblAdUsers.Text = "Utilisateurs : $(@($kept).Count + $new.Count) affichés$(if (@($kept).Count -gt 0) { " ($(@($kept).Count) coché(s) conservé(s))" })"
        Write-Log "Recherche utilisateurs : $(@($r.Items).Count) résultat(s)." 'OK'
        if (@($r.Items).Count -eq 0) { Write-Log 'Aucun utilisateur ne correspond aux critères (voir « Filtre LDAP » ci-dessus).' 'WARN' }
        if ($r.Truncated) { Write-Log "Résultats limités à $($script:Config.Ad.MaxResults) : affinez les critères ou utilisez « Charger tous »." 'WARN' }
        Write-Audit 'SEARCH-USERS' "$(@($r.Items).Count) résultat(s)" 'OK'
        Update-AdStats
    }
    Clear-LoadCache
    Start-AdJob 'SearchUsers' $script:WkSearchUsers @{ Filter = $filter; Max = $max } $done 'Recherche des utilisateurs...'
}
 
# Lance en tâche de fond une recherche de groupes à partir d'un filtre LDAP et affiche le résultat dans la liste
# voulue (Sink : onglet Gestion des groupes ou attribution en masse).
function Start-AdGroupSearch([string]$Filter, [string]$Sink, [int]$Max) {
    $script:JobCtx = @{ Sink = $Sink }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $r = $res[0]; $sink = $script:JobCtx.Sink
        if ($sink -eq 'Users') {
            # Attribution en masse : les groupes déjà COCHÉS sont conservés (en tête de liste) d'une recherche à l'autre.
            # On peut ainsi enchaîner plusieurs recherches, cocher des groupes différents, puis lancer « Attribuer » / « Retirer » une seule fois.
            $kept = @($script:AdGroups | Where-Object { $null -ne $_ -and $_.IsSelected })
            $have = @{}; foreach ($k in $kept) { $have["$($k.Dn)"] = $true }
            $new = @($r.Items | Where-Object { $null -ne $_ -and -not $have.ContainsKey("$($_.Dn)") })
            $script:AdGroups = Set-ListSource $LvAdGroups (@($kept) + @($new)) $null
            $LblAdGroups.Text = "Groupes : $(@($kept).Count + $new.Count) affichés ($(@($kept).Count) coché(s) conservé(s))"
        }
        else {
            $script:GrFound = Set-ListSource $LvGrFound $r.Items $script:FoundPred
            $LblGrFound.Text = "$(@($r.Items).Count) résultat(s)"; $LblGrSelected.Text = 'Sélectionné : aucun'
            $script:GrCurrent = $null; $LblGrMemName.Text = 'Aucun groupe sélectionné'; $LblGrMembers.Text = '0 membre(s)'
            $script:GrMembers = Set-ListSource $LvGrMembers @() $script:MemberPred
        }
        Write-Log "Recherche groupes : $(@($r.Items).Count) résultat(s)." 'OK'
        if (@($r.Items).Count -eq 0) { Write-Log "Aucun groupe ne correspond aux critères (voir « Filtre LDAP » ci-dessus ; le nom est cherché dans le nom et le login du groupe)." 'WARN' }
        if ($r.Truncated) { Write-Log "Résultats limités à $($script:Config.Ad.MaxResults) : affinez les critères." 'WARN' }
        Update-AdStats
    }
    $p = @{ Filter = $Filter; Max = $Max; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText }
    if ($Sink -eq 'Groups') { $p['WithCounts'] = $true }
    Start-AdJob 'SearchGroups' $script:WkSearchGroups $p $done 'Recherche des groupes...'
}
 
# Recherche de groupes de l'attribution en masse (onglet Gestion des utilisateurs) par nom, ou tous les groupes ; les
# groupes cochés sont conservés.
function Start-AdGroupSearchUsersTab([bool]$All) {
    $scope = "$($CmbAdGroupScope.SelectedItem.Content)"; if ($scope -eq 'Tous') { $scope = '' }
    $names = if ($All) { @() } else { ConvertTo-TermList $TxtAdGroupQuery.Text }
    if (-not $All -and $names.Count -eq 0) { Show-Msg 'Saisissez un nom de groupe, ou utilisez « Tout ».' 'Critère requis'; return }
    $max = if ($All) { 200000 } else { [int]$script:Config.Ad.MaxResults }
    Start-AdGroupSearch (New-GroupLdapFilter $names @() '' $scope) 'Users' $max
}
 
# Recherche de l'onglet Gestion des groupes : nom, description, catégorie et scope (ou tous les groupes).
function Start-GrSearch([bool]$All) {
    $names = ConvertTo-TermList $TxtGrName.Text; $descs = ConvertTo-TermList $TxtGrDesc.Text
    $cat = "$($CmbGrCat.SelectedItem.Content)"; if ($cat -eq 'Toutes') { $cat = '' }
    $scope = "$($CmbGrScope.SelectedItem.Content)"; if ($scope -eq 'Tous') { $scope = '' }
    if (-not $All -and $names.Count -eq 0 -and $descs.Count -eq 0 -and -not $cat -and -not $scope) { Show-Msg 'Saisissez au moins un critère (nom, description, catégorie ou scope).' 'Critère requis'; return }
    $max = if ($All) { 200000 } else { [int]$script:Config.Ad.MaxResults }
    Clear-LoadCache
    Start-AdGroupSearch (New-GroupLdapFilter $names $descs $cat $scope) 'Groups' $max
}
 
# Charge les membres du groupe sélectionné (directs ou effectifs) en tâche silencieuse avec compteur et cache ; rejoue
# la demande si une autre tâche est en cours.
function Start-GrMembersView {
    $g = $script:GrCurrent
    if ($null -eq $g) { return }
    $LblGrMemName.Text = $g.Name; $LblGrMembers.Text = 'Chargement des membres : 0 lu(s) - 0 s'
    if ($script:Job) { $script:PendingGroupView = $true; return }       # rejoué à la fin de la tâche en cours (voir Step-BgJob)
    $script:GrCtx = @{ Dn = $g.Dn }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { $LblGrMembers.Text = 'lecture impossible (voir le journal)'; return }
        $r = $res[0]
        if (-not ($sync -and $sync.Cached)) { Set-LoadCache "MB|$([int][bool]$r.Eff)|$($r.GroupDn)" $res }
        if ($null -eq $script:GrCurrent -or $script:GrCurrent.Dn -ne $r.GroupDn) { return }      # un autre groupe a été cliqué entre-temps
        $script:GrMembers = Set-ListSource $LvGrMembers $r.Items $script:MemberPred
        $el = if ($sync -and $sync.Cached) { ' - (déjà chargés, cache 90 s : Actualiser pour relire)' } elseif ($sync -and $sync.Elapsed) { " - chargés en $('{0:N1}' -f [double]$sync.Elapsed) s" } else { '' }
        $LblGrMembers.Text = "$($r.Effective) membre(s)$(if ($ChkGrEffective.IsChecked) { " dont $($r.Direct) directs" })$el"
        Write-Log "Membres de $($r.GroupName) : $($r.Effective) chargé(s)$el" 'INFO'
        $script:GrCurrent.MemberCount = "$($r.Direct)"; $LvGrFound.Items.Refresh()
    }
    $ge = @{ Dn = $g.Dn; Name = $g.Name; DnEsc = (Escape-Ldap $g.Dn) }
    $hit = Get-LoadCache "MB|$([int][bool]$ChkGrEffective.IsChecked)|$($g.Dn)"
    if ($null -ne $hit) { Reset-CachedSelection $hit[0].Items; & $done $hit $null @{ Cached = $true; Elapsed = 0 }; return }
    $tick = { param($sync, $sec) if ($null -ne $script:GrCurrent) { $LblGrMembers.Text = "Chargement des membres$(if ($sync.Phase) { ' ' + $sync.Phase }) : $('{0:N0}' -f [int]$sync.Loaded) lu(s) - $sec s" } }
    Start-AdJob 'Members' $script:WkMembers @{ Groups = @($ge); Effective = [bool]$ChkGrEffective.IsChecked } $done "Membres de $($g.Name)..." -Quiet -OnTick $tick
}
 
#--- Plans : construction, aperçu, exécution --------------------------------------------------------------
# Construit un plan d'ajout ou de retrait de membres : une opération par groupe, avec pré-contrôle « déjà membre / non
# membre » et blocage des groupes privilégiés.
function New-MembershipPlan([string]$Action, $Users, $Groups, $Map, [string]$Title) {
    $isAdd = ($Action -eq 'Add')
    $plan = New-Plan $(if ($Title) { $Title } else { "$(if ($isAdd) { 'Attribution' } else { 'Retrait' }) : $(@($Users).Count) utilisateur(s) x $(@($Groups).Count) groupe(s)" }) 'AD'
    foreach ($g in $Groups) {
        $rid = 0; if ("$($g.Sid)" -match '-(\d+)$') { $rid = [int]$Matches[1] }
        $mem = New-Object 'System.Collections.Generic.List[object]'; $skipped = 0
        foreach ($u in $Users) {
            $mo = $Map[$u.Dn]
            $has = ($mo -and (@($mo.MemberOf) -contains $g.Dn))
            if ($isAdd) {
                if ($has) { $skipped++; continue }
                if ($mo -and $rid -ne 0 -and $mo.PrimaryGroupId -eq $rid) { $skipped++; continue }
            } elseif (-not $has) { $skipped++; continue }
            $mem.Add(@{ Dn = $u.Dn; Sam = $u.Sam; Name = $u.Name })
        }
        $detail = "$($mem.Count) à traiter"
        if ($skipped -gt 0) { $detail += " ; $skipped ignoré(s) ($(if ($isAdd) { 'déjà membre / groupe principal' } else { 'non membre' }))" }
        $status = if ($mem.Count -eq 0) { 'SKIP' } elseif ($g.Privileged) { 'BLOCK' } else { 'OK' }
        if ($g.Privileged) { $detail = "GROUPE PRIVILÉGIÉ - bloqué par défaut ; $detail" }
        $plan.Ops.Add((New-PlanOp $(if ($isAdd) { 'AddMember' } else { 'RemoveMember' }) $g $mem.ToArray() $detail $status))
    }
    $plan
}
 
# Affiche la fenêtre de plan puis, selon le choix (annuler, simuler, exécuter), lance l'exécution.
function Confirm-AndRunPlan($Plan) {
    $ret = Show-PlanDialog $Plan
    if ($ret.Choice -eq 'Cancel') { Write-Audit 'PLAN' $Plan.Title 'ANNULÉ' '' $Plan.Id; Write-Log "Plan annulé : $($Plan.Title)" 'WARN'; $script:PlanAfter = $null; return }
    Start-PlanExecution $Plan ($ret.Choice -eq 'Sim')
}
 
# Opération de plan « restaurer l'ACL d'un dossier » (SDDL sauvegardé), utilisée par le rollback d'un déploiement NAS.
function New-RestoreAclOp([string]$Path, [string]$Sddl, [string]$Detail) {
    [pscustomobject]@{ Type = 'RestoreAcl'; GroupName = $Path; GroupDn = ''; Path = $Path; Sddl = $Sddl; Privileged = $false; Members = @(); Detail = $Detail; Status = 'OK'; Done = @(); Failed = @() }
}
 
# Restaure les ACL d'une liste d'opérations RestoreAcl (SDDL) ; sans écriture en simulation.
function Invoke-RestoreAclOps($Ops, [bool]$Sim) {
    foreach ($op in $Ops) {
        try {
            if (-not $Sim) { $acl = Get-Acl -LiteralPath $op.Path; $acl.SetSecurityDescriptorSddlForm($op.Sddl, 'Access'); Set-Acl -LiteralPath $op.Path -AclObject $acl -ErrorAction Stop }
            $op.Done = @($op.Path); Write-Log "ACL restaurée$(if ($Sim) { ' [SIMULATION]' }) : $($op.Path)" 'OK'
            Write-Audit 'RestoreAcl' $op.Path $(if ($Sim) { 'SIMULATION' } else { 'OK' })
        } catch { $op.Failed = @($op.Path); Write-Log "Restauration ACL impossible sur $($op.Path) : $($_.Exception.Message)" 'ERR'; Write-Audit 'RestoreAcl' $op.Path 'ERREUR' $_.Exception.Message }
    }
}
 
# Fin d'un plan : vide le cache, totalise réussites et échecs, calcule le rollback, enregistre les fichiers du plan,
# journalise et audite.
function Complete-PlanExecution($Plan, [bool]$Sim) {
    Clear-LoadCache
    $okN = 0; $koN = 0
    foreach ($op in $Plan.Ops) { if ($op.Status -eq 'OK') { $okN += @($op.Done).Count; $koN += @($op.Failed).Count } }
    $rb = @(Get-RollbackOps $Plan.Ops $true)
    $aclRb = @($Plan.Ops | Where-Object { $_.Type -eq 'RestoreAcl' })
    $summary = "$okN réussi(s), $koN échec(s)$(if ($Sim) { ' [SIMULATION]' })"
    Save-PlanFiles $Plan $rb $summary
    Write-Audit 'PLAN' $Plan.Title $(if ($Sim) { 'SIMULATION' } elseif ($koN -gt 0) { 'PARTIEL' } else { 'OK' }) $summary $Plan.Id
    Write-Log "Plan terminé : $summary" $(if ($koN -gt 0) { 'WARN' } else { 'OK' })
    Update-JournalView
    $after = $script:PlanAfter; $script:PlanAfter = $null
    if ($after) { try { & $after } catch { Write-Log $_.Exception.Message 'ERR' } }
    [void][Windows.MessageBox]::Show((Get-DlgOwner), "Plan terminé$(if ($Sim) { ' (simulation)' }).`n`n$summary`n`nScript et rollback enregistrés (onglet Journal & scripts).", 'Résultat', 'OK', $(if ($koN -gt 0) { 'Warning' } else { 'Information' }))
}
 
# Exécute un plan validé en tâche de fond (ajouts et retraits de membres par lots, restauration d'ACL), en simulation
# si demandé, puis appelle Complete-PlanExecution.
function Start-PlanExecution($Plan, [bool]$Sim) {
    $sim = ($Sim -or $script:GlobalSim -or $script:DemoMode)
    $ops = @($Plan.Ops | Where-Object { $_.Status -eq 'OK' -and $_.Type -in 'AddMember', 'RemoveMember' -and @($_.Members).Count -gt 0 })
    $acl = @($Plan.Ops | Where-Object { $_.Status -eq 'OK' -and $_.Type -eq 'RestoreAcl' })
    Write-Audit 'PLAN' $Plan.Title $(if ($sim) { 'SIMULATION-DÉBUT' } else { 'DÉBUT' }) "$($ops.Count) groupe(s), $($acl.Count) ACL" $Plan.Id
    if ($acl.Count -gt 0) { Invoke-RestoreAclOps $acl $sim }
    if ($ops.Count -eq 0) { Complete-PlanExecution $Plan $sim; return }
    $script:JobCtx = @{ Plan = $Plan; Sim = $sim; Ops = $ops }
    $done = {
        param($res, $err, $sync)
        $ctx = $script:JobCtx
        foreach ($r in @($res)) { if ($null -ne $r -and $null -ne $r.Index) { $op = $ctx.Ops[[int]$r.Index]; $op.Done = @($r.Done); $op.Failed = @($r.Failed) } }
        Complete-PlanExecution $ctx.Plan $ctx.Sim
    }
    $params = @{ Ops = $ops; Sim = $sim; Batch = [int]$script:Config.Ad.BatchSize; AuditPath = $script:AuditPath; PlanId = $Plan.Id; User = $Plan.User; HostName = $env:COMPUTERNAME }
    Start-AdJob 'ExecPlan' $script:WkExecPlan $params $done "Exécution du plan$(if ($sim) { ' (simulation)' })..."
}
 
#--- Flux : attribuer / retirer, copier les permissions, ajouter au groupe, retirer des membres ------------
# Attribue ou retire (Action) les utilisateurs cochés des groupes cochés : relit les appartenances, construit le plan
# et l'exécute après validation.
function Start-AdAssign([string]$Action) {
    $users = @($script:AdUsers | Where-Object { $_.IsSelected }); $groups = @($script:AdGroups | Where-Object { $_.IsSelected })
    if ($users.Count -eq 0 -or $groups.Count -eq 0) { Show-Msg 'Cochez au moins un utilisateur et un groupe.' 'Sélection requise'; return }
    $script:JobCtx = @{ Action = $Action; Users = $users; Groups = $groups }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $c = $script:JobCtx
        Confirm-AndRunPlan (New-MembershipPlan $c.Action $c.Users $c.Groups $res[0] '')
    }
    Start-AdJob 'MemberOf' $script:WkMemberOf @{ Dns = @($users | ForEach-Object { $_.Dn }) } $done 'Lecture des appartenances actuelles...'
}
 
# « Copier permissions » : copie les groupes directs d'un utilisateur source (saisi) vers les utilisateurs cochés,
# avec résolution exacte, plan et rollback.
function Start-AdCopyPermissions {
    $targets = @($script:AdUsers | Where-Object { $_.IsSelected })
    if ($targets.Count -eq 0) { Show-Msg 'Cochez les utilisateurs cibles (qui recevront les groupes).' 'Sélection requise'; return }
    $txt = Show-InputDialog 'Copie de permissions' "Utilisateur SOURCE (login, UPN, e-mail ou nom exact).`nSes groupes directs seront ajoutés aux $($targets.Count) utilisateur(s) cochés." $false
    if (-not $txt) { return }
    $script:JobCtx = @{ Targets = $targets }
    $s2 = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $c = $script:JobCtx
        $src = $res[0]
        if (@($src.Items).Count -ne 1) { Show-Msg "Source $($src.Status) : '$($src.Input)'. Saisissez un identifiant exact et unique (login, UPN ou e-mail)." 'Source non résolue' 'Warning'; return }
        $c.Source = $src.Items[0]
        $c.Targets = @($c.Targets | Where-Object { $_.Dn -ne $c.Source.Dn })      # la source n'est jamais sa propre cible
        if ($c.Targets.Count -eq 0) { Show-Msg 'La source ne peut pas être sa propre (et unique) cible.' 'Sélection requise'; return }
        $s3 = {
            param($res, $err, $sync)
            if ($err -or -not $res) { return }
            $c = $script:JobCtx; $d = $res[0]
            $groups = @($d.Groups | Where-Object { $_.Membership -eq 'Directe' -and $_.Sid -notmatch '-513$' })
            if ($groups.Count -eq 0) { Show-Msg "L'utilisateur source n'a aucun groupe direct à copier." 'Rien à copier' 'Information'; return }
            $c.Groups = $groups
            $s4 = {
                param($res, $err, $sync)
                if ($err -or -not $res) { return }
                $c = $script:JobCtx
                Confirm-AndRunPlan (New-MembershipPlan 'Add' $c.Targets $c.Groups $res[0] "Copie des permissions de $($c.Source.Name) vers $(@($c.Targets).Count) utilisateur(s)")
            }
            Start-AdJob 'MemberOf' $script:WkMemberOf @{ Dns = @($c.Targets | ForEach-Object { $_.Dn }) } $s4 'Lecture des appartenances des cibles...'
        }
        Start-AdJob 'UserGroups' $script:WkUserGroups @{ Users = @(@{ Dn = $c.Source.Dn; Sam = $c.Source.Sam; Name = $c.Source.Name }); DomainSid = $script:DomainSid; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText; DirectOnly = $true } $s3 'Lecture des groupes de la source...'
    }
    Start-AdJob 'Resolve' $script:WkResolve @{ Lines = @($txt.Trim()) } $s2 "Résolution de l'utilisateur source..."
}
 
#--- Panneau « Droits de l'utilisateur » : un clic sur un nom affiche ses groupes ; retrait / ajout (avec recherche de groupe) sans quitter la liste
$script:UsrCurrent = $null; $script:UsrGroups = $null; $script:UsrAvail = $null; $script:UsrCtx = @{}
 
# Charge et affiche les droits d'un utilisateur (groupes directs, principal, indirects) dans le sous-onglet « Droits
# de l'utilisateur » ; cache de 90 s.
function Show-UserDetails($U) {
    if ($null -eq $U) { return }
    if ($script:Job) { $script:PendingUser = $U; return }          # un autre travail est en cours : rejoué à sa fin (voir Step-BgJob)
    $script:UsrCurrent = $U; $script:UsrCtx = @{ Dn = $U.Dn }
    $TabAdRight.SelectedIndex = 0
    $LblUsrName.Text = "$($U.Name) ($($U.Sam))"; $LblUsrInfo.Text = 'Chargement des groupes...'; $LblUsrCount.Text = ''
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { $LblUsrInfo.Text = 'Lecture impossible (voir le journal).'; return }
        $d = $res[0]
        if (-not ($sync -and $sync.Cached)) { Set-LoadCache "UG|full|$($d.UserDn)" $res }
        if ($null -eq $script:UsrCurrent -or $script:UsrCurrent.Dn -ne $d.UserDn) { return }     # un autre utilisateur a été cliqué entre-temps
        $rank = { switch ($_.Membership) { 'Directe' { 0 } 'Principal' { 1 } default { 2 } } }
        $sorted = @($d.Groups | Sort-Object @{ Expression = $rank }, Name)
        $script:UsrGroups = Set-ListSource $LvUsrGroups $sorted $null
        $script:UsrAvail = Set-ListSource $LvUsrAvail @() $null
        $LblUsrAvail.Text = ''
        $i = $d.Info
        $LblUsrInfo.Text = "E-mail : $($i['E-mail'])   |   Service : $($i['Département'])   |   Compte actif : $($i['Compte actif'])   |   Dernière connexion : $($i['Dernière connexion'])"
        $nd = @($sorted | Where-Object { $_.Membership -eq 'Directe' }).Count; $ni = @($sorted | Where-Object { $_.Membership -eq 'Indirecte' }).Count; $np = @($sorted | Where-Object { $_.Privileged }).Count
        $LblUsrCount.Text = "$(@($sorted).Count) groupe(s) : $nd directs, $ni indirects$(if ($np -gt 0) { " - ⚠ $np privilégié(s)" })"
    }
    $hit = Get-LoadCache "UG|full|$($U.Dn)"
    if ($null -ne $hit) { Reset-CachedSelection $hit[0].Groups; & $done $hit $null @{ Cached = $true; Elapsed = 0 }; return }
    Start-AdJob 'UserGroups' $script:WkUserGroups @{ Users = @(@{ Dn = $U.Dn; Sam = $U.Sam; Name = $U.Name }); DomainSid = $script:DomainSid; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText; FastIndirect = (Get-FastIndirect) } $done "Groupes de $($U.Name)..." -Quiet
}
 
# Appartenances connues d'un utilisateur (pré-contrôle « déjà membre / non membre » du plan, sans requête AD supplémentaire)
function New-UserMap($U, $Groups) {
    $direct = @($Groups | Where-Object { $_.Membership -eq 'Directe' } | ForEach-Object { $_.Dn })
    $pg = @($Groups | Where-Object { $_.Membership -eq 'Principal' }) | Select-Object -First 1
    $rid = 0; if ($pg -and "$($pg.Sid)" -match '-(\d+)$') { $rid = [int]$Matches[1] }
    $m = @{}; $m[$U.Dn] = @{ MemberOf = $direct; PrimaryGroupId = $rid }
    $m
}
# Appartenances connues de l'utilisateur affiché, pour le pré-contrôle des plans (sans requête AD).
function Get-UsrMap { New-UserMap $script:UsrCurrent $script:UsrGroups }
 
# Retire l'utilisateur affiché des groupes directs cochés (plan avec aperçu et rollback).
function Start-UsrRemoveGroups {
    $u = $script:UsrCurrent
    if ($null -eq $u) { Show-Msg "Cliquez d'abord sur un utilisateur." 'Sélection requise'; return }
    $sel = @($script:UsrGroups | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { Show-Msg 'Cochez au moins un groupe à retirer.' 'Sélection requise'; return }
    $direct = @($sel | Where-Object { $_.Membership -eq 'Directe' })
    if ($sel.Count -gt $direct.Count) { Write-Log "$($sel.Count - $direct.Count) groupe(s) indirect(s) ou principal ignoré(s) : seuls les groupes directs se retirent ici (un groupe indirect se retire du groupe intermédiaire)." 'WARN' }
    if ($direct.Count -eq 0) { Show-Msg "Aucun groupe direct coché : rien à retirer. Un groupe indirect s'obtient via un groupe parent ; le groupe principal ne se retire pas." 'Rien à retirer' 'Information'; return }
    $script:PlanAfter = { Show-UserDetails $script:UsrCurrent }
    Confirm-AndRunPlan (New-MembershipPlan 'Remove' @($u) $direct (Get-UsrMap) "Retrait de $($direct.Count) groupe(s) pour $($u.Name)")
}
 
# Cherche des groupes par nom pour les ajouter à l'utilisateur affiché (ceux dont il est déjà membre direct sont
# masqués).
function Start-UsrGroupSearch {
    $u = $script:UsrCurrent
    if ($null -eq $u) { Show-Msg "Cliquez d'abord sur un utilisateur." 'Sélection requise'; return }
    $names = ConvertTo-TermList $TxtUsrFind.Text
    if (@($names).Count -eq 0) { Show-Msg 'Saisissez le nom (ou une partie du nom) du groupe à rechercher.' 'Critère requis'; return }
    $script:UsrCtx = @{ Dn = $u.Dn }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        if ($null -eq $script:UsrCurrent -or $script:UsrCurrent.Dn -ne $script:UsrCtx.Dn) { return }
        $r = $res[0]
        $direct = @{}; foreach ($g in $script:UsrGroups) { if ($g.Membership -eq 'Directe') { $direct[$g.Dn] = $true } }
        $items = @($r.Items | Where-Object { -not $direct.ContainsKey($_.Dn) } | Sort-Object Name)
        $script:UsrAvail = Set-ListSource $LvUsrAvail $items $null
        $LblUsrAvail.Text = "$($items.Count) groupe(s) trouvé(s)$(if ($r.Truncated) { ' (résultats plafonnés : précisez)' })"
    }
    Start-AdJob 'SearchGroups' $script:WkSearchGroups @{ Filter = (New-GroupLdapFilter $names @() '' ''); Max = [int]$script:Config.Ad.MaxResults; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText } $done 'Recherche de groupes...' -Quiet
}
 
# Ajoute l'utilisateur affiché aux groupes cochés parmi les résultats de recherche (plan avec aperçu et rollback).
function Start-UsrAddGroups {
    $u = $script:UsrCurrent
    if ($null -eq $u) { Show-Msg "Cliquez d'abord sur un utilisateur." 'Sélection requise'; return }
    $sel = @($script:UsrAvail | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { Show-Msg "Recherchez un groupe puis cochez au moins un résultat à ajouter." 'Sélection requise'; return }
    $script:PlanAfter = { Show-UserDetails $script:UsrCurrent }
    Confirm-AndRunPlan (New-MembershipPlan 'Add' @($u) $sel (Get-UsrMap) "Ajout de $($sel.Count) groupe(s) à $($u.Name)")
}
 
# « Ajouter des utilisateurs » au groupe sélectionné : saisie de logins ou de noms, résolution exacte, puis plan avec
# aperçu.
function Start-GrAddUsers {
    $g = $script:GrCurrent
    if (-not $g) { Show-Msg "Cliquez d'abord sur un groupe dans la liste." 'Sélection requise'; return }
    $txt = Show-InputDialog "Ajouter des utilisateurs à $($g.Name)" "Un utilisateur par ligne : login, UPN, e-mail ou nom exact.`nUne ligne ambiguë ou introuvable sera signalée, jamais devinée." $true
    if (-not $txt) { return }
    $lines = @($txt -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
    $script:JobCtx = @{ Group = $g }
    $s2 = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $users = Show-ResolveDialog @($res)
        if (-not $users -or @($users).Count -eq 0) { Write-Log 'Ajout annulé (aucun compte résolu retenu).' 'WARN'; return }
        $script:JobCtx.Users = @($users)
        $s3 = {
            param($res, $err, $sync)
            if ($err -or -not $res) { return }
            $c = $script:JobCtx
            $script:PlanAfter = { Start-GrMembersView }
            Confirm-AndRunPlan (New-MembershipPlan 'Add' $c.Users @($c.Group) $res[0] "Ajout de $(@($c.Users).Count) utilisateur(s) au groupe $($c.Group.Name)")
        }
        Start-AdJob 'MemberOf' $script:WkMemberOf @{ Dns = @($users | ForEach-Object { $_.Dn }) } $s3 'Lecture des appartenances...'
    }
    Start-AdJob 'Resolve' $script:WkResolve @{ Lines = $lines } $s2 'Résolution exacte des comptes...'
}
 
# Retire du groupe sélectionné les membres cochés (plan avec aperçu et rollback).
function Start-GrRemoveMembers {
    $g = $script:GrCurrent
    if (-not $g) { Show-Msg "Cliquez d'abord sur un groupe dans la liste." 'Sélection requise'; return }
    $sel = @($script:GrMembers | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { Show-Msg 'Cochez au moins un membre à retirer.' 'Sélection requise'; return }
    $direct = @($sel | Where-Object { $_.Membership -eq 'Directe' }); $skipped = $sel.Count - $direct.Count
    $plan = New-Plan "Retrait de $($direct.Count) membre(s) du groupe $($g.Name)" 'AD'
    $detail = "$($direct.Count) à retirer"; if ($skipped -gt 0) { $detail += " ; $skipped membre(s) imbriqué(s) ignoré(s) (retirez-les du groupe intermédiaire)" }
    $status = if ($direct.Count -eq 0) { 'SKIP' } elseif ($g.Privileged) { 'BLOCK' } else { 'OK' }
    $plan.Ops.Add((New-PlanOp 'RemoveMember' $g @($direct | ForEach-Object { @{ Dn = $_.Dn; Sam = $_.Sam; Name = $_.Name } }) $detail $status))
    $script:PlanAfter = { Start-GrMembersView }
    Confirm-AndRunPlan $plan
}
 
# Bouton « Gérer les droits » : ouvre la fenêtre de gestion des droits de l'utilisateur coché (un seul).
function Start-AdManage {
    $u = @($script:AdUsers | Where-Object { $_.IsSelected }) | Select-Object -First 1
    if ($null -eq $u) { Show-Msg 'Cochez un utilisateur.' 'Sélection requise'; return }
    Open-UserManager $u
}
 
#--- Audit utilisateur et exports XLSX ---------------------------------------------------------------------
# Bouton « Audit utilisateur » : charge les groupes (directs, principal, indirects) et l'état du compte de
# l'utilisateur coché, puis ouvre la fenêtre d'audit.
function Start-AdAudit {
    $u = @($script:AdUsers | Where-Object { $_.IsSelected }) | Select-Object -First 1
    if (-not $u) { return }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        Write-Audit 'AUDIT-USER' $res[0].UserName 'OK' "$(@($res[0].Groups).Count) groupe(s) (effectifs)"
        Show-UserAuditDialog $res[0]
    }
    Start-AdJob 'UserGroups' $script:WkUserGroups @{ Users = @(@{ Dn = $u.Dn; Sam = $u.Sam; Name = $u.Name }); DomainSid = $script:DomainSid; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText; FastIndirect = (Get-FastIndirect) } $done "Audit de $($u.Name)..."
}
 
# Feuilles du classeur d'export des groupes d'utilisateurs : une feuille par utilisateur, plus une synthèse des
# groupes distincts quand il y en a plusieurs.
function New-UserGroupsSheets($Data) {
    $sheets = New-Object 'System.Collections.Generic.List[object]'
    $hdr = @('Utilisateur', 'Login', 'Groupe', 'Scope', 'Catégorie', 'Appartenance', 'Privilégié', 'Description', 'DN')
    if (@($Data).Count -gt 1) {
        $all = @{}; foreach ($d in $Data) { foreach ($g in $d.Groups) { if (-not $all.ContainsKey($g.Dn)) { $all[$g.Dn] = $g } } }
        $h2 = @('Groupe', 'Privilégié') + @($Data | ForEach-Object { $_.Sam })
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($g in ($all.Values | Sort-Object Name)) {
            $r = @($g.Name, $(if ($g.Privileged) { 'Oui' } else { '' }))
            foreach ($d in $Data) { $m = @($d.Groups | Where-Object { $_.Dn -eq $g.Dn }) | Select-Object -First 1; $r += $(if ($m) { $m.Membership } else { '' }) }
            $rows.Add($r)
        }
        $sheets.Add(@{ Name = 'Synthèse'; Headers = $h2; Rows = $rows.ToArray() })
    }
    foreach ($d in $Data) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($g in ($d.Groups | Sort-Object Name)) { $rows.Add(@($d.UserName, $d.Sam, $g.Name, $g.Scope, $g.Category, $g.Membership, $(if ($g.Privileged) { 'Oui' } else { 'Non' }), $g.Description, $g.Dn)) }
        $sheets.Add(@{ Name = $d.Sam; Headers = $hdr; Rows = $rows.ToArray() })
    }
    $sheets.ToArray()
}
 
# Exporte en XLSX les groupes de chaque utilisateur coché (lecture en tâche de fond), avec message de confirmation.
function Start-ExportUserGroups {
    $users = @($script:AdUsers | Where-Object { $_.IsSelected })
    if ($users.Count -eq 0) { return }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        try {
            $f = Get-ReportPath 'Groupes_utilisateurs' 'xlsx'
            Export-Xlsx $f @(New-UserGroupsSheets @($res))
            Write-Log "Export XLSX (groupes de $(@($res).Count) utilisateur(s)) : $f" 'OK'
            Write-Audit 'EXPORT' $f 'OK' "groupes de $(@($res).Count) utilisateur(s)"
            $tot = 0; foreach ($r in @($res)) { $tot += @($r.Groups).Count }
            Show-ExportResult $f @("Utilisateurs exportés : $(@($res).Count)", "Appartenances exportées : $tot groupe(s) au total")
        } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR'; Show-Msg "L'export a échoué :`n$($_.Exception.Message)" 'Export impossible' 'Error' }
    }
    Start-AdJob 'UserGroups' $script:WkUserGroups @{ Users = @($users | ForEach-Object { @{ Dn = $_.Dn; Sam = $_.Sam; Name = $_.Name } }); DomainSid = $script:DomainSid; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText; FastIndirect = (Get-FastIndirect) } $done 'Export des groupes...'
}
 
# Exporte en XLSX les membres des groupes cochés (ou du groupe affiché) : une feuille par groupe + une synthèse ;
# message de confirmation avec l'emplacement du fichier.
function Start-ExportGroupMembers {
    $groups = @($script:GrFound | Where-Object { $_.IsSelected })
    if ($groups.Count -eq 0 -and $script:GrCurrent) { $groups = @($script:GrCurrent) }
    if ($groups.Count -eq 0) { Show-Msg "Cochez un ou plusieurs groupes, ou cliquez sur un groupe." 'Sélection requise'; return }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { Show-Msg "L'export des membres n'a pas pu être réalisé (lecture de l'AD impossible, voir le journal)." 'Export impossible' 'Error'; return }
        try {
            $hdr = @('Groupe', 'Nom', 'Login', 'E-mail', 'Département', 'Titre', 'Actif', 'Type', 'Appartenance', 'Dernière connexion', 'DN')
            $sheets = New-Object 'System.Collections.Generic.List[object]'
            $syn = New-Object 'System.Collections.Generic.List[object]'
            foreach ($r in @($res)) {
                $rows = New-Object 'System.Collections.Generic.List[object]'
                foreach ($m in ($r.Items | Sort-Object Name)) { $rows.Add(@($r.GroupName, $m.Name, $m.Sam, $m.Email, $m.Department, $m.Title, $(if ($m.Enabled) { 'Oui' } else { 'Non' }), $m.ObjectType, $m.Membership, $m.LastLogon, $m.Dn)) }
                $sheets.Add(@{ Name = $r.GroupName; Headers = $hdr; Rows = $rows.ToArray() })
                $it = @($r.Items)
                $syn.Add(@($r.GroupName, [int]$r.Direct, [int]$r.Effective, [int]@($it | Where-Object { -not $_.Enabled }).Count, [int]@($it | Where-Object { $_.ObjectType -eq 'Utilisateur' }).Count, [int]@($it | Where-Object { $_.ObjectType -eq 'Groupe' }).Count, [int]@($it | Where-Object { $_.ObjectType -eq 'Ordinateur' }).Count))
            }
            $all = @(@{ Name = 'Synthèse'; Headers = @('Groupe', 'Membres directs', 'Membres effectifs', 'Comptes désactivés', 'Utilisateurs', 'Groupes imbriqués', 'Ordinateurs'); Rows = $syn.ToArray() }) + $sheets.ToArray()
            $f = Get-ReportPath 'Membres_groupes' 'xlsx'
            Export-Xlsx $f $all
            Write-Log "Export XLSX (membres de $(@($res).Count) groupe(s)) : $f" 'OK'
            Write-Audit 'EXPORT' $f 'OK' "membres de $(@($res).Count) groupe(s)"
            $tot = 0; $dis = 0
            foreach ($r in @($res)) { $tot += @($r.Items).Count; $dis += @($r.Items | Where-Object { -not $_.Enabled }).Count }
            $det = @("Groupes exportés : $(@($res).Count)", "Membres exportés : $tot$(if ($dis -gt 0) { " (dont $dis compte(s) désactivé(s))" })")
            $det += @($res | Select-Object -First 8 | ForEach-Object { "$($_.GroupName) : $(@($_.Items).Count) membre(s)" })
            if (@($res).Count -gt 8) { $det += "... et $(@($res).Count - 8) autre(s) groupe(s) (voir la feuille Synthèse)" }
            if ($sync -and $sync.Elapsed) { $det += "Durée de la lecture : $('{0:N1}' -f [double]$sync.Elapsed) s" }
            Show-ExportResult $f $det
        } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR'; Show-Msg "L'export des membres a échoué :`n$($_.Exception.Message)" 'Export impossible' 'Error' }
    }
    $gp = @($groups | ForEach-Object { @{ Dn = $_.Dn; Name = $_.Name; DnEsc = (Escape-Ldap $_.Dn) } })
    Start-AdJob 'Members' $script:WkMembers @{ Groups = $gp; Effective = [bool]$ChkGrEffective.IsChecked } $done 'Export des membres...'
}
 
# Exporte en XLSX et CSV la liste des utilisateurs cochés (nom, login, e-mail, service, fonction, état).
function Export-SelectedUsers {
    $sel = @($script:AdUsers | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { return }
    try {
        $rows = @($sel | ForEach-Object { , @($_.Name, $_.Sam, $_.Email, $_.Department, $_.Title, $(if ($_.Enabled) { 'Oui' } else { 'Non' }), $_.LastLogon, $_.Dn) })
        $hdr = @('Nom', 'Login', 'E-mail', 'Département', 'Titre', 'Actif', 'Dernière connexion', 'DN')
        $f = Get-ReportPath 'Utilisateurs' 'xlsx'
        Export-Xlsx $f @(@{ Name = 'Utilisateurs'; Headers = $hdr; Rows = $rows })
        $sel | Select-Object Name, Sam, Email, Department, Title, Enabled, LastLogon, Dn | Export-Csv -LiteralPath ([IO.Path]::ChangeExtension($f, 'csv')) -NoTypeInformation -Delimiter ';' -Encoding UTF8
        Write-Log "Export de $($sel.Count) utilisateur(s) : $f (+ CSV)" 'OK'; Write-Audit 'EXPORT' $f 'OK' "$($sel.Count) utilisateur(s)"
        Show-ExportResult $f @("Utilisateurs exportés : $($sel.Count)", 'Formats : XLSX + CSV (même nom de fichier)')
    } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR'; Show-Msg "L'export a échoué :`n$($_.Exception.Message)" 'Export impossible' 'Error' }
}
 
# Envoie les utilisateurs cochés vers l'action « Attribuer un accès » de Gestion NAS (sélection fusionnée,
# appartenances rafraîchies).
function Send-UsersToNasTab {
    $sel = @($script:AdUsers | Where-Object { $_.IsSelected })
    foreach ($u in $sel) {
        $k = $u.Sam.ToLower()
        if (-not $script:Selected.Contains($k)) {
            $n = New-Object NasUserItem -Property @{ Name = $u.Name; Sam = $u.Sam; Dept = $u.Department }
            $n.IsSelected = $true; $script:Selected[$k] = $n
        }
    }
    Update-UserList; Update-ScriptPreview; Update-Memberships
    $TabMain.SelectedIndex = 0; $TabNas.SelectedIndex = 0       # Gestion NAS > Attribuer un accès
    Write-Log "$($sel.Count) utilisateur(s) transmis à Gestion NAS > Attribuer un accès." 'INFO'
}
 
#--- Accès NAS : ACL réelle -> groupes -> membres effectifs -------------------------------------------------
# Texte lisible de la portée d'une règle NTFS (héritage et propagation) : ce dossier, sous-dossiers et fichiers, etc.
function Get-AppliesText($Inh, $Prop) {
    $i = [int]$Inh; $p = [int]$Prop
    if ($i -eq 0) { return 'Ce dossier' }
    if ($p -band 2) { return 'Sous-dossiers et fichiers' }
    'Dossier, sous-dossiers, fichiers'
}
# Texte lisible d'un masque de droits NTFS : Contrôle total, Modification, Lecture, sinon le détail des droits.
function Get-RightsText($R) {
    $v = [int]$R
    if (($v -band 0x1F01FF) -eq 0x1F01FF) { return 'Contrôle total' }
    if ($v -eq [int][Security.AccessControl.FileSystemRights]::Modify) { return 'Modification' }
    if ($v -eq [int][Security.AccessControl.FileSystemRights]::ReadAndExecute) { return 'Lecture' }
    "$R"
}
 
# ---- Audit NTFS : interface ----
$script:NtfsRows = @(); $script:NtfsDisplay = @(); $script:NtfsSyn = @(); $script:NtfsErr = @(); $script:NtfsStats = $null
$script:NtfsFilterTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:NtfsFilterTimer.Interval = [TimeSpan]::FromMilliseconds(300)

# Applique les filtres (dossier, groupe, utilisateur) aux résultats de l'audit d'un dossier et met à jour la grille et
# le libellé de synthèse.
function Update-NtfsView {
    $ff = $FilterNtfsFolder.Text.Trim(); $fg = $FilterNtfsGroup.Text.Trim(); $fu = $FilterNtfsUser.Text.Trim()
    $coll = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
    foreach ($r in @($script:NtfsDisplay)) {
        if ($null -eq $r) { continue }
        if (($ff -eq '' -or $r.Dossier -like "*$ff*") -and ($fg -eq '' -or $r.AccesVia -like "*$fg*") -and ($fu -eq '' -or $r.NomComplet -like "*$fu*" -or $r.Utilisateur -like "*$fu*")) { [void]$coll.Add($r) }
    }
    $DgNtfs.ItemsSource = $coll
    if ($script:NtfsStats) {
        $s = $script:NtfsStats
        $LblNtfsStats.Text = "$($coll.Count) ligne(s) affichée(s) sur $(@($script:NtfsRows).Count)  |  $($s.Dossiers) dossier(s), $($s.Utilisateurs) utilisateur(s), $($s.Groupes) groupe(s) développé(s), $($s.ACE) ACE, $($s.Erreurs) erreur(s)  |  durée $($s.Duree)"
    }
}

# Efface les résultats de l'audit d'un dossier, les filtres et l'état du bouton d'export.
function Clear-NtfsAudit {
    $script:NtfsRows = @(); $script:NtfsDisplay = @(); $script:NtfsSyn = @(); $script:NtfsErr = @(); $script:NtfsStats = $null
    $FilterNtfsFolder.Text = ''; $FilterNtfsGroup.Text = ''; $FilterNtfsUser.Text = ''
    $DgNtfs.ItemsSource = $null; $BtnNtfsExport.IsEnabled = $false; $LblNtfsStats.Text = 'Aucun audit exécuté.'
}

# Chemin saisi -> chemin normalisé et validé : réseau \\serveur\partage[\dossier] ou local X:\dossier. Retourne @{ Ok; Path; Server; Share; Error }.
function ConvertTo-AuditPath([string]$Raw) {
    $p = "$Raw".Trim().Trim('"').Trim().Replace('/', '\')
    if (-not $p) { return @{ Ok = $false; Error = "Saisissez le chemin à auditer : chemin réseau \\serveur\partage[\dossier] ou chemin local (D:\Partage)." } }
    if ($p -match '^\\\\([^\\]+)\\([^\\]+)(\\.*)?$') { return @{ Ok = $true; Path = $p.TrimEnd('\'); Server = $Matches[1]; Share = $Matches[2]; Error = $null } }
    if ($p -match '^\\\\[^\\]*\\?$') { return @{ Ok = $false; Error = "Chemin réseau incomplet : indiquez aussi le nom du partage (\\serveur\partage)." } }
    if ($p -match '^[A-Za-z]:\\') { return @{ Ok = $true; Path = $(if ($p.Length -gt 3) { $p.TrimEnd('\') } else { $p }); Server = $null; Share = $null; Error = $null } }
    return @{ Ok = $false; Error = "Chemin non reconnu : $p`nFormat attendu : \\serveur\partage[\dossier] ou D:\dossier." }
}

# Historique des 10 derniers chemins audités (liste déroulante, enregistrée dans config.json)
function Add-NtfsRecentPath([string]$Path) {
    $list = @(@($Path) + @($script:Config.Ad.RecentAuditPaths | Where-Object { $_ -and $_ -ne $Path }) | Select-Object -First 10)
    $script:Config.Ad.RecentAuditPaths = $list
    $cur = $CmbNtfsRoot.Text; $CmbNtfsRoot.ItemsSource = $list; $CmbNtfsRoot.Text = $cur
    Save-Config
}

# Test d'accès sans modification : serveur joignable, dossier lisible, ACL lisible
function Test-NtfsPath {
    $c = ConvertTo-AuditPath $CmbNtfsRoot.Text
    if (-not $c.Ok) { Show-Msg $c.Error 'Chemin à auditer' 'Warning'; return }
    $lines = @()
    if ($c.Server) {
        if (-not (Test-TcpPort $c.Server 445)) { Show-Msg "Serveur injoignable (TCP 445) : $($c.Server)`nVérifiez le nom (DNS), le pare-feu et que le serveur de fichiers est démarré." 'Serveur injoignable' 'Error'; return }
        $lines += "Serveur joignable en SMB (TCP 445) : $($c.Server)"
    }
    if (-not (Test-Path -LiteralPath $c.Path -PathType Container)) { Show-Msg "Chemin introuvable ou accès refusé : $($c.Path)`nVérifiez le nom du partage et vos droits d'accès." 'Chemin inaccessible' 'Error'; return }
    $lines += "Dossier lisible : $($c.Path)"
    try { $n = @((Get-Item -LiteralPath $c.Path).GetAccessControl('Access').GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier])).Count; $lines += "ACL lisible : $n entrée(s) sur le dossier racine" }
    catch { $lines += "⚠ ACL illisible : $($_.Exception.Message) (le droit « Lecture des autorisations » est nécessaire)" }
    try { $lines += "Sous-dossiers directs : $(@(Get-ChildItem -LiteralPath $c.Path -Directory -ErrorAction Stop | Select-Object -First 1000).Count)" }
    catch { $lines += "⚠ Sous-dossiers illisibles : $($_.Exception.Message)" }
    $CmbNtfsRoot.Text = $c.Path
    Show-Msg ($lines -join "`n") 'Test d''accès' 'Information'
}

# Bouton « Lancer l'audit » (Auditer un dossier) : valide le chemin, teste le serveur (SMB 445), mémorise le chemin et
# lance l'audit NTFS en tâche de fond ; affiche les résultats à la fin.
function Start-NtfsAudit {
    $c = ConvertTo-AuditPath $CmbNtfsRoot.Text
    if (-not $c.Ok) { Show-Msg $c.Error 'Chemin à auditer' 'Warning'; return }
    $root = $c.Path
    if ($script:DemoMode) { Write-Log "Mode démo : l'audit NTFS lit de vrais dossiers et l'AD, il n'est pas disponible." 'WARN'; Show-Msg "Mode démo : l'audit NTFS nécessite l'accès réel au dossier et à l'annuaire." 'Mode démo' 'Information'; return }
    if ($c.Server -and -not (Test-TcpPort $c.Server 445)) { Show-Msg "Serveur injoignable (TCP 445) : $($c.Server)`nVérifiez le nom (DNS), le pare-feu et que le serveur de fichiers est démarré." 'Serveur injoignable' 'Error'; return }
    $CmbNtfsRoot.Text = $root; Add-NtfsRecentPath $root
    $depth = [Math]::Max(0, [int]$CmbNtfsDepth.SelectedIndex)
    $scope = switch ($CmbNtfsScope.SelectedIndex) { 0 { 'Ordinaire' } 1 { 'OrdinaireEtTechnique' } default { 'Tous' } }
    $p = @{ RootPath = $root; Depth = $depth; IncludeInherited = [bool]$ChkNtfsInherit.IsChecked; SkipBuiltin = [bool]$ChkNtfsSkipBuiltin.IsChecked; UserScope = $scope; LargeGroupThreshold = 5000 }
    $srv = $TxtNtfsServer.Text.Trim(); if ($srv) { $p['Server'] = $srv }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { Write-Audit 'NTFS-AUDIT' $script:NtfsRootRun 'ECHEC' "$err"; return }
        $r = @($res | Where-Object { $_ -is [hashtable] }) | Select-Object -Last 1
        if ($null -eq $r) { return }
        if ($r.Cancelled) { Write-Log "Audit NTFS annulé : aucun résultat conservé." 'WARN'; Write-Audit 'NTFS-AUDIT' $script:NtfsRootRun 'ANNULE'; return }
        $script:NtfsRows = @($r.Rows); $script:NtfsSyn = @($r.Synthese); $script:NtfsErr = @($r.Errors); $script:NtfsStats = $r.Stats
        $script:NtfsDisplay = @($script:NtfsRows | Select-Object -First 50000)
        if (@($script:NtfsRows).Count -gt 50000) { Write-Log "Affichage limité aux 50 000 premières lignes pour protéger l'interface : l'export XLSX contient l'intégralité ($(@($script:NtfsRows).Count))." 'WARN' }
        $FilterNtfsFolder.Text = ''; $FilterNtfsGroup.Text = ''; $FilterNtfsUser.Text = ''
        Update-NtfsView
        $BtnNtfsExport.IsEnabled = ((@($script:NtfsRows).Count + @($script:NtfsErr).Count) -gt 0)
        Write-Audit 'NTFS-AUDIT' $script:NtfsRootRun 'OK' "$($r.Stats.Dossiers) dossier(s), $($r.Stats.Utilisateurs) utilisateur(s), $($r.Stats.Lignes) ligne(s), $($r.Stats.Erreurs) erreur(s)"
        if (@($script:NtfsRows).Count -eq 0) { Write-Log "Audit NTFS : aucune permission utilisateur résolue (voir le détail des erreurs dans l'export, ou élargissez « Comptes à conserver »)." 'WARN' }
    }
    $script:NtfsRootRun = $root
    Write-Audit 'NTFS-AUDIT' $root 'DEBUT' "N$depth, hérité=$($p.IncludeInherited), comptes=$scope"
    Start-AdJob 'NtfsAudit' $script:WkNtfsAudit $p $done "Audit NTFS de $root..."
}

# Exporte les résultats de l'audit d'un dossier en XLSX (feuilles Permissions, Synthèse, Erreurs) dans le dossier
# d'export, avec message de confirmation.
function Export-NtfsAudit {
    if ((@($script:NtfsRows).Count + @($script:NtfsErr).Count) -eq 0) { return }
    try {
        $perm = @($script:NtfsRows | ForEach-Object { , @($_.'Nom complet', $_.Dossier, $_.'Acces via', $_.Lecture, $_.Ecriture, $_.Modification, $_.Suppression, $_.'Controle total', $_.'Deny detecte', $_.'Deny via', $_.'Acces effectif') })
        $syn = @($script:NtfsSyn | ForEach-Object { , @($_.'Nom complet', $_.'Nb dossiers', $_.Lecture, $_.Ecriture, $_.Modification, $_.Suppression, $_.'Controle total', $_.'Deny detecte') })
        $errs = @($script:NtfsErr | ForEach-Object { , @($_.Type, $_.Detail, $_.Erreur) })
        $sheets = @(
            @{ Name = 'Permissions'; Headers = @('Nom complet', 'Dossier', 'Accès via', 'Lecture', 'Écriture', 'Modification', 'Suppression', 'Contrôle total', 'Deny détecté', 'Deny via', 'Accès effectif'); Rows = $perm }
            @{ Name = 'Synthèse'; Headers = @('Nom complet', 'Nb dossiers', 'Lecture', 'Écriture', 'Modification', 'Suppression', 'Contrôle total', 'Deny détecté'); Rows = $syn }
            $(if ($errs.Count -gt 0) { @{ Name = 'Erreurs'; Headers = @('Type', 'Détail', 'Erreur'); Rows = $errs } } else { @{ Name = 'Erreurs'; Headers = @('Info'); Rows = @(, @('Aucune erreur rencontrée.')) } })
        )
        $cp = ConvertTo-AuditPath "$($script:NtfsStats.Racine)"
        $tag = if ($cp.Ok -and $cp.Server) { "$($cp.Server)_$($cp.Share)" } else { ("$($script:NtfsStats.Racine)" -replace '^[A-Za-z]:\\?', '$0') }
        $tag = ($tag -replace '[^\w\.-]', '_').Trim('_'); if ($tag.Length -gt 40) { $tag = $tag.Substring(0, 40) }
        $f = Get-ReportPath $(if ($tag) { "Audit_NTFS_$tag" } else { 'Audit_NTFS' }) 'xlsx'
        Export-Xlsx $f $sheets
        Write-Log "Export audit NTFS : $f" 'OK'; Write-Audit 'EXPORT' $f 'OK' "audit NTFS $($script:NtfsStats.Racine)"
        $s = $script:NtfsStats
        Show-ExportResult $f @("Chemin audité : $($s.Racine) (profondeur N$($s.Profondeur))", "Dossiers analysés : $($s.Dossiers)", "Lignes de permissions : $(@($script:NtfsRows).Count)", "Utilisateurs distincts : $($s.Utilisateurs)", "Erreurs : $($s.Erreurs)", "Durée de l'audit : $($s.Duree)")
    } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR'; Show-Msg "L'export a échoué :`n$($_.Exception.Message)" 'Export impossible' 'Error' }
}

# Bouton « Analyser » (Auditer les accès) : lit les ACL réelles du NAS cible, résout groupes et membres effectifs et
# affiche qui a accès à quoi (lecture seule).
function Start-NasAccess {
    $plan = Get-NasPlan
    if ($plan.Error) { Show-Msg $plan.Error 'Paramètres incomplets'; return }
    $T = $plan.Target
    if ($script:DemoMode) { Write-Log "Mode démo : l'analyse d'accès nécessite l'accès réel au NAS." 'WARN'; return }
    if (-not $T.IsLocal -and -not (Test-TcpPort $T.Server 445)) { Show-Msg "Serveur injoignable (TCP 445) : $($T.Server)" 'Serveur injoignable' 'Error'; return }
    $script:DirCache = @{}
    $base = @('S-1-5-18', 'S-1-5-32-544'); $da = Get-DomainAdminsSid; if ($da) { $base += $da.Value }
    $acl = New-Object 'System.Collections.Generic.List[object]'
    foreach ($e in (Get-NasAclModel)) {
        $p = @($e.Names | ForEach-Object { Resolve-NasPath $T.WorkPath $_ } | Where-Object { $_.Exists } | ForEach-Object { $_.Path }) | Select-Object -First 1
        if (-not $p) { continue }
        try {
            foreach ($r in @((Get-Acl -LiteralPath $p).GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))) {
                if ($r.AccessControlType -ne 'Allow' -or $base -contains $r.IdentityReference.Value) { continue }
                $acl.Add(@{ Folder = $e.Key; Sid = $r.IdentityReference.Value; Rights = (Get-RightsText $r.FileSystemRights); Applies = (Get-AppliesText $r.InheritanceFlags $r.PropagationFlags) })
            }
        } catch { Write-Log "Lecture ACL impossible sur $p : $($_.Exception.Message)" 'WARN' }
    }
    if ($acl.Count -eq 0) { Write-Log 'Aucune règle explicite (hors administrateurs) trouvée sur les dossiers du modèle.' 'WARN'; return }
    $script:JobCtx = @{ Acl = $acl.ToArray(); Target = $T }
    $done = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $map = $res[0]; $c = $script:JobCtx
        $rows = New-Object 'System.Collections.Generic.List[object]'; $users = @{}
        foreach ($a in $c.Acl) {
            $info = $map[$a.Sid]
            $name = if ($info) { $info.Name } else { $a.Sid }
            if ($info -and @($info.Users).Count -gt 0) {
                foreach ($u in $info.Users) {
                    $users[$u.Sam] = $true
                    $rows.Add((New-Object NasAccessRow -Property @{ Folder = $a.Folder; Principal = "$name ($($info.Type))"; Rights = $a.Rights; Applies = $a.Applies; User = $u.Name; Login = $u.Sam; Active = $(if ($u.Enabled) { 'Oui' } else { 'Non' }); Email = $u.Email }))
                }
            } else {
                $rows.Add((New-Object NasAccessRow -Property @{ Folder = $a.Folder; Principal = "$name ($(if ($info) { $info.Type } else { 'Inconnu' }))"; Rights = $a.Rights; Applies = $a.Applies; User = '(aucun membre / compte introuvable)'; Login = ''; Active = ''; Email = '' }))
            }
        }
        $script:AccRows = $rows.ToArray()
        $GridAccess.ItemsSource = $script:AccRows
        $LblAccSummary.Text = "\\$($c.Target.Server)\$($c.Target.Root) : $(@($c.Acl).Count) règle(s), $($users.Count) utilisateur(s) distinct(s) avec accès."
        $BtnAccExport.IsEnabled = $true
        Write-Log "Analyse d'accès : $($users.Count) utilisateur(s) distinct(s), $(@($c.Acl).Count) règle(s)." 'OK'
        Write-Audit 'NAS-ACCESS' "\\$($c.Target.Server)\$($c.Target.Root)" 'OK' "$($users.Count) utilisateurs"
    }
    Start-AdJob 'NasAccess' $script:WkNasAccess @{ Sids = @($acl | ForEach-Object { $_.Sid } | Select-Object -Unique) } $done "Expansion des groupes de l'ACL..."
}
 
# Exporte en XLSX le résultat de l'analyse d'accès du NAS (détail par dossier et synthèse), avec message de
# confirmation.
function Export-NasAccess {
    if (@($script:AccRows).Count -eq 0) { return }
    try {
        $rows = @($script:AccRows | ForEach-Object { , @($_.Folder, $_.Principal, $_.Rights, $_.Applies, $_.User, $_.Login, $_.Active, $_.Email) })
        $syn = @($script:AccRows | Group-Object Folder | ForEach-Object { , @($_.Name, @($_.Group | Select-Object -ExpandProperty Principal -Unique).Count, @($_.Group | Where-Object { $_.Login } | Select-Object -ExpandProperty Login -Unique).Count) })
        $f = Get-ReportPath 'Acces_NAS' 'xlsx'
        Export-Xlsx $f @(@{ Name = 'Synthèse'; Headers = @('Dossier', 'Groupes / comptes', 'Utilisateurs distincts'); Rows = $syn }, @{ Name = 'Détail'; Headers = @('Dossier', 'Groupe / compte', 'Droits', "S'applique à", 'Utilisateur', 'Login', 'Actif', 'E-mail'); Rows = $rows })
        Write-Log "Export accès NAS : $f" 'OK'; Write-Audit 'EXPORT' $f 'OK' 'accès NAS'
        Show-ExportResult $f @("Lignes d'accès exportées : $(@($script:AccRows).Count)", "Dossiers : $(@($syn).Count)")
    } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR'; Show-Msg "L'export a échoué :`n$($_.Exception.Message)" 'Export impossible' 'Error' }
}
 
#--- Journal & scripts -------------------------------------------------------------------------------------
# Affiche dans la grille le journal d'audit d'un jour (fichier audit_AAAAMMJJ.jsonl), filtré par le texte saisi.
function Update-JournalView {
    if (-not $GridJournal) { return }
    $d = if ($DpJournal.SelectedDate) { $DpJournal.SelectedDate } else { Get-Date }
    $f = Join-Path $script:AppDir ('audit_{0:yyyyMMdd}.jsonl' -f $d)
    $t = $TxtJrFilter.Text.Trim()
    $rows = New-Object 'System.Collections.Generic.List[object]'
    if (Test-Path -LiteralPath $f) {
        foreach ($line in [IO.File]::ReadAllLines($f, [Text.Encoding]::UTF8)) {
            if (-not $line.Trim()) { continue }
            try {
                $o = $line | ConvertFrom-Json
                $row = New-Object NasAuditRow -Property @{ Time = ([DateTime]::Parse($o.ts)).ToString('HH:mm:ss'); User = "$($o.user)"; Op = "$($o.op)"; Target = "$($o.target)"; Result = "$($o.result)"; Detail = "$($o.detail)"; PlanId = "$($o.planId)" }
                if ($t -and -not ((Test-Contains $row.Op $t) -or (Test-Contains $row.Target $t) -or (Test-Contains $row.Result $t) -or (Test-Contains $row.User $t) -or (Test-Contains $row.Detail $t))) { continue }
                $rows.Add($row)
            } catch { }
        }
    }
    $GridJournal.ItemsSource = $rows.ToArray()
    $plans = @()
    if (Test-Path -LiteralPath $script:PlanDir) {
        foreach ($p in (Get-ChildItem -LiteralPath $script:PlanDir -Filter 'plan_*.json' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 80)) {
            try { $j = Get-Content -LiteralPath $p.FullName -Raw -Encoding UTF8 | ConvertFrom-Json; $plans += ('{0} | {1} | {2} | {3}' -f $j.id, $j.kind, $j.result, $j.title) } catch { }
        }
    }
    $LbPlans.ItemsSource = $plans
}
 
# Identifiant du plan sélectionné dans la liste des plans du journal.
function Get-SelectedPlanId { $s = "$($LbPlans.SelectedItem)"; if ($s) { ($s -split ' \| ')[0] } }
 
# Annule le plan sélectionné : relit sa description JSON, construit le plan inverse (rollback, ACL d'avant déploiement
# comprises) et le soumet à confirmation ; message s'il n'y a rien à annuler.
function Start-PlanRollback {
    $id = Get-SelectedPlanId
    if (-not $id) { Show-Msg 'Sélectionnez un plan dans la liste.' 'Sélection requise'; return }
    try {
        $j = Get-Content -LiteralPath (Join-Path $script:PlanDir "plan_$id.json") -Raw -Encoding UTF8 | ConvertFrom-Json
        $plan = New-Plan "Rollback du plan $id : $($j.title)" "$($j.kind)"
        foreach ($o in @($j.rollback)) {
            if ($o.Type -eq 'RestoreAcl') { $plan.Ops.Add((New-RestoreAclOp $o.Path $o.Sddl 'état avant déploiement')) }
            else {
                $g = @{ Name = $o.GroupName; Dn = $o.GroupDn; Privileged = [bool]$o.Privileged }
                $plan.Ops.Add((New-PlanOp $o.Type $g @($o.Members | ForEach-Object { @{ Dn = $_.Dn; Sam = $_.Sam; Name = $_.Name } }) 'rollback' $(if ($o.Privileged) { 'BLOCK' } else { 'OK' })))
            }
        }
        if ($plan.Ops.Count -eq 0) { Show-Msg "Ce plan n'a aucune modification à annuler (rien n'a été changé, ou simulation)." 'Rien à annuler' 'Information'; return }
        Write-Audit 'ROLLBACK' $id 'DEMANDE' $j.title $plan.Id
        Confirm-AndRunPlan $plan
    } catch { Write-Log "Rollback impossible : $($_.Exception.Message)" 'ERR' }
}
 
#--- Plan de déploiement NAS (aperçu J1) ---------------------------------------------------------------------
# Construit le plan d'aperçu d'un déploiement NAS (opérations prévues, statuts, scripts) pour la fenêtre de plan.
function New-NasPlanView($P) {
    $T = $P.Target
    $plan = New-Plan "Déploiement NAS $($T.Root) sur $($T.Server) ($($P.Mode))" 'NAS'
    $plan.Server = $T.Server
    $add = { param($type, $name, $count, $detail, $status, $script) $plan.Ops.Add([pscustomobject]@{ Type = $type; GroupName = $name; GroupDn = ''; Privileged = $false; Members = @(1..$count | Where-Object { $count -gt 0 }); Detail = $detail; Status = $status; Done = @(); Failed = @(); Script = $script }) }
    $script:DirCache = @{}
    if ($P.DoTree) {
        $missing = New-Object 'System.Collections.Generic.List[string]'; $exist = 0
        foreach ($rel in (@('') + @($P.Tree))) { $rp = Resolve-NasPath $T.WorkPath $rel; if ($rp.Exists) { $exist++ } else { $missing.Add($rp.Path) } }
        $sc = ($missing | ForEach-Object { "New-Item -ItemType Directory -Force -Path $(ConvertTo-PsLiteral $_) | Out-Null" }) -join "`r`n"
        & $add 'Arborescence' "$($T.WorkPath)" $missing.Count "$($missing.Count) dossier(s) à créer, $exist existant(s) (noms tolérants aux accents)" 'OK' "# Arborescence ($($missing.Count) dossier(s) à créer)`r`n$sc"
    }
    if ($P.DoAcl) {
        foreach ($m in (Get-NasAclModel | Where-Object { -not $P.OnlyKeys -or $P.OnlyKeys -contains $_.Key })) {
            $br = Build-NasRules $m $P.Groups
            $lines = @($br.Rules | ForEach-Object { "#   Allow $($_.Label) : $(Get-RightsText $_.Rights) [$($_.Inherit) / $($_.Prop)]" })
            $err = @($br.Errors | ForEach-Object { "#   ATTENTION : $_" })
            $st = if ($br.Errors.Count -gt 0 -and -not $P.SkipMissing) { 'BLOCK' } elseif ($br.Errors.Count -gt 0) { 'WARN' } else { 'OK' }
            $sc = "# ACL $($m.Key) : héritage coupé, DACL remplacée (comptes tolérés conservés)`r`n" + ($lines -join "`r`n") + $(if ($err.Count) { "`r`n" + ($err -join "`r`n") } else { '' }) + "`r`n# Set-Acl (écriture unique, instantané SDDL pris avant)"
            & $add 'ACL' $m.Key $br.Rules.Count "$($br.Rules.Count) règle(s)$(if ($br.Errors.Count) { ' - ' + ($br.Errors -join ' ; ') })" $st $sc
        }
    }
    if ($P.DoOwner) { & $add 'Propriétaire' $T.WorkPath 1 'Admins du domaine (récursif, icacls /setowner /T)' 'OK' "icacls $(ConvertTo-PsLiteral $T.WorkPath) /setowner '*<SID Admins du domaine>' /T /C /Q" }
    if ($P.DoShare) { & $add 'Partage SMB' $T.SharePath 1 "$($T.LocalPath) (ABE = $($P.ABE) ; Tout le monde + Administrateurs : Contrôle total)" 'OK' "New-SmbShare -Name $(ConvertTo-PsLiteral $T.Root) -Path $(ConvertTo-PsLiteral $T.LocalPath) -FolderEnumerationMode $(if ($P.ABE) { 'AccessBased' } else { 'Unrestricted' })" }
    $plan
}
 
#--- Dialogues ----------------------------------------------------------------------------------------------
# Fenêtre « Plan d'exécution » : aperçu des opérations, script aller et retour ; retourne le choix (annuler, simuler,
# exécuter). Les groupes privilégiés sont bloqués avec seconde confirmation.
function Show-PlanDialog($Plan) {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Plan d'exécution - vérifiez avant d'exécuter" Width="1020" Height="720" MinWidth="760" MinHeight="520" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <StackPanel Grid.Row="0">
      <TextBlock x:Name="LblTitle" FontSize="16" FontWeight="Bold" Foreground="#1B1B1B" TextWrapping="Wrap"/>
      <TextBlock x:Name="LblSub" Foreground="#484644" Margin="0,4,0,0" TextWrapping="Wrap"/>
    </StackPanel>
    <TabControl Grid.Row="1" Margin="0,10,0,10">
      <TabItem Header="Opérations">
        <DataGrid x:Name="GridOps" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column"
                  GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#EDEDED" BorderThickness="0" Background="White" RowBackground="White">
          <DataGrid.Columns>
            <DataGridTemplateColumn Width="36"><DataGridTemplateColumn.CellTemplate><DataTemplate>
              <TextBlock Style="{DynamicResource LevelIcon}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
            <DataGridTextColumn Header="Action" Binding="{Binding Action}" Width="120"/>
            <DataGridTextColumn Header="Cible" Binding="{Binding Target}" Width="260"/>
            <DataGridTextColumn Header="Nb" Binding="{Binding Count}" Width="50"/>
            <DataGridTextColumn Header="Détail" Binding="{Binding Detail}" Width="*">
              <DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></DataGridTextColumn.ElementStyle>
            </DataGridTextColumn>
          </DataGrid.Columns>
        </DataGrid>
      </TabItem>
      <TabItem Header="Script (aller)"><TextBox x:Name="TxtFwd" IsReadOnly="True" FontFamily="Consolas" FontSize="12" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Background="#1F1F1F" Foreground="#E5E5E5"/></TabItem>
      <TabItem Header="Script (retour)"><TextBox x:Name="TxtRb" IsReadOnly="True" FontFamily="Consolas" FontSize="12" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Background="#1F1F1F" Foreground="#E5E5E5"/></TabItem>
    </TabControl>
    <DockPanel Grid.Row="2">
      <CheckBox x:Name="ChkPriv" DockPanel.Dock="Left" Visibility="Collapsed" VerticalAlignment="Center" Foreground="#A4262C" FontWeight="SemiBold" Content="Autoriser aussi les groupes PRIVILÉGIÉS (Domain Admins, Administrators…)"/>
      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
        <Button x:Name="BtnExport" Content="⭳ Exporter .ps1" Margin="0,0,8,0" ToolTip="Enregistre le script PowerShell du plan (.ps1)&#10;pour le relire ou l'exécuter ailleurs."/>
        <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Ferme sans rien exécuter."/>
        <Button x:Name="BtnSim" Content="◌ Simuler" Margin="0,0,8,0" ToolTip="SIMULE : déroule le plan et journalise,&#10;sans rien modifier dans l'AD ni sur le NAS."/>
        <Button x:Name="BtnRun" Content="▶ Exécuter" ToolTip="Exécute RÉELLEMENT le plan. Un rollback est enregistré automatiquement.&#10;Les groupes privilégiés restent bloqués sauf autorisation explicite."/>
      </StackPanel>
    </DockPanel>
  </Grid>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'
    $w.Resources.Add('LevelIcon', $script:Win.FindResource('LevelIcon'))
    foreach ($n in 'LblTitle', 'LblSub', 'GridOps', 'TxtFwd', 'TxtRb', 'ChkPriv', 'BtnExport', 'BtnCancel', 'BtnSim', 'BtnRun') { Set-Variable -Name "pd$n" -Value $w.FindName($n) }
    $cols = @{ BtnExport = '#605E5C'; BtnCancel = '#8A8886'; BtnSim = '#B45309'; BtnRun = '#0067C0' }
    foreach ($k in $cols.Keys) { $b = $w.FindName($k); $b.Style = $script:Win.FindResource('Btn'); $b.Background = $script:BrushConv.ConvertFromString($cols[$k]) }
    $privOps = @($Plan.Ops | Where-Object { $_.Privileged -and @($_.Members).Count -gt 0 })
    if ($privOps.Count -gt 0) { $pdChkPriv.Visibility = 'Visible' }
    $pdLblTitle.Text = $Plan.Title
    $script:PlanDlg = @{ Choice = 'Cancel'; AllowPriv = $false }
    $refresh = {
        $pdGridOps.ItemsSource = @(Get-PlanRows $Plan)
        $okOps = @($Plan.Ops | Where-Object { $_.Status -eq 'OK' })
        $pdTxtFwd.Text = Format-OpsScript $Plan $okOps "Plan d'exécution"
        $pdTxtRb.Text = if ($Plan.Kind -eq 'NAS') { "# Rollback NAS : un instantané SDDL de chaque dossier est pris juste avant l'écriture des ACL.`r`n# Il sera enregistré avec le plan (onglet Journal & scripts > Annuler ce plan).`r`n# Les dossiers créés et le partage SMB ne sont pas supprimés automatiquement." }
                        else { Format-OpsScript $Plan @(Get-RollbackOps $Plan.Ops $false) 'ROLLBACK prévisionnel (le rollback réel ne couvrira que les changements effectifs)' }
        $n = @($okOps | Where-Object { ($_.Type -in 'AddMember', 'RemoveMember' -and @($_.Members).Count -gt 0) -or $_.Type -notin 'AddMember', 'RemoveMember' }).Count
        $blocked = @($Plan.Ops | Where-Object { $_.Status -eq 'BLOCK' }).Count
        $pdBtnRun.IsEnabled = ($n -gt 0); $pdBtnSim.IsEnabled = ($n -gt 0)
        $pdLblSub.Text = "$n opération(s) exécutable(s)$(if ($blocked) { " ; $blocked bloquée(s) (privilégié / comptes manquants)" }) - DC : $($Plan.Server) - le plan, son script et son rollback seront enregistrés dans le journal."
    }
    & $refresh
    $pdChkPriv.Add_Click({
        foreach ($op in $privOps) {
            if ($pdChkPriv.IsChecked) { if ($op.Status -eq 'BLOCK') { $op.Status = 'OK' } } else { if ($op.Status -eq 'OK') { $op.Status = 'BLOCK' } }
        }
        & $refresh
    })
    $pdBtnExport.Add_Click({
        $dlg = New-Object Microsoft.Win32.SaveFileDialog; $dlg.Filter = 'Script PowerShell (*.ps1)|*.ps1'; $dlg.FileName = "plan_$($Plan.Id).ps1"
        if ($dlg.ShowDialog()) {
            Set-Content -LiteralPath $dlg.FileName -Value $pdTxtFwd.Text -Encoding UTF8
            Set-Content -LiteralPath ([IO.Path]::ChangeExtension($dlg.FileName, $null).TrimEnd('.') + '_rollback.ps1') -Value $pdTxtRb.Text -Encoding UTF8
            Write-Log "Plan exporté : $($dlg.FileName) (+ _rollback.ps1)" 'OK'
        }
    })
    $pdBtnRun.Add_Click({
        $pr = @($Plan.Ops | Where-Object { $_.Status -eq 'OK' -and $_.Privileged -and @($_.Members).Count -gt 0 })
        if ($pr.Count -gt 0) {
            $m = "ATTENTION : $($pr.Count) groupe(s) PRIVILÉGIÉ(S) seront modifiés :`n`n" + (($pr | ForEach-Object { " - $($_.GroupName)" }) -join "`n") + "`n`nConfirmer ?"
            if ([Windows.MessageBox]::Show($w, $m, 'Groupes privilégiés', 'YesNo', 'Warning') -ne 'Yes') { return }
            $script:PlanDlg.AllowPriv = $true
        }
        $script:PlanDlg.Choice = 'Run'; $w.DialogResult = $true
    })
    $pdBtnSim.Add_Click({ $script:PlanDlg.Choice = 'Sim'; $w.DialogResult = $true })
    $pdBtnCancel.Add_Click({ $w.DialogResult = $false })
    [void]$w.ShowDialog()
    $script:PlanDlg
}
 
# Fenêtre de saisie de texte (une ligne ou plusieurs) ; retourne le texte saisi, ou $null si annulé.
function Show-InputDialog([string]$Title, [string]$Prompt, [bool]$Multi) {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="560" SizeToContent="Height" ResizeMode="NoResize" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <StackPanel Margin="20">
    <TextBlock x:Name="LblPrompt" TextWrapping="Wrap" Margin="0,0,0,10"/>
    <TextBox x:Name="TxtIn" Padding="6,5" AcceptsReturn="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Annule."/><Button x:Name="BtnOk" Content="Valider" ToolTip="Valide la saisie."/>
    </StackPanel>
  </StackPanel>
</Window>
'@
    $w.Title = $Title; $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'
    $w.FindName('LblPrompt').Text = $Prompt
    $tx = $w.FindName('TxtIn'); $tx.Height = $(if ($Multi) { 160 } else { 32 }); $tx.AcceptsReturn = $Multi
    $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel')
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0067C0'); $cancel.Background = $script:BrushConv.ConvertFromString('#605E5C')
    $ok.Add_Click({ $w.DialogResult = $true }); $cancel.Add_Click({ $w.DialogResult = $false })
    $tx.Focus() | Out-Null
    if ($w.ShowDialog()) { $tx.Text.Trim() } else { $null }
}
 
# Tableau « saisi -> compte résolu » : seuls les comptes résolus de façon unique sont retenus
function Show-ResolveDialog($Results) {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Résolution des comptes" Width="860" Height="520" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <TextBlock x:Name="LblInfo" TextWrapping="Wrap" Margin="0,0,0,10"/>
    <DataGrid x:Name="GridRes" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" IsReadOnly="True" HeadersVisibility="Column" Background="White" RowBackground="White" GridLinesVisibility="Horizontal">
      <DataGrid.Columns>
        <DataGridTemplateColumn Width="36"><DataGridTemplateColumn.CellTemplate><DataTemplate><TextBlock Style="{DynamicResource LevelIcon}" HorizontalAlignment="Center"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        <DataGridTextColumn Header="Saisi" Binding="{Binding Target}" Width="220"/>
        <DataGridTextColumn Header="Statut" Binding="{Binding Action}" Width="90"/>
        <DataGridTextColumn Header="Compte(s)" Binding="{Binding Detail}" Width="*"/>
      </DataGrid.Columns>
    </DataGrid>
    <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Abandonne l'opération."/><Button x:Name="BtnOk" Content="Continuer" ToolTip="Valide la résolution des comptes et continue vers l'aperçu."/>
    </StackPanel>
  </Grid>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'; $w.Resources.Add('LevelIcon', $script:Win.FindResource('LevelIcon'))
    $rows = @(); $ok = New-Object 'System.Collections.Generic.List[object]'
    foreach ($r in $Results) {
        $its = @($r.Items)
        $lvl = switch ($r.Status) { 'Résolu' { 'OK' } 'Ambigu' { 'WARN' } default { 'ERR' } }
        $det = if ($its.Count -gt 0) { ($its | ForEach-Object { "$($_.Name) ($($_.Sam))$(if (-not $_.Enabled) { ' [désactivé]' })" }) -join ' | ' } else { '-' }
        $rows += New-Object NasPlanRow -Property @{ Level = $lvl; Action = $r.Status; Target = $r.Input; Count = $its.Count; Detail = $det }
        if ($r.Status -eq 'Résolu') { $ok.Add($its[0]) }
    }
    $uniq = @($ok | Group-Object Dn | ForEach-Object { $_.Group[0] })
    $w.FindName('GridRes').ItemsSource = $rows
    $w.FindName('LblInfo').Text = "$($uniq.Count) compte(s) résolu(s) sur $(@($Results).Count) ligne(s). Les lignes ambiguës ou introuvables sont EXCLUES : corrigez la saisie pour les inclure."
    $bo = $w.FindName('BtnOk'); $bc = $w.FindName('BtnCancel')
    foreach ($b in $bo, $bc) { $b.Style = $script:Win.FindResource('Btn') }
    $bo.Background = $script:BrushConv.ConvertFromString('#0067C0'); $bc.Background = $script:BrushConv.ConvertFromString('#605E5C'); $bo.IsEnabled = ($uniq.Count -gt 0)
    $bo.Add_Click({ $w.DialogResult = $true }); $bc.Add_Click({ $w.DialogResult = $false })
    if ($w.ShowDialog()) { $uniq } else { @() }
}
 
# Fenêtre « Audit utilisateur » : informations du compte, groupes directs, principal et indirects (⚠ = privilégié),
# avec exports XLSX et HTML.
function Show-UserAuditDialog($D) {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Audit utilisateur" Width="980" Height="720" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <TextBox x:Name="TxtInfo" IsReadOnly="True" FontFamily="Consolas" FontSize="12" Height="190" VerticalScrollBarVisibility="Auto" AcceptsReturn="True" Margin="0,0,0,10"/>
    <ListView x:Name="LvG" Grid.Row="1">
      <ListView.View><GridView>
        <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="26"/>
        <GridViewColumn Header="Groupe" DisplayMemberBinding="{Binding Name}" Width="250"/>
        <GridViewColumn Header="Appartenance" DisplayMemberBinding="{Binding Membership}" Width="100"/>
        <GridViewColumn Header="Scope" DisplayMemberBinding="{Binding Scope}" Width="90"/>
        <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="80"/>
        <GridViewColumn Header="Description" DisplayMemberBinding="{Binding Description}" Width="300"/>
      </GridView></ListView.View>
    </ListView>
    <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="BtnX" Content="📊 XLSX" Margin="0,0,8,0" ToolTip="Exporte l'audit en XLSX dans C:\Reports."/><Button x:Name="BtnH" Content="🌐 HTML" Margin="0,0,8,0" ToolTip="Exporte l'audit en page HTML."/><Button x:Name="BtnC" Content="Fermer" ToolTip="Ferme la fenêtre d'audit."/>
    </StackPanel>
  </Grid>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'
    $w.Title = "Audit : $($D.UserName) - $(@($D.Groups).Count) groupe(s) effectifs (⚠ = privilégié)"
    $w.FindName('TxtInfo').Text = (($D.Info.GetEnumerator() | ForEach-Object { '{0,-30} {1}' -f $_.Key, $_.Value }) -join "`r`n")
    $w.FindName('LvG').ItemsSource = @($D.Groups | Sort-Object Name)
    foreach ($k in 'BtnX', 'BtnH', 'BtnC') { $b = $w.FindName($k); $b.Style = $script:Win.FindResource('Btn'); $b.Background = $script:BrushConv.ConvertFromString($(if ($k -eq 'BtnC') { '#605E5C' } else { '#0F7B0F' })) }
    $w.FindName('BtnX').Add_Click({
        try { $f = Get-ReportPath "Audit_$($D.Sam)" 'xlsx'
            $info = @($D.Info.GetEnumerator() | ForEach-Object { , @($_.Key, "$($_.Value)") })
            Export-Xlsx $f (@(@{ Name = 'Informations'; Headers = @('Attribut', 'Valeur'); Rows = $info }) + @(New-UserGroupsSheets @($D)))
            Write-Log "Audit exporté : $f" 'OK'; Write-Audit 'EXPORT' $f 'OK' "audit $($D.Sam)"; Show-InExplorer $f } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR' }
    })
    $w.FindName('BtnH').Add_Click({
        try { $f = Get-ReportPath "Audit_$($D.Sam)" 'html'
            $info = @($D.Info.GetEnumerator() | ForEach-Object { , @($_.Key, "$($_.Value)") })
            $rows = @($D.Groups | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Membership, $_.Scope, $_.Category, $(if ($_.Privileged) { 'Oui' } else { 'Non' }), $_.Description) })
            Export-HtmlReport $f "Audit utilisateur : $($D.UserName)" @(@{ Title = 'Informations'; Headers = @('Attribut', 'Valeur'); Rows = $info }, @{ Title = 'Groupes (effectifs)'; Headers = @('Groupe', 'Appartenance', 'Scope', 'Catégorie', 'Privilégié', 'Description'); Rows = $rows })
            Write-Log "Audit exporté : $f" 'OK'; Write-Audit 'EXPORT' $f 'OK' "audit $($D.Sam)"; Show-InExplorer $f } catch { Write-Log "Export impossible : $($_.Exception.Message)" 'ERR' }
    })
    $w.FindName('BtnC').Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
}
 
#--- Fenêtre « Gestion des droits utilisateur » (reprise de la version d'origine) ---------------------------------------
$script:FMgrCur = New-Object ListFilter 0; $script:FMgrAvail = New-Object ListFilter 0
$script:MgrCurPred = $script:FMgrCur.Accepts; $script:MgrAvailPred = $script:FMgrAvail.Accepts
 
# Alimente les deux listes de « Gérer les droits » : groupes de l'utilisateur (gauche) et groupes disponibles (droite,
# hors groupes déjà détenus), avec leurs compteurs.
function Set-ManagerLists {
    if ($null -eq $script:Mgr) { return }
    $cur = New-Object 'System.Collections.Generic.List[object]'; $curDn = @{}
    foreach ($g in @($script:Mgr.Current)) { if ($null -ne $g) { $cur.Add($g); $curDn[$g.Dn] = $true } }
    $avail = New-Object 'System.Collections.Generic.List[object]'
    if ($null -ne $script:AllGroupsCache) { foreach ($g in $script:AllGroupsCache) { if ($null -ne $g -and -not $curDn.ContainsKey($g.Dn)) { $avail.Add($g) } } }     # cache encore $null : aucune ligne
    [NasSel]::Suspend = $true
    try { foreach ($g in $cur) { $g.IsSelected = $false }; foreach ($g in $avail) { $g.IsSelected = $false } } finally { [NasSel]::Suspend = $false }
    $script:Mgr.CurColl = Set-ListSource $mgLvCur $cur $script:MgrCurPred
    $script:Mgr.AvailColl = Set-ListSource $mgLvAvail $avail $script:MgrAvailPred
    $nd = 0; foreach ($g in $cur) { if ($g.Membership -eq 'Directe') { $nd++ } }
    $mgLblCurCount.Text = "$($cur.Count) groupe(s) ($nd directs)"
    if ($null -eq $script:AllGroupsCache) { $mgLblAvailCount.Text = 'chargement...' }
    else { $mgLblAvailCount.Text = "$($avail.Count) groupe(s)"; $mgLblStatus.Text = "Prêt - $($avail.Count) groupes disponibles" }
}
 
# Verrouille ou déverrouille les boutons d'action du gestionnaire de droits (AJOUTER, RETIRER, COPIER VERS,
# ACTUALISER) pendant les chargements.
function Set-MgrBusy([bool]$On) {
    if ($null -eq $script:Mgr) { return }
    foreach ($b in $mgBtnAdd, $mgBtnRemove, $mgBtnCopy, $mgBtnRefresh) { $b.IsEnabled = -not $On }
}

# Charge les groupes directs de l'utilisateur (tâche silencieuse) pendant que la liste de tous les groupes se charge
# en parallèle (préchargement) ; boutons verrouillés jusqu'à la fin des deux ; -ReloadAll vide les caches.
function Update-ManagerData([bool]$ReloadAll = $false) {
    if ($null -eq $script:Mgr) { return }
    if ($ReloadAll) { $script:AllGroupsCache = $null; Clear-LoadCache }
    $u = $script:Mgr.User
    $script:Mgr.UserLoaded = $false
    Set-MgrBusy $true
    Start-GroupsPrefetch      # liste complète des groupes chargée EN PARALLÈLE (runspace dédié) pendant la lecture des groupes de l'utilisateur
    $mgLblStatus.Text = "Lecture des groupes de l'utilisateur : 0 lu(s) - 0 s"; $mgLblCurCount.Text = 'chargement...'
    $tick1 = { param($sync, $sec) if ($null -ne $script:Mgr) { $mgLblStatus.Text = "Lecture des groupes de l'utilisateur : $([int]$sync.Loaded) lu(s) - $sec s" } }
    $done = {
        param($res, $err, $sync)
        if ($null -eq $script:Mgr) { return }
        if ($err -or -not $res) { $mgLblStatus.Text = 'Lecture impossible (voir le journal).'; $mgLblCurCount.Text = ''; Set-MgrBusy $false; return }
        if (-not ($sync -and $sync.Cached)) { Set-LoadCache "UG|direct|$($res[0].UserDn)" $res }
        $rank = { switch ($_.Membership) { 'Directe' { 0 } 'Principal' { 1 } default { 2 } } }
        $script:Mgr.Current = @($res[0].Groups | Where-Object { $_.Membership -in 'Directe', 'Principal' } | Sort-Object @{ Expression = $rank }, Name)
        $script:Mgr.UserLoaded = $true
        Set-ManagerLists          # les groupes de l'utilisateur s'affichent tout de suite ; la liste « disponibles » arrive dès que le chargement parallèle se termine
        if ($null -ne $script:AllGroupsCache -or $null -eq $script:Prefetch) { Set-MgrBusy $false }
        else { $mgLblStatus.Text = "Groupes de l'utilisateur chargés : chargement de la liste des groupes disponibles..." }
    }
    $hit = Get-LoadCache "UG|direct|$($u.Dn)"
    if ($null -ne $hit) { & $done $hit $null @{ Cached = $true; Elapsed = 0 }; return }
    Start-AdJob 'UserGroups' $script:WkUserGroups @{ Users = @(@{ Dn = $u.Dn; Sam = $u.Sam; Name = $u.Name }); DomainSid = $script:DomainSid; PrivCfg = (Get-PrivCfg); PrivFn = $script:PrivFnText; DirectOnly = $true } $done "Groupes de $($u.Name)..." -Quiet -OnTick $tick1
}
 
# Bouton AJOUTER du gestionnaire de droits : ajoute l'utilisateur aux groupes disponibles cochés (plan avec aperçu et
# rollback).
function Start-MgrAdd {
    $u = $script:Mgr.User
    $sel = @($script:Mgr.AvailColl | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { Show-Msg 'Cochez au moins un groupe disponible à ajouter (liste de droite).' 'Sélection requise'; return }
    $script:PlanAfter = { Update-ManagerData }
    Confirm-AndRunPlan (New-MembershipPlan 'Add' @($u) $sel (New-UserMap $u $script:Mgr.Current) "Ajout de $($sel.Count) groupe(s) à $($u.Name)")
}
 
# Bouton RETIRER du gestionnaire de droits : retire l'utilisateur des groupes directs cochés (le groupe principal ne
# peut pas être retiré ; plan avec aperçu et rollback).
function Start-MgrRemove {
    $u = $script:Mgr.User
    $sel = @($script:Mgr.CurColl | Where-Object { $_.IsSelected })
    if ($sel.Count -eq 0) { Show-Msg 'Cochez au moins un groupe actuel à retirer (liste de gauche).' 'Sélection requise'; return }
    $direct = @($sel | Where-Object { $_.Membership -eq 'Directe' })
    if ($sel.Count -gt $direct.Count) { Write-Log "$($sel.Count - $direct.Count) groupe(s) principal ignoré(s) : le groupe principal ne se retire pas." 'WARN' }
    if ($direct.Count -eq 0) { Show-Msg 'Aucun groupe direct coché : rien à retirer.' 'Rien à retirer' 'Information'; return }
    $script:PlanAfter = { Update-ManagerData }
    Confirm-AndRunPlan (New-MembershipPlan 'Remove' @($u) $direct (New-UserMap $u $script:Mgr.Current) "Retrait de $($direct.Count) groupe(s) pour $($u.Name)")
}
 
# « COPIER VERS » : groupes cochés (sinon tous les groupes directs) de l'utilisateur -> utilisateurs saisis (résolution exacte, aperçu, rollback)
function Start-MgrCopy {
    $u = $script:Mgr.User
    $ok = { $_.Membership -eq 'Directe' -and $_.Sid -notmatch '-513$' }
    $sel = @($script:Mgr.CurColl | Where-Object { $_.IsSelected } | Where-Object $ok)
    $groups = @(if ($sel.Count -gt 0) { $sel } else { $script:Mgr.Current | Where-Object $ok })
    if ($groups.Count -eq 0) { Show-Msg "Aucun groupe direct à copier." 'Rien à copier' 'Information'; return }
    $txt = Show-InputDialog "Copier vers d'autres utilisateurs" "Copie de $($groups.Count) groupe(s) $(if ($sel.Count -gt 0) { 'cochés' } else { 'directs' }) de $($u.Name).`nUn utilisateur cible par ligne : login, UPN, e-mail ou nom exact." $true
    if (-not $txt) { return }
    $lines = @($txt -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
    $script:JobCtx = @{ Groups = $groups; Source = $u }
    $s2 = {
        param($res, $err, $sync)
        if ($err -or -not $res) { return }
        $users = Show-ResolveDialog @($res)
        $c = $script:JobCtx
        $users = @($users | Where-Object { $_.Dn -ne $c.Source.Dn })
        if ($users.Count -eq 0) { Write-Log 'Copie annulée (aucun utilisateur cible retenu).' 'WARN'; return }
        $c.Targets = $users
        $s3 = {
            param($res, $err, $sync)
            if ($err -or -not $res) { return }
            $c = $script:JobCtx
            Confirm-AndRunPlan (New-MembershipPlan 'Add' $c.Targets $c.Groups $res[0] "Copie de $(@($c.Groups).Count) groupe(s) de $($c.Source.Name) vers $(@($c.Targets).Count) utilisateur(s)")
        }
        Start-AdJob 'MemberOf' $script:WkMemberOf @{ Dns = @($users | ForEach-Object { $_.Dn }) } $s3 'Lecture des appartenances des cibles...'
    }
    Start-AdJob 'Resolve' $script:WkResolve @{ Lines = $lines } $s2 'Résolution exacte des comptes cibles...'
}
 
# ---- Chargement de la liste complète des groupes dans un runspace DÉDIÉ (en parallèle des autres tâches) ----
$script:Prefetch = $null
$script:PrefetchTimer = New-Object System.Windows.Threading.DispatcherTimer
$script:PrefetchTimer.Interval = [TimeSpan]::FromMilliseconds(400)

# Charge la liste de tous les groupes de l'annuaire dans un runspace dédié, en parallèle des autres tâches ; sans
# effet si elle est déjà en cache, en cours de chargement ou en mode démo.
function Start-GroupsPrefetch {
    if ($script:DemoMode -or $null -ne $script:AllGroupsCache -or $null -ne $script:Prefetch) { return }
    try {
        $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'MTA'; $rs.Open()
        $sync = [hashtable]::Synchronized(@{ Cancel = $false; Done = 0; Total = 0; Loaded = 0; Phase = ''; Elapsed = 0; Text = ''; Log = (New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]') })
        $ps = [powershell]::Create(); $ps.Runspace = $rs
        [void]$ps.AddScript($script:WkSearchGroups.ToString(), $true).AddParameter('Sync', $sync).AddParameter('Server', $script:AdServer).AddParameter('Filter', '(objectCategory=group)').AddParameter('Max', 200000).AddParameter('PrivCfg', (Get-PrivCfg)).AddParameter('PrivFn', $script:PrivFnText)
        $script:Prefetch = @{ Ps = $ps; Rs = $rs; Sync = $sync; Async = $ps.BeginInvoke(); Started = (Get-Date) }
        $script:PrefetchTimer.Start()
    } catch { $script:Prefetch = $null; Write-Log "Chargement des groupes en arrière-plan impossible : $($_.Exception.Message)" 'WARN' }
}

# Fin du chargement : cache + rafraîchissement du gestionnaire de droits s'il est ouvert
function Complete-GroupsPrefetch($Items, [double]$Seconds = 0) {
    $script:AllGroupsCache = @($Items)
    Write-Log "Liste des groupes chargée en arrière-plan : $(@($Items).Count) groupe(s)$(if ($Seconds -gt 0) { ' en ' + ('{0:N1}' -f $Seconds) + ' s' })." 'INFO'
    if ($null -ne $script:Mgr) { Set-ManagerLists; if ($script:Mgr.UserLoaded) { Set-MgrBusy $false } }
}

# Appelée par le minuteur : affiche la progression du préchargement, puis récupère le résultat (ou l'erreur) à la fin
# et appelle Complete-GroupsPrefetch.
function Step-Prefetch {
    $p = $script:Prefetch
    if ($null -eq $p) { $script:PrefetchTimer.Stop(); return }
    $sec = [int]((Get-Date) - $p.Started).TotalSeconds
    if (-not $p.Async.IsCompleted) {
        if ($null -ne $script:Mgr -and $script:Mgr.UserLoaded) { $mgLblStatus.Text = "Chargement des groupes disponibles : $('{0:N0}' -f [int]$p.Sync.Loaded) lus - $sec s" }
        return
    }
    $script:PrefetchTimer.Stop(); $script:Prefetch = $null
    $res = @(); $err = $null
    try { $res = @($p.Ps.EndInvoke($p.Async)) } catch { $ex = $_.Exception; while ($ex.InnerException) { $ex = $ex.InnerException }; $err = $ex.Message }
    $item = $null; while ($p.Sync.Log.TryDequeue([ref]$item)) { Write-Log $item[1] $item[0] }
    try { $p.Ps.Dispose(); $p.Rs.Close(); $p.Rs.Dispose() } catch { }
    $r = @($res | Where-Object { $_ -is [hashtable] }) | Select-Object -Last 1
    if ($err -or $null -eq $r) {
        Write-Log "Chargement de la liste des groupes en arrière-plan en échec : $err" 'WARN'
        if ($null -ne $script:Mgr) { $mgLblStatus.Text = 'Chargement des groupes impossible (voir le journal).'; if ($script:Mgr.UserLoaded) { Set-MgrBusy $false } }
        return
    }
    Complete-GroupsPrefetch $r.Items ((Get-Date) - $p.Started).TotalSeconds
}
$script:PrefetchTimer.Add_Tick({ Step-Prefetch })

# Arrête le préchargement des groupes (fermeture de l'application).
function Stop-GroupsPrefetch {
    $p = $script:Prefetch; if ($null -eq $p) { return }
    try { $script:PrefetchTimer.Stop(); $p.Sync.Cancel = $true; [void]$p.Ps.BeginStop($null, $null) } catch { }
    $script:Prefetch = $null
}

# Fenêtre « Gérer les droits » d'un utilisateur : groupes actuels à gauche, groupes disponibles à droite, filtres,
# boutons AJOUTER, RETIRER, COPIER VERS et ACTUALISER.
function Open-UserManager($User) {
    if ($script:ManagerWin) { return }
    if ($script:Job) { Show-Msg 'Une opération est en cours : réessayez dans un instant.' 'Opération en cours' 'Information'; return }
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gestion des Droits Utilisateur" Width="1240" Height="780" MinWidth="1000" MinHeight="560" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <Border Grid.Row="0" CornerRadius="10" Padding="18,12" Margin="0,0,0,12">
      <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#003E92" Offset="0"/><GradientStop Color="#0067C0" Offset="1"/></LinearGradientBrush></Border.Background>
      <DockPanel>
        <TextBlock x:Name="LblStatus" DockPanel.Dock="Right" Foreground="#D6E8F8" FontWeight="SemiBold" VerticalAlignment="Center" Text="Chargement..."/>
        <Border DockPanel.Dock="Left" Width="40" Height="40" CornerRadius="20" Background="#005A9E"><TextBlock Text="👤" FontSize="20" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <StackPanel Margin="12,0,0,0" VerticalAlignment="Center">
          <TextBlock Text="GESTION DES DROITS UTILISATEUR" FontSize="17" FontWeight="Bold" Foreground="White"/>
          <TextBlock x:Name="LblSub" Foreground="#D1D1D1" FontSize="12"/>
        </StackPanel>
      </DockPanel>
    </Border>
    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="210"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <!-- Groupes actuels -->
      <Border Grid.Column="0" Background="White" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="14">
        <DockPanel>
          <TextBlock DockPanel.Dock="Top" Text="GROUPES ACTUELS DE L'UTILISATEUR" FontSize="11" FontWeight="SemiBold" Foreground="#484644"/>
          <TextBlock x:Name="LblCurCount" DockPanel.Dock="Top" Foreground="#0067C0" FontWeight="SemiBold" Margin="0,6,0,8"/>
          <StackPanel DockPanel.Dock="Bottom" Margin="0,6,0,0">
            <Button x:Name="BtnCurAll" Content="✓ Sélectionner tous" Background="Transparent" BorderThickness="0" Cursor="Hand" Padding="0,5" ToolTip="Coche tous les groupes actuels de l'utilisateur (liste de gauche)."/>
            <Button x:Name="BtnCurNone" Content="✗ Désélectionner tous" Background="Transparent" BorderThickness="0" Cursor="Hand" Padding="0,5" ToolTip="Décoche tous les groupes de la liste de gauche."/>
          </StackPanel>
          <Grid DockPanel.Dock="Top" Margin="0,0,0,8">
            <TextBox x:Name="TxtCur" Padding="8,6"/>
            <TextBlock Text="Filtrer les groupes actuels..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
              <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtCur}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
            </TextBlock>
          </Grid>
          <ListView x:Name="LvCur" BorderBrush="#E5E5E5" VirtualizingStackPanel.IsVirtualizing="True">
            <ListView.View><GridView>
              <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate><CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/></DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
              <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="24"/>
              <GridViewColumn Header="Nom du groupe" DisplayMemberBinding="{Binding Name}" Width="210"/>
              <GridViewColumn Header="Scope" Width="82"><GridViewColumn.CellTemplate><DataTemplate>
                <Border Background="{Binding ScopeColor}" CornerRadius="9" Padding="8,2"><TextBlock Text="{Binding Scope}" Foreground="White" FontSize="10" FontWeight="SemiBold" HorizontalAlignment="Center"/></Border>
              </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
              <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="80"/>
              <GridViewColumn Header="Lien" DisplayMemberBinding="{Binding Membership}" Width="70"/>
            </GridView></ListView.View>
          </ListView>
        </DockPanel>
      </Border>
      <!-- Actions centrales -->
      <StackPanel Grid.Column="1" VerticalAlignment="Center" Margin="12,0">
        <Button x:Name="BtnAdd" Content="+  AJOUTER  ➡" Height="44" FontWeight="SemiBold" Foreground="White" Background="#0F7B0F" BorderThickness="0" Cursor="Hand" ToolTip="Ajoute l'utilisateur aux groupes cochés dans la liste de droite.&#10;Aperçu et rollback avant exécution."/>
        <TextBlock Text="Ajouter les groupes sélectionnés à droite" TextWrapping="Wrap" TextAlignment="Center" FontSize="10" Foreground="#8A8886" Margin="0,4,0,14"/>
        <Button x:Name="BtnRemove" Content="⬅  RETIRER  −" Height="44" FontWeight="SemiBold" Foreground="White" Background="#C42B1C" BorderThickness="0" Cursor="Hand" ToolTip="Retire l'utilisateur des groupes cochés dans la liste de gauche.&#10;Le groupe principal ne peut pas être retiré. Aperçu et rollback avant exécution."/>
        <TextBlock Text="Retirer les groupes sélectionnés à gauche" TextWrapping="Wrap" TextAlignment="Center" FontSize="10" Foreground="#8A8886" Margin="0,4,0,14"/>
        <Separator Margin="0,0,0,14"/>
        <Button x:Name="BtnCopy" Content="📋  COPIER VERS" Height="44" FontWeight="SemiBold" Foreground="White" Background="#0067C0" BorderThickness="0" Cursor="Hand" ToolTip="Copie les groupes cochés à gauche vers un ou plusieurs autres utilisateurs.&#10;Aperçu et rollback avant exécution."/>
        <TextBlock Text="Copier groupes actuels vers d'autres utilisateurs" TextWrapping="Wrap" TextAlignment="Center" FontSize="10" Foreground="#8A8886" Margin="0,4,0,14"/>
        <Separator Margin="0,0,0,14"/>
        <Button x:Name="BtnRefresh" Content="↻  ACTUALISER" Height="36" FontWeight="SemiBold" Foreground="#0067C0" Background="#EFF6FC" BorderBrush="#B3D6F2" BorderThickness="1" Cursor="Hand" ToolTip="Relit les groupes de l'utilisateur et la liste complète des groupes depuis l'AD&#10;(ignore le cache)."/>
      </StackPanel>
      <!-- Groupes disponibles -->
      <Border Grid.Column="2" Background="White" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="14">
        <DockPanel>
          <TextBlock DockPanel.Dock="Top" Text="GROUPES DISPONIBLES (NON MEMBRES)" FontSize="11" FontWeight="SemiBold" Foreground="#484644"/>
          <TextBlock x:Name="LblAvailCount" DockPanel.Dock="Top" Foreground="#0067C0" FontWeight="SemiBold" Margin="0,6,0,8"/>
          <StackPanel DockPanel.Dock="Bottom" Margin="0,6,0,0">
            <Button x:Name="BtnAvAll" Content="✓ Sélectionner tous" Background="Transparent" BorderThickness="0" Cursor="Hand" Padding="0,5" ToolTip="Coche tous les groupes disponibles (liste de droite)."/>
            <Button x:Name="BtnAvNone" Content="✗ Désélectionner tous" Background="Transparent" BorderThickness="0" Cursor="Hand" Padding="0,5" ToolTip="Décoche tous les groupes de la liste de droite."/>
          </StackPanel>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
            <ComboBox x:Name="CmbScope" DockPanel.Dock="Right" Width="110" SelectedIndex="0" Margin="8,0,0,0">
              <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Global"/><ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/>
            </ComboBox>
            <Grid>
              <TextBox x:Name="TxtAvail" Padding="8,6"/>
              <TextBlock Text="Filtrer les groupes disponibles..." Margin="10,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Foreground="#8A8886">
                <TextBlock.Style><Style TargetType="TextBlock"><Setter Property="Visibility" Value="Collapsed"/>
                  <Style.Triggers><DataTrigger Binding="{Binding Text, ElementName=TxtAvail}" Value=""><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers></Style></TextBlock.Style>
              </TextBlock>
            </Grid>
          </DockPanel>
          <ListView x:Name="LvAvail" BorderBrush="#E5E5E5" VirtualizingStackPanel.IsVirtualizing="True">
            <ListView.View><GridView>
              <GridViewColumn Width="34"><GridViewColumn.CellTemplate><DataTemplate><CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/></DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
              <GridViewColumn Header="" DisplayMemberBinding="{Binding Flag}" Width="24"/>
              <GridViewColumn Header="Nom du groupe" DisplayMemberBinding="{Binding Name}" Width="230"/>
              <GridViewColumn Header="Scope" Width="82"><GridViewColumn.CellTemplate><DataTemplate>
                <Border Background="{Binding ScopeColor}" CornerRadius="9" Padding="8,2"><TextBlock Text="{Binding Scope}" Foreground="White" FontSize="10" FontWeight="SemiBold" HorizontalAlignment="Center"/></Border>
              </DataTemplate></GridViewColumn.CellTemplate></GridViewColumn>
              <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="90"/>
            </GridView></ListView.View>
          </ListView>
        </DockPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@
    $w.Owner = $script:Win; $w.WindowStartupLocation = 'CenterOwner'
    foreach ($n in 'LblStatus', 'LblSub', 'LblCurCount', 'TxtCur', 'LvCur', 'BtnCurAll', 'BtnCurNone', 'BtnAdd', 'BtnRemove', 'BtnCopy', 'BtnRefresh', 'LblAvailCount', 'TxtAvail', 'CmbScope', 'LvAvail', 'BtnAvAll', 'BtnAvNone') { Set-Variable -Name "mg$n" -Value $w.FindName($n) -Scope Script }
    $mgLblSub.Text = "$($User.Name)  ·  $($User.Sam)  ·  $($User.Email)"
    $w.Title = "Gestion des Droits Utilisateur - $($User.Name)"
    $script:Mgr = @{ User = $User; Current = @(); CurColl = $null; AvailColl = $null; UserLoaded = $false }
    $script:FMgrCur = New-Object ListFilter 0; $script:FMgrAvail = New-Object ListFilter 0; $script:MgrCurPred = $script:FMgrCur.Accepts; $script:MgrAvailPred = $script:FMgrAvail.Accepts
    $script:ManagerWin = $w; $script:JobStatusLabel = $mgLblStatus
    $mgTxtCur.Add_TextChanged({ $script:FMgrCur.Text = $mgTxtCur.Text.Trim(); $v = Get-View $script:Mgr.CurColl; if ($null -ne $v) { $v.Refresh() } })
    $mgTxtAvail.Add_TextChanged({ $script:FMgrAvail.Text = $mgTxtAvail.Text.Trim(); $v = Get-View $script:Mgr.AvailColl; if ($null -ne $v) { $v.Refresh() } })
    $mgCmbScope.Add_SelectionChanged({ $sc = "$($mgCmbScope.SelectedItem.Content)"; $script:FMgrAvail.Scope = $(if ($sc -eq 'Tous') { '' } else { $sc }); $v = Get-View $script:Mgr.AvailColl; if ($null -ne $v) { $v.Refresh() } })
    $mgBtnCurAll.Add_Click({ Set-AllSelected $script:Mgr.CurColl $true });  $mgBtnCurNone.Add_Click({ Set-AllSelected $script:Mgr.CurColl $false })
    $mgBtnAvAll.Add_Click({ Set-AllSelected $script:Mgr.AvailColl $true }); $mgBtnAvNone.Add_Click({ Set-AllSelected $script:Mgr.AvailColl $false })
    $mgBtnAdd.Add_Click({ & $script:SafeRun { Start-MgrAdd } })
    $mgBtnRemove.Add_Click({ & $script:SafeRun { Start-MgrRemove } })
    $mgBtnCopy.Add_Click({ & $script:SafeRun { Start-MgrCopy } })
    $mgBtnRefresh.Add_Click({ & $script:SafeRun { Update-ManagerData $true } })
    Update-ManagerData
    [void]$w.ShowDialog()
    $script:ManagerWin = $null; $script:JobStatusLabel = $null; $script:Mgr = $null
}
 
# Fenêtre d'affichage des scripts aller et rollback d'un plan enregistré (par identifiant).
function Show-ScriptViewer([string]$Id) {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="980" Height="680" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <TabControl Margin="12">
    <TabItem Header="Script exécuté"><TextBox x:Name="TxtA" IsReadOnly="True" FontFamily="Consolas" FontSize="12" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Background="#1F1F1F" Foreground="#E5E5E5"/></TabItem>
    <TabItem Header="Rollback"><TextBox x:Name="TxtB" IsReadOnly="True" FontFamily="Consolas" FontSize="12" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Background="#1F1F1F" Foreground="#E5E5E5"/></TabItem>
  </TabControl>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'; $w.Title = "Plan $Id"
    $a = Join-Path $script:PlanDir "plan_$Id.ps1"; $b = Join-Path $script:PlanDir "rollback_$Id.ps1"
    $w.FindName('TxtA').Text = $(if (Test-Path -LiteralPath $a) { Get-Content -LiteralPath $a -Raw -Encoding UTF8 } else { '(script introuvable)' })
    $w.FindName('TxtB').Text = $(if (Test-Path -LiteralPath $b) { Get-Content -LiteralPath $b -Raw -Encoding UTF8 } else { '(rollback introuvable)' })
    [void]$w.ShowDialog()
}
 
# ---- Aide : rubriques, prérequis, diagnostic, à propos ----
$script:HelpTopics = [ordered]@{}
$script:HelpTopics['nas-acces'] = @{ Title = 'Gestion NAS : Attribuer un accès'; Text = @'
Attribuer à des utilisateurs les groupes AD d'un profil NAS (format g_<site>_RSS et g_<site>_<profil>).

1. Choisissez la ville (site) et le profil. Un « utilisateur ordinaire » reçoit seulement le groupe RSS.
2. Indiquez les utilisateurs : saisie directe, ou depuis « Gestion des utilisateurs » avec le bouton « Attribuer un profil NAS… ».
3. Les groupes attendus sont vérifiés dans l'AD. Un groupe absent est signalé : l'outil ne crée jamais de groupe.
4. « ➕ Attribuer » affiche une confirmation détaillée avant d'écrire. « Retirer » supprime les appartenances cochées dans « Appartenances actuelles ».
5. Le bouton ⧉ copie dans le presse-papiers le script PowerShell équivalent.

Sites : « ⚙ Gérer les sites ». Profils (libellé et suffixe) : « ⚙ Paramétrer » ou Outils > Paramétrer les profils.
Tout est tracé dans le journal d'audit ; les groupes privilégiés sont bloqués par défaut (voir « Sécurité : plan, simulation, rollback »).
'@ }
$script:HelpTopics['nas-deploy'] = @{ Title = 'Gestion NAS : Créer un NAS'; Text = @'
Créer l'arborescence d'un NAS (\\SRV-CPD-DOMRGx\DOMxxx-SITE) et appliquer le modèle de droits NTFS.

1. Choisissez le serveur (SRV-CPD-DOMRG1 à SRV-CPD-DOMRG6), le lecteur, le numéro DOMxxx et la ville. « ↻ Détecter » liste les NAS déjà présents sur le serveur.
2. Cochez les étapes voulues : arborescence standard, droits NTFS, propriétaire = Admins du domaine (récursif), partage SMB, énumération basée sur l'accès (ABE), rapport CSV, ignorer les groupes introuvables.
3. « ✔ Pré-contrôle » vérifie sans rien modifier : session administrateur, accès SMB (TCP 445), dossier cible, groupes AD attendus.
4. « ▶ Déployer » ouvre le plan détaillé (script aller / retour, sauvegarde des ACL) : « Simuler » ne modifie rien, « Exécuter » applique et enregistre un rollback.

Le modèle (dossiers et droits) se modifie dans Outils > Modèle d'arborescence NAS.
La case « Simulation (aucune écriture) » force le mode simulation pour ce déploiement.
'@ }
$script:HelpTopics['nas-lecture'] = @{ Title = 'Gestion NAS : Auditer les accès'; Text = @'
Analyser en lecture seule qui a accès à quoi sur le NAS cible (celui choisi dans « Créer un NAS »).

• « 🧭 Analyser » lit les ACL NTFS réelles, résout les groupes et affiche les membres effectifs par dossier. Rien n'est modifié.
• « 📊 Export XLSX » enregistre le résultat dans C:\Reports et affiche l'emplacement du fichier.

Pour auditer un autre serveur de fichiers (chemin réseau saisi librement), utilisez l'onglet « Auditer un dossier ».
'@ }
$script:HelpTopics['audit'] = @{ Title = 'Auditer un dossier'; Text = @'
Auditer les permissions NTFS d'un serveur de fichiers dont vous saisissez le chemin réseau.

1. Saisissez ou collez le chemin : \\serveur\partage[\dossier] (ou un chemin local, ex. D:\Partage). La liste propose les 10 derniers chemins audités.
2. « 🔌 Tester l'accès » vérifie sans rien modifier : serveur joignable (SMB 445), dossier lisible, ACL lisible.
3. Réglez la profondeur (N0 = racine seule), les comptes à conserver (ordinaires / ordinaires + techniques / tous), les droits hérités et les comptes système.
4. « ▶ Lancer l'audit » lit les ACL dossier par dossier, développe les groupes en utilisateurs et calcule les droits Allow / Deny / effectifs. Annulable avec « ■ Annuler » (bandeau d'avancement).
5. Filtrez par dossier, groupe ou utilisateur ; « 📊 Export XLSX » produit les feuilles Permissions, Synthèse et Erreurs dans C:\Reports.

Lecture seule. L'affichage est limité à 50 000 lignes ; l'export contient tout.
« Serveur AD / GC » (facultatif) : vide = contrôleur de domaine de l'application ; pour une forêt multi-domaines, saisissez un catalogue global (serveur:3268).
'@ }
$script:HelpTopics['users'] = @{ Title = 'Gestion des utilisateurs'; Text = @'
Rechercher des utilisateurs, voir et modifier leurs groupes, agir sur plusieurs comptes à la fois.

Recherche : critères Nom, E-mail, Département, Login ; plusieurs valeurs séparées par « ; » ; joker « * ». « 📥 Charger tous » liste tout le domaine. Entrée lance la recherche.
Sélection : cases à cocher, « ✓ Tous » / « ✗ Aucun ». Les utilisateurs cochés sont conservés d'une recherche à l'autre.

Cliquer une ligne : sous-onglet « Droits de l'utilisateur » (groupes directs, principal, indirects ; ⚠ = groupe privilégié). On peut y retirer des groupes ou en ajouter après une recherche de groupes.
« Attribution en masse » : cherchez et cochez des groupes (plusieurs recherches possibles), puis « ➕ Attribuer » / « ➖ Retirer » appliquent CHAQUE utilisateur coché à CHAQUE groupe coché.

Barre du bas : « 📋 Copier permissions » (d'un utilisateur source vers les cochés), « 👤 Gérer les droits » et « 🔍 Audit utilisateur » (un seul utilisateur coché), exports XLSX / CSV, « 🗄 Attribuer un profil NAS… ».
Chaque écriture passe par un plan avec aperçu et rollback.
'@ }
$script:HelpTopics['groups'] = @{ Title = 'Gestion des groupes'; Text = @'
Rechercher des groupes, consulter leurs membres et les modifier.

Recherche : nom ou partie du nom (ou login), description, catégorie, scope. Plusieurs noms séparés par « ; », joker « * ». « ↓ Tous » liste tous les groupes (dans la limite du nombre maximum de résultats).
Cliquer un groupe affiche ses membres avec un compteur de chargement. « Membres effectifs (imbriqués) » inclut les groupes imbriqués ; sans cette case, seuls les membres directs sont listés.

« ➕ Ajouter des utilisateurs… » : saisie de logins ou de noms, résolution exacte des comptes, puis aperçu avant exécution.
« ➖ Retirer les membres cochés » : aperçu, script et rollback avant exécution.
« 🔄 Actualiser les membres » relit l'AD (un cache de 90 secondes accélère sinon les retours sur un groupe déjà lu).
« 📊 Export XLSX : membres » : une feuille par groupe + une synthèse, dans C:\Reports.
'@ }
$script:HelpTopics['journal'] = @{ Title = 'Journal & scripts'; Text = @'
Historique des plans exécutés.

• Chaque exécution enregistre un plan, son script aller et son rollback.
• « 👁 Voir script / rollback » affiche les scripts du plan sélectionné ; « ↩ Annuler ce plan » prépare les opérations inverses, avec aperçu avant exécution.
• « 📂 Dossier » ouvre le dossier de travail de l'outil.
• Le journal à droite de la fenêtre est partagé par tous les onglets ; « 🗑 » le vide à l'écran sans toucher au journal d'audit enregistré sur disque.
'@ }
$script:HelpTopics['search'] = @{ Title = 'Syntaxe de recherche et sélection'; Text = @'
Valable pour les utilisateurs, les groupes et la liste de groupes de l'attribution en masse.

• Plusieurs valeurs : séparez par « ; »  (ex. Dupont; Martin; Durand   ou   g_lyon; g_cluses).
• Joker « * » : g_*_RSS trouve g_lyon_RSS. Sans joker, la recherche porte sur une partie du texte.
• Groupes : le nom est cherché dans le nom ET dans le login du groupe.
• Entrée dans un champ lance la recherche.
• Les éléments cochés sont conservés d'une recherche à l'autre (en tête de liste). « ✗ Aucun » puis une nouvelle recherche repart de zéro.
• Les filtres locaux ne relancent pas d'appel AD. Le nombre maximum de résultats se règle dans Outils > Paramètres AD.
'@ }
$script:HelpTopics['security'] = @{ Title = 'Sécurité : plan, simulation, rollback'; Text = @'
• Aucune écriture dans l'AD ou sur le NAS sans plan d'exécution validé : aperçu des opérations, script aller, script retour.
• « Simuler » déroule le plan sans rien modifier ; « Exécuter » applique réellement et enregistre automatiquement le rollback. Outils > Simulation globale force le mode simulation partout.
• Groupes privilégiés (adminCount, RID sensibles, BUILTIN, liste configurable dans Paramètres AD) : bloqués par défaut, avec seconde confirmation explicite.
• Les comptes sont résolus de façon exacte (jamais « premier résultat »).
• « ■ Annuler » arrête une opération après l'étape en cours ; les étapes déjà réalisées restent appliquées (voir le rollback).
• Tout est tracé dans le journal d'audit (%APPDATA%\NasRights).
'@ }
$script:HelpTopics['files'] = @{ Title = 'Où sont mes fichiers ?'; Text = @'
Dossier de travail : %APPDATA%\NasRights  (Fichier > Ouvrir le dossier des journaux)
   • config.json : serveurs NAS, profils, paramètres AD (Aide > Dépannage > Ouvrir config.json)
   • journal_AAAAMMJJ.log : journal affiché ; audit_AAAAMMJJ.jsonl : journal d'audit
   • plans : plans exécutés, scripts aller et rollback

Exports (XLSX, CSV, HTML) : C:\Reports. Si ce dossier n'est pas accessible en écriture, repli sur %APPDATA%\NasRights\Rapports avec un avertissement.

Réglages utiles dans config.json (section Ad) :
   • MaxResults, BatchSize, ProtectedGroups
   • FastIndirect : groupes indirects via tokenGroups ($false = calcul complet, plus lent, inclut les listes de distribution)
   • RecentAuditPaths : historique de l'audit des accès
'@ }
$script:HelpTopics['trouble'] = @{ Title = 'Problèmes courants et solutions'; Text = @'
• Mode démo au lancement : le module ActiveDirectory (RSAT) est absent ou le contrôleur de domaine est injoignable. Lancez Aide > Dépannage > Vérifier les prérequis.
• « Serveur injoignable (TCP 445) » : vérifiez le nom (DNS), le pare-feu et que le serveur de fichiers est démarré. « Tester l'accès » (onglet Auditer un dossier) donne le détail.
• Accès refusé / ACL illisible : le droit « Lecture des autorisations » est nécessaire ; pour le déploiement NAS, lancez l'outil en administrateur.
• Groupe introuvable : l'outil ne crée pas de groupes. Créez-le dans l'AD puis Outils > Recharger les groupes AD.
• Résultats incomplets : le nombre maximum de résultats se règle dans Outils > Paramètres AD.
• Chargement lent des groupes d'un utilisateur : vérifiez FastIndirect dans config.json (voir « Où sont mes fichiers ? »).
• « Une opération est déjà en cours » : attendez la fin ou utilisez « ■ Annuler ».
• Signaler un problème : Aide > Dépannage > Copier les informations de diagnostic, puis joindre le journal d'audit du jour.
'@ }

# Rubrique correspondant à l'onglet actif (touche F1)
# ---- Gestion NAS : menu déroulant « Vue » <-> section affichée (TabNas) ----
$script:NasViewHints = @(
    "Attribuer ou retirer les groupes d'un profil NAS (g_site_profil) pour des utilisateurs.",
    "Créer l'arborescence d'un NAS et appliquer le modèle de droits NTFS (pré-contrôle, simulation, rollback).",
    "Analyser en lecture seule qui a accès à quoi sur le NAS cible."
)
# Liste déroulante de Gestion NAS -> section affichée (TabNas) et texte d'aide de l'action.
function Set-NasViewFromCombo {
    $i = [int]$CmbNasView.SelectedIndex
    if ($i -lt 0) { return }
    if ([int]$TabNas.SelectedIndex -ne $i) { $TabNas.SelectedIndex = $i }
    $LblNasViewHint.Text = $script:NasViewHints[$i]
}
# Section affichée de Gestion NAS (TabNas) -> liste déroulante et texte d'aide, quand le code change de section.
function Set-NasComboFromTab {
    $i = [int]$TabNas.SelectedIndex
    if ($i -lt 0 -or $i -ge $script:NasViewHints.Count) { return }
    if ([int]$CmbNasView.SelectedIndex -ne $i) { $CmbNasView.SelectedIndex = $i }
    $LblNasViewHint.Text = $script:NasViewHints[$i]
}

# Clé de la rubrique d'aide de l'onglet (et de l'action Gestion NAS) actuellement affiché ; utilisée par F1.
function Get-HelpKeyForCurrentTab {
    switch ([int]$TabMain.SelectedIndex) {
        0 { switch ([int]$TabNas.SelectedIndex) { 0 { 'nas-acces' } 1 { 'nas-deploy' } default { 'nas-lecture' } } }
        1 { 'audit' }
        2 { 'users' }
        3 { 'groups' }
        default { 'journal' }
    }
}

# Vrai si la session est exécutée en administrateur.
function Test-IsElevated { try { ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) } catch { $false } }

# Vérification des prérequis : une ligne par contrôle (✔ OK, ⚠ à surveiller, ✖ bloquant)
function Get-PrereqReport {
    $ok = '✔'; $wa = '⚠'; $ko = '✖'
    $L = New-Object System.Collections.Generic.List[string]
    $psv = $PSVersionTable.PSVersion
    $L.Add("$(if ([version]"$($psv.Major).$($psv.Minor)" -ge [version]'5.1') { $ok } else { $ko })  Windows PowerShell $psv (5.1 ou supérieur requis)")
    $sta = ([Threading.Thread]::CurrentThread.ApartmentState -eq 'STA')
    $L.Add("$(if ($sta) { $ok } else { $ko })  Mode STA (exigé par l'interface WPF)")
    $mod = (@(Get-Module -ListAvailable -Name ActiveDirectory).Count -gt 0)
    $L.Add("$(if ($mod) { $ok } else { $ko })  Module ActiveDirectory (RSAT) : $(if ($mod) { 'installé' } else { 'absent, installer les outils RSAT Active Directory' })")
    if ($script:DemoMode) { $L.Add("$wa  Mode démo actif : aucune connexion à l'AD ni aux serveurs, données fictives") }
    else {
        try { $d = Get-ADDomain -Server $script:AdServer -ErrorAction Stop; $L.Add("$ok  Contrôleur de domaine $($script:AdServer) joignable : domaine $($d.DNSRoot)") }
        catch { $L.Add("$ko  Contrôleur de domaine $($script:AdServer) injoignable : $($_.Exception.Message)") }
        $srv = "$($script:Config.Nas.Server)"
        if ($srv) { $L.Add("$(if (Test-TcpPort $srv 445) { $ok + "  Serveur NAS $srv joignable en SMB (TCP 445)" } else { $wa + "  Serveur NAS $srv injoignable en SMB (TCP 445) : vérifier le nom, le pare-feu, le service" })") }
    }
    $adm = Test-IsElevated
    $L.Add("$(if ($adm) { $ok } else { $wa })  Session $(if ($adm) { 'élevée (administrateur)' } else { 'non élevée : le déploiement NAS (propriétaire, partage SMB) peut échouer' })")
    try { $rd = Get-ReportDir; $L.Add("$ok  Dossier d'export accessible en écriture : $rd") } catch { $L.Add("$ko  $($_.Exception.Message)") }
    $L.Add("$(if (Test-Path -LiteralPath $script:ConfigPath) { $ok } else { $wa })  Configuration : $($script:ConfigPath)")
    $bg = ($null -ne $script:BgRs -and $script:BgRs.RunspaceStateInfo.State -eq 'Opened')
    $L.Add("$(if ($bg) { $ok } else { $wa })  Moteur de tâches d'arrière-plan : $(if ($bg) { 'prêt (module AD préchargé)' } else { 'non préchargé (créé à la première tâche)' })")
    $L.Add("$(if ($script:GlobalSim) { $wa } else { $ok })  Simulation globale : $(if ($script:GlobalSim) { 'ACTIVE, aucune écriture ne sera faite' } else { 'désactivée' })")
    $L -join "`n"
}

# Informations de diagnostic à joindre à un signalement (aucun secret)
function Get-DiagnosticText {
    @(
        "Gestionnaire-AD : diagnostic du $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
        "PowerShell : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))",
        "Système : $([Environment]::OSVersion.VersionString)",
        "Utilisateur : $env:USERDOMAIN\$env:USERNAME | session élevée : $(Test-IsElevated)",
        "Mode : $(if ($script:DemoMode) { 'DÉMO' } else { 'réel' }) | simulation globale : $($script:GlobalSim)",
        "Contrôleur de domaine : $($script:AdServer) (source : $($script:DcSource)) | domaine NetBIOS : $($script:NetBios)",
        "Serveur NAS par défaut : $($script:Config.Nas.Server) | serveurs proposés : $(@($script:Config.Nas.Servers) -join ', ')",
        "Paramètres AD : lot = $($script:Config.Ad.BatchSize) | max résultats = $($script:Config.Ad.MaxResults) | groupes indirects rapides = $(Get-FastIndirect)",
        "Dossier de travail : $($script:AppDir)",
        "Configuration : $($script:ConfigPath)",
        "Exports : $($script:ReportDir)"
    ) -join "`n"
}

# Texte de la fenêtre « À propos » : nom, version, rôle des onglets, contrôleur de domaine et dossiers.
function Get-AboutText {
    @"
Gestionnaire-AD : console d'administration des droits NAS et des utilisateurs / groupes Active Directory.
Version : v4

Gestion NAS : attribution des profils (g_<site>_<profil>), déploiement des arborescences et droits NTFS, analyse d'accès du NAS.
Auditer un dossier : audit NTFS d'un serveur de fichiers (chemin réseau saisi).
Gestion des utilisateurs / des groupes : recherche, appartenances, attribution en masse, audit, exports.
Journal & scripts : plans exécutés, scripts aller / retour, annulation.

Chaque écriture passe par un plan d'exécution avec aperçu, simulation et rollback.

PowerShell : $($PSVersionTable.PSVersion)
Contrôleur de domaine : $($script:AdServer) (domaine $($script:NetBios))
Dossier de travail : $($script:AppDir)
Exports : $($script:ReportDir)

Aide : touche F1 (rubrique de l'onglet actif) ou menu Aide.
"@
}

# Fenêtre d'aide : avec une clé de rubrique, la liste « Rubrique » permet de parcourir toutes les rubriques ; sinon texte libre
function Show-HelpDialog([string]$Key = '', [string]$Title = '', [string]$Text = '') {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Aide - Gestionnaire-AD" Width="760" Height="600" MinWidth="520" MinHeight="360" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <DockPanel Grid.Row="0" Margin="0,0,0,10">
      <ComboBox x:Name="CmbTopic" DockPanel.Dock="Right" Width="290" Margin="12,0,0,0" VerticalAlignment="Center" ToolTip="Parcourir les rubriques d'aide sans fermer la fenêtre."/>
      <TextBlock x:Name="LblTitle" FontSize="18" FontWeight="SemiBold" Foreground="#1B1B1B" TextWrapping="Wrap" VerticalAlignment="Center"/>
    </DockPanel>
    <Border Grid.Row="1" Background="White" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="4">
      <TextBox x:Name="TxtHelp" IsReadOnly="True" TextWrapping="Wrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" BorderThickness="0" Background="Transparent" Padding="12" FontSize="13"/>
    </Border>
    <StackPanel Grid.Row="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
      <Button x:Name="BtnCopy" Content="📋 Copier" Margin="0,0,8,0" ToolTip="Copie le texte affiché dans le presse-papiers."/>
      <Button x:Name="BtnClose" Content="Fermer" IsCancel="True" IsDefault="True" ToolTip="Ferme la fenêtre d'aide."/>
    </StackPanel>
  </Grid>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'
    $lt = $w.FindName('LblTitle'); $tx = $w.FindName('TxtHelp'); $cmb = $w.FindName('CmbTopic'); $bc = $w.FindName('BtnCopy'); $bx = $w.FindName('BtnClose')
    foreach ($b in $bc, $bx) { $b.Style = $script:Win.FindResource('Btn') }
    $bc.Background = $script:BrushConv.ConvertFromString('#605E5C'); $bx.Background = $script:BrushConv.ConvertFromString('#0067C0')
    if ($Key -and $script:HelpTopics.Contains($Key)) {
        $idx = 0; $i = 0
        foreach ($k in $script:HelpTopics.Keys) { [void]$cmb.Items.Add([pscustomobject]@{ Key = $k; Title = $script:HelpTopics[$k].Title }); if ($k -eq $Key) { $idx = $i }; $i++ }
        $cmb.DisplayMemberPath = 'Title'
        $cmb.Add_SelectionChanged({ $it = $cmb.SelectedItem; if ($it) { $lt.Text = $script:HelpTopics[$it.Key].Title; $tx.Text = "$($script:HelpTopics[$it.Key].Text)".Trim(); $tx.ScrollToHome() } })
        $cmb.SelectedIndex = $idx
    } else { $cmb.Visibility = 'Collapsed'; $lt.Text = $Title; $tx.Text = "$Text".Trim() }
    $bc.Add_Click({ try { [Windows.Clipboard]::SetText($tx.Text) } catch { } })
    $bx.Add_Click({ $w.Close() })
    [void]$w.ShowDialog()
}

# Fenêtre « Paramètres AD » : groupes protégés supplémentaires, taille de lot, nombre maximum de résultats ;
# enregistre dans config.json.
function Show-AdSettingsDialog {
    $w = New-XamlObject @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Paramètres AD" Width="560" SizeToContent="Height" ResizeMode="NoResize" Background="#F3F3F3" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Window.Resources>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightBrushKey}" Color="#CCE4F7"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.HighlightTextBrushKey}" Color="#1B1B1B"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightBrushKey}" Color="#E5E5E5"/>
    <SolidColorBrush x:Key="{x:Static SystemColors.InactiveSelectionHighlightTextBrushKey}" Color="#1B1B1B"/>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="Background" Value="#FDFDFD"/><Setter Property="Foreground" Value="#1B1B1B"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.9"/></Trigger>
            <Trigger Property="IsPressed" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.75"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D1D1D1"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="6,4"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="TextBox">
          <Border x:Name="bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
            <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="bd" Property="BorderBrush" Value="#0067C0"/><Setter TargetName="bd" Property="BorderThickness" Value="1,1,1,2"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.6"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#1B1B1B"/><Setter Property="BorderBrush" Value="#D1D1D1"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="10,8"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="ToolTip">
          <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <ContentPresenter/>
          </Border>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="#0067C0"/><Setter Property="Background" Value="#E1E1E1"/><Setter Property="BorderThickness" Value="0"/>
    </Style>
  </Window.Resources>
  <StackPanel Margin="20">
    <TextBlock Text="Groupes protégés supplémentaires (un nom par ligne)" FontWeight="SemiBold" Margin="0,0,0,4"/>
    <TextBlock Text="Déjà protégés d'office : adminCount=1, Domain/Enterprise/Schema Admins, Administrators, Account/Server/Print/Backup Operators, etc. Les opérations sur ces groupes sont bloquées par défaut." TextWrapping="Wrap" Foreground="#605E5C" FontSize="11" Margin="0,0,0,6"/>
    <TextBox x:Name="TxtProt" AcceptsReturn="True" Height="100" FontFamily="Consolas" VerticalScrollBarVisibility="Auto" Padding="6,5"/>
    <DockPanel Margin="0,12,0,0"><TextBlock Text="Membres par lot (1 à 1000)" Width="260" VerticalAlignment="Center"/><TextBox x:Name="TxtBatch" Padding="6,5"/></DockPanel>
    <DockPanel Margin="0,8,0,0"><TextBlock Text="Plafond d'une recherche (100 à 200000)" Width="260" VerticalAlignment="Center"/><TextBox x:Name="TxtMax" Padding="6,5"/></DockPanel>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0"><Button x:Name="BtnCancel" Content="Annuler" Margin="0,0,8,0" ToolTip="Ferme sans enregistrer."/><Button x:Name="BtnOk" Content="Enregistrer" ToolTip="Enregistre : groupes protégés supplémentaires, taille de lot, nombre maximum de résultats."/></StackPanel>
  </StackPanel>
</Window>
'@
    $w.Owner = (Get-DlgOwner); $w.WindowStartupLocation = 'CenterOwner'
    $tp = $w.FindName('TxtProt'); $tb = $w.FindName('TxtBatch'); $tm = $w.FindName('TxtMax'); $ok = $w.FindName('BtnOk'); $cancel = $w.FindName('BtnCancel')
    $tp.Text = (@($script:Config.Ad.ProtectedGroups) -join "`r`n"); $tb.Text = "$($script:Config.Ad.BatchSize)"; $tm.Text = "$($script:Config.Ad.MaxResults)"
    foreach ($b in $ok, $cancel) { $b.Style = $script:Win.FindResource('Btn') }
    $ok.Background = $script:BrushConv.ConvertFromString('#0067C0'); $cancel.Background = $script:BrushConv.ConvertFromString('#605E5C')
    $ok.Add_Click({
        if ($tb.Text -notmatch '^\d{1,4}$' -or [int]$tb.Text -lt 1 -or [int]$tb.Text -gt 1000) { [void][Windows.MessageBox]::Show($w, 'Taille de lot : 1 à 1000.', 'Valeur invalide', 'OK', 'Warning'); return }
        if ($tm.Text -notmatch '^\d{3,6}$' -or [int]$tm.Text -lt 100 -or [int]$tm.Text -gt 200000) { [void][Windows.MessageBox]::Show($w, 'Plafond : 100 à 200000.', 'Valeur invalide', 'OK', 'Warning'); return }
        $script:Config.Ad.ProtectedGroups = @($tp.Text -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
        $script:Config.Ad.BatchSize = [int]$tb.Text; $script:Config.Ad.MaxResults = [int]$tm.Text
        $w.DialogResult = $true
    })
    $cancel.Add_Click({ $w.DialogResult = $false })
    if ($w.ShowDialog()) { Save-Config; Write-Log 'Paramètres AD enregistrés.' 'OK' }
}
 
# Initialise les listes des onglets Gestion des utilisateurs, Gestion des groupes et du journal (vides, avec leurs
# filtres), la date du journal et les compteurs.
function Initialize-AdUi {
    $DpJournal.SelectedDate = Get-Date
    $script:AdUsers = Set-ListSource $LvAdUsers @() $script:UserPred
    $script:AdGroups = Set-ListSource $LvAdGroups @() $null
    $script:GrFound = Set-ListSource $LvGrFound @() $null
    $script:GrMembers = Set-ListSource $LvGrMembers @() $script:MemberPred
    Update-AdStats
    Update-JournalView
}
#endregion
 
# Fin d'un déploiement NAS : audite chaque opération, construit le rollback (ACL d'avant déploiement), enregistre le
# plan et son résumé, puis rafraîchit le journal.
function Complete-NasDeploy($P, $Snap, $Res, [bool]$Sim) {
    try {
        $np = $script:LastNasPlan
        if (-not $np) { $np = New-Plan "Déploiement NAS $($P.Target.Root)" 'NAS' }
        foreach ($r in $Res) { Write-Audit ('NAS-' + $r.Action) "$($r.Path)" $(if ($r.Success) { if ($Sim) { 'SIMULATION' } else { 'OK' } } else { 'ERREUR' }) "$($r.Detail)" $np.Id }
        $rb = @($Snap | ForEach-Object { New-RestoreAclOp $_.Path $_.Sddl 'état avant déploiement' })
        $ko = @($Res | Where-Object { -not $_.Success }).Count
        $sum = "$(@($Res).Count - $ko) opération(s) réussie(s), $ko en échec$(if ($Sim) { ' [SIMULATION]' })"
        Save-PlanFiles $np $rb $sum
        Write-Audit 'NAS-PLAN' $np.Title $(if ($Sim) { 'SIMULATION' } elseif ($ko) { 'PARTIEL' } else { 'OK' }) $sum $np.Id
        $script:LastNasPlan = $null
        Update-JournalView
    } catch { Write-Log "Journalisation du déploiement impossible : $($_.Exception.Message)" 'WARN' }
}
 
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
$BtnCancel.Add_Click({ $script:Cancel = $true; if ($script:Job) { $script:Job.Sync.Cancel = $true }; Write-Log 'Annulation demandée : arrêt après l''étape en cours...' 'WARN' })
 
# ---- Menus ---------------------------------------------------------------------------------------
$MnuLogs.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$($script:AppDir)`"" })
$MnuReports.Add_Click({
    try { Start-Process explorer.exe -ArgumentList "`"$(Get-ReportDir)`"" } catch { Show-Msg $_.Exception.Message 'Dossier des rapports' 'Error' }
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
# Aide : rubriques (le Tag du menu porte la clé de rubrique)
$script:HelpMenu = [ordered]@{ MnuHelpAcces = 'nas-acces'; MnuHelpDeploy = 'nas-deploy'; MnuHelpNasAcces = 'nas-lecture'; MnuHelpAudit = 'audit'; MnuHelpUsers = 'users'; MnuHelpGroups = 'groups'; MnuHelpJournal = 'journal'; MnuHelpSearch = 'search'; MnuHelpSecurity = 'security'; MnuHelpFiles = 'files'; MnuHelpTrouble = 'trouble' }
foreach ($mn in $script:HelpMenu.Keys) { $mi = Get-Variable -Name $mn -ValueOnly; $mi.Tag = $script:HelpMenu[$mn]; $mi.Add_Click({ param($s, $e) & $script:SafeRun { Show-HelpDialog -Key "$($s.Tag)" } }) }
$MnuHelpTab.Add_Click({ & $script:SafeRun { Show-HelpDialog -Key (Get-HelpKeyForCurrentTab) } })
$script:Win.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'F1') { $e.Handled = $true; & $script:SafeRun { Show-HelpDialog -Key (Get-HelpKeyForCurrentTab) } } })
# Préchargement de la liste des groupes dès que l'onglet « Gestion des utilisateurs » est affiché (le gestionnaire de droits s'ouvre alors instantanément)
$TabMain.Add_SelectionChanged({ param($s, $e) if ($e.OriginalSource -eq $TabMain -and [int]$TabMain.SelectedIndex -eq 2) { & $script:SafeRun { Start-GroupsPrefetch } } })
$MnuPrereq.Add_Click({ & $script:SafeRun { Show-HelpDialog -Title 'Vérification des prérequis' -Text (Get-PrereqReport) } })
$MnuDiag.Add_Click({ & $script:SafeRun { [Windows.Clipboard]::SetText((Get-DiagnosticText)); Write-Log 'Informations de diagnostic copiées dans le presse-papiers.' 'OK'; Show-Msg "Les informations de diagnostic sont dans le presse-papiers.`nCollez-les dans votre signalement (aucun mot de passe ni secret inclus)." 'Diagnostic copié' 'Information' } })
$MnuOpenCfg.Add_Click({ & $script:SafeRun { if (Test-Path -LiteralPath $script:ConfigPath) { Start-Process notepad.exe -ArgumentList "`"$($script:ConfigPath)`"" } else { Show-Msg "config.json n'existe pas encore : $($script:ConfigPath)" 'Configuration' 'Information' } } })
$MnuOpenAudit.Add_Click({ & $script:SafeRun {
    $f = Join-Path $script:AppDir ('audit_{0:yyyyMMdd}.jsonl' -f (Get-Date))
    if (Test-Path -LiteralPath $f) { Start-Process notepad.exe -ArgumentList "`"$f`"" } else { Show-Msg "Aucune action enregistrée aujourd'hui (journal d'audit absent) :`n$f" 'Journal d''audit' 'Information' }
} })
$MnuAboutApp.Add_Click({ & $script:SafeRun { Show-HelpDialog -Title 'À propos de Gestionnaire-AD' -Text (Get-AboutText) } })
$script:Win.Add_Closed({ Close-NasCim; Stop-GroupsPrefetch; try { if ($script:BgRs) { $script:BgRs.Close() } } catch { } })
 
# ---- AD : événements -------------------------------------------------------------------------------
[NasSel]::add_Changed([EventHandler]{ param($s, $e) $script:StatsTimer.Stop(); $script:StatsTimer.Start() })
$script:SafeRun = { param($Sb) try { & $Sb } catch { Set-NasBusy $false; Write-Log $_.Exception.Message 'ERR' } }
 
# Gestion des utilisateurs
$BtnAdSearch.Add_Click({ & $script:SafeRun { Start-AdUserSearch $false } })
$BtnAdLoadAll.Add_Click({ & $script:SafeRun { Start-AdUserSearch $true } })
foreach ($tb in $TxtAdNames, $TxtAdEmails, $TxtAdDepts, $TxtAdLogins) { $tb.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { & $script:SafeRun { Start-AdUserSearch $false } } }) }
$BtnAdUsersAll.Add_Click({ Set-AllSelected $script:AdUsers $true })
$BtnAdUsersNone.Add_Click({ Set-AllSelected $script:AdUsers $false })
$TxtAdUserFilter.Add_TextChanged({ $script:FUser.Text = $TxtAdUserFilter.Text.Trim(); $v = Get-View $script:AdUsers; if ($null -ne $v) { $v.Refresh() } })
$CmbAdUserState.Add_SelectionChanged({ $script:FUser.State = "$($CmbAdUserState.SelectedItem.Content)"; $v = Get-View $script:AdUsers; if ($null -ne $v) { $v.Refresh() } })
# Panneau « Droits de l'utilisateur » : un clic sur un nom affiche ses groupes
$LvAdUsers.Add_SelectionChanged({ if ($null -ne $LvAdUsers.SelectedItem) { & $script:SafeRun { Show-UserDetails $LvAdUsers.SelectedItem } } })
$BtnUsrRefresh.Add_Click({ & $script:SafeRun { Clear-LoadCache; Show-UserDetails $script:UsrCurrent } })
$BtnUsrRemove.Add_Click({ & $script:SafeRun { Start-UsrRemoveGroups } })
$BtnUsrFind.Add_Click({ & $script:SafeRun { Start-UsrGroupSearch } })
$TxtUsrFind.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { & $script:SafeRun { Start-UsrGroupSearch } } })
$BtnUsrAdd.Add_Click({ & $script:SafeRun { Start-UsrAddGroups } })
$BtnAdGroupSearch.Add_Click({ & $script:SafeRun { Start-AdGroupSearchUsersTab $false } })
$BtnAdGroupAll.Add_Click({ & $script:SafeRun { Start-AdGroupSearchUsersTab $true } })
$TxtAdGroupQuery.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { & $script:SafeRun { Start-AdGroupSearchUsersTab $false } } })
$BtnAdGroupsAll.Add_Click({ Set-AllSelected $script:AdGroups $true })
$BtnAdGroupsNone.Add_Click({ Set-AllSelected $script:AdGroups $false })
$BtnAdAssign.Add_Click({ & $script:SafeRun { Start-AdAssign 'Add' } })
$BtnAdRemove.Add_Click({ & $script:SafeRun { Start-AdAssign 'Remove' } })
$BtnAdCopy.Add_Click({ & $script:SafeRun { Start-AdCopyPermissions } })
$BtnAdManage.Add_Click({ & $script:SafeRun { Start-AdManage } })
$BtnAdAudit.Add_Click({ & $script:SafeRun { Start-AdAudit } })
$BtnAdExportGroups.Add_Click({ & $script:SafeRun { Start-ExportUserGroups } })
$BtnAdExportUsers.Add_Click({ & $script:SafeRun { Export-SelectedUsers } })
$BtnAdToNas.Add_Click({ & $script:SafeRun { Send-UsersToNasTab } })
 
# Gestion des groupes
$BtnGrSearch.Add_Click({ & $script:SafeRun { Start-GrSearch $false } })
$BtnGrAll.Add_Click({ & $script:SafeRun { Start-GrSearch $true } })
foreach ($tb in $TxtGrName, $TxtGrDesc) { $tb.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { & $script:SafeRun { Start-GrSearch $false } } }) }
$BtnGrClear.Add_Click({
    $TxtGrName.Clear(); $TxtGrDesc.Clear(); $TxtGrFoundFilter.Clear(); $CmbGrCat.SelectedIndex = 0; $CmbGrScope.SelectedIndex = 0
    $script:GrFound = Set-ListSource $LvGrFound @() $script:FoundPred; $script:GrMembers = Set-ListSource $LvGrMembers @() $script:MemberPred
    $script:GrCurrent = $null; $LblGrFound.Text = '0 résultat(s)'; $LblGrSelected.Text = 'Sélectionné : aucun'
    $LblGrMemName.Text = 'Aucun groupe sélectionné'; $LblGrMembers.Text = '0 membre(s)'
})
$TxtGrFoundFilter.Add_TextChanged({ $script:FFound.Text = $TxtGrFoundFilter.Text.Trim(); $v = Get-View $script:GrFound; if ($null -ne $v) { $v.Refresh() } })
$LvGrFound.Add_SelectionChanged({
    if ($null -ne $LvGrFound.SelectedItem) {
        $script:GrCurrent = $LvGrFound.SelectedItem
        $LblGrSelected.Text = "Sélectionné : $($script:GrCurrent.Name)"
        & $script:SafeRun { Start-GrMembersView }
    }
})
$ChkGrEffective.Add_Click({ & $script:SafeRun { Start-GrMembersView } })
$TxtGrMemberFilter.Add_TextChanged({ $script:FMember.Text = $TxtGrMemberFilter.Text.Trim(); $v = Get-View $script:GrMembers; if ($null -ne $v) { $v.Refresh() } })
$BtnGrMembersAll.Add_Click({ Set-AllSelected $script:GrMembers $true })
$BtnGrMembersNone.Add_Click({ Set-AllSelected $script:GrMembers $false })
$BtnGrAddUsers.Add_Click({ & $script:SafeRun { Start-GrAddUsers } })
$BtnGrRemove.Add_Click({ & $script:SafeRun { Start-GrRemoveMembers } })
$BtnGrRefresh.Add_Click({ & $script:SafeRun { Clear-LoadCache; Start-GrMembersView } })
$BtnGrExport.Add_Click({ & $script:SafeRun { Start-ExportGroupMembers } })
 
# Accès NAS
$BtnAccRun.Add_Click({ & $script:SafeRun { Start-NasAccess } })
$BtnAccExport.Add_Click({ & $script:SafeRun { Export-NasAccess } })

# Audit NTFS
$BtnNtfsRun.Add_Click({ & $script:SafeRun { Start-NtfsAudit } })
$BtnNtfsExport.Add_Click({ & $script:SafeRun { Export-NtfsAudit } })
$BtnNtfsClear.Add_Click({ Clear-NtfsAudit })
$BtnNtfsResetFilters.Add_Click({ $FilterNtfsFolder.Text = ''; $FilterNtfsGroup.Text = ''; $FilterNtfsUser.Text = ''; Update-NtfsView })
$script:NtfsFilterTimer.Add_Tick({ $script:NtfsFilterTimer.Stop(); Update-NtfsView })
foreach ($tb in $FilterNtfsFolder, $FilterNtfsGroup, $FilterNtfsUser) { $tb.Add_TextChanged({ $script:NtfsFilterTimer.Stop(); $script:NtfsFilterTimer.Start() }) }
$BtnNtfsBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Sélectionner le dossier racine à auditer'; $dlg.ShowNewFolderButton = $false
    if ($CmbNtfsRoot.Text -and (Test-Path -LiteralPath $CmbNtfsRoot.Text -PathType Container)) { $dlg.SelectedPath = $CmbNtfsRoot.Text }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $CmbNtfsRoot.Text = $dlg.SelectedPath }
})
$BtnNtfsTest.Add_Click({ & $script:SafeRun { Test-NtfsPath } })
$CmbNtfsRoot.ItemsSource = @($script:Config.Ad.RecentAuditPaths)
$CmbNtfsDepth.SelectedIndex = 2; $CmbNtfsScope.SelectedIndex = 0
$CmbNasView.Add_SelectionChanged({ param($s, $e) $e.Handled = $true; Set-NasViewFromCombo })
$TabNas.Add_SelectionChanged({ param($s, $e) if ($e.OriginalSource -eq $TabNas) { Set-NasComboFromTab } })
$CmbNasView.SelectedIndex = 0; Set-NasViewFromCombo
 
# Journal & scripts
$DpJournal.Add_SelectedDateChanged({ Update-JournalView })
$BtnJrRefresh.Add_Click({ Update-JournalView })
$TxtJrFilter.Add_TextChanged({ Update-JournalView })
$BtnJrFolder.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$($script:AppDir)`"" })
$BtnJrView.Add_Click({ $id = Get-SelectedPlanId; if ($id) { Show-ScriptViewer $id } else { Show-Msg 'Sélectionnez un plan dans la liste.' 'Sélection requise' } })
$LbPlans.Add_MouseDoubleClick({ $id = Get-SelectedPlanId; if ($id) { Show-ScriptViewer $id } })
$BtnJrRollback.Add_Click({ & $script:SafeRun { Start-PlanRollback } })
 
# Menus
$MnuAdSettings.Add_Click({ Show-AdSettingsDialog })
$MnuGlobalSim.Add_Click({
    $script:GlobalSim = [bool]$MnuGlobalSim.IsChecked
    $LblSim.Text = $(if ($script:GlobalSim) { 'SIMULATION GLOBALE' } else { '' })
    Write-Log "Simulation globale : $(if ($script:GlobalSim) { 'ACTIVÉE (aucune écriture AD / NAS)' } else { 'désactivée' })" $(if ($script:GlobalSim) { 'WARN' } else { 'INFO' })
    Write-Audit 'SETTING' 'simulation globale' $(if ($script:GlobalSim) { 'ON' } else { 'OFF' })
})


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
Initialize-AdUi
if (-not $script:DemoMode) { Initialize-BgRunspace }       # préchauffage du module AD pendant l'affichage de la fenêtre
[void]$script:Win.ShowDialog()
#endregion
