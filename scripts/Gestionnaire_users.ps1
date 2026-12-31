#Requires -Version 5.1
#Requires -Modules ActiveDirectory

<#
.SYNOPSIS
    AD Power Manager - Gestionnaire Complet Active Directory
.DESCRIPTION
    Outil professionnel pour gestion complete AD
    - Recherche multi-criteres utilisateurs et groupes
    - Operations en masse (multi-users x multi-groupes)
    - Audit complet avec export
    - Gestion des comptes verrouilles et deverrouillage
    - Reinitialisation de mots de passe
    - Copie de permissions entre utilisateurs
.VERSION
    3.5-Fixed - Enhanced Enterprise Edition
.FIXES
    [BUG#1]  TYPE_ALREADY_EXISTS : Add-Type protege par if (-not ([PSTypeName]'...').Type)
    [BUG#2]  Boutons debordants  : Width fixe supprime, orientation Vertical dans le panneau recherche
    [BUG#3]  Textes invisibles   : FontSize harmonise, textes courts et lisibles
    [BUG#4]  Gras excessif       : FontWeight Normal partout (sauf titres de section)
    [OPT#1]  Collections         : @() remplace par [System.Collections.Generic.List[T]]
    [OPT#2]  Deduplication       : HashSet[string] au lieu de hashtable @{}
    [OPT#3]  Fonctions unifiees  : Execute-MassAssignment + Execute-MassRemoval -> Invoke-MassOperation
    [OPT#4]  Fonctions unifiees  : Enable/Disable/Unlock -> Invoke-AccountAction
    [OPT#5]  Helper              : New-UserItem + New-GroupItem factorisent la construction des objets
    [OPT#6]  Style Fluent        : ControlTemplate boutons avec hover/press/disabled
    [OPT#7]  Barre de statut     : couleur dynamique (vert=pret, indigo=occupe)
    [OPT#8]  Admin check         : verification droits admin au demarrage
#>

Set-StrictMode -Off
$ErrorActionPreference = "Continue"

# ══════════════════════════════════════════════════════════════════
# ASSEMBLIES
# ══════════════════════════════════════════════════════════════════
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName System.Windows.Forms
Import-Module ActiveDirectory -ErrorAction Stop

# ══════════════════════════════════════════════════════════════════
# VERIFICATION DROITS ADMINISTRATEUR
# ══════════════════════════════════════════════════════════════════
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    [System.Windows.MessageBox]::Show(
        "Ce script necessite des privileges administratifs.`nVeuillez le relancer en tant qu'administrateur.",
        "Privileges insuffisants", "OK", "Warning"
    )
    exit
}

# ══════════════════════════════════════════════════════════════════
# CORRECTION BUG#1 : Classes C# protegees contre la redefinition
# ══════════════════════════════════════════════════════════════════
if (-not ([System.Management.Automation.PSTypeName]'UserItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;

public class UserItem : INotifyPropertyChanged {
    private bool _sel;
    public string Name           { get; set; }
    public string SamAccountName { get; set; }
    public string Email          { get; set; }
    public string Department     { get; set; }
    public string Title          { get; set; }
    public string DN             { get; set; }
    public bool   Enabled        { get; set; }
    public bool   LockedOut      { get; set; }

    public bool IsSelected {
        get { return _sel; }
        set {
            if (_sel != value) {
                _sel = value;
                var h = PropertyChanged;
                if (h != null) h(this, new PropertyChangedEventArgs("IsSelected"));
            }
        }
    }
    public event PropertyChangedEventHandler PropertyChanged;
}
"@ -ErrorAction SilentlyContinue
}

if (-not ([System.Management.Automation.PSTypeName]'GroupItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;

public class GroupItem : INotifyPropertyChanged {
    private bool _sel;
    public string Name        { get; set; }
    public string DN          { get; set; }
    public string Scope       { get; set; }
    public string Category    { get; set; }
    public int    MemberCount { get; set; }
    public string ScopeColor  { get; set; }
    public string Description { get; set; }

    public bool IsSelected {
        get { return _sel; }
        set {
            if (_sel != value) {
                _sel = value;
                var h = PropertyChanged;
                if (h != null) h(this, new PropertyChangedEventArgs("IsSelected"));
            }
        }
    }
    public event PropertyChangedEventHandler PropertyChanged;
}
"@ -ErrorAction SilentlyContinue
}

# ══════════════════════════════════════════════════════════════════
# CORRECTION BUG#2+3+4 : XAML avec boutons non-debordants,
#   textes courts, FontWeight Normal, style Fluent
# ══════════════════════════════════════════════════════════════════
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="AD Power Manager v3.5"
        Height="920" Width="1800"
        MinHeight="700" MinWidth="1200"
        WindowStartupLocation="CenterScreen"
        Background="#FFF1F5F9">

  <Window.Resources>

    <!-- BOUTONS : template Fluent avec effets hover/press/disabled -->
    <Style TargetType="Button">
      <Setter Property="Padding"         Value="10,6"/>
      <Setter Property="Margin"          Value="0,2"/>
      <Setter Property="FontWeight"      Value="Normal"/>
      <Setter Property="FontSize"        Value="12"/>
      <Setter Property="Cursor"          Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}"
                    CornerRadius="5" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="bd" Property="Opacity" Value="0.82"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="bd" Property="Opacity" Value="0.65"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="bd" Property="Opacity" Value="0.40"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Padding"         Value="7,5"/>
      <Setter Property="Margin"          Value="0,2"/>
      <Setter Property="BorderBrush"     Value="#FFE2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontSize"        Value="12"/>
      <Setter Property="FontWeight"      Value="Normal"/>
      <Setter Property="Background"      Value="White"/>
    </Style>

    <Style TargetType="GroupBox">
      <Setter Property="Foreground"      Value="#FF334155"/>
      <Setter Property="BorderBrush"     Value="#FFE2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding"         Value="10"/>
      <Setter Property="Margin"          Value="4"/>
      <Setter Property="FontWeight"      Value="Normal"/>
      <Setter Property="FontSize"        Value="12"/>
      <Setter Property="Background"      Value="White"/>
    </Style>

    <Style TargetType="CheckBox">
      <Setter Property="FontSize"   Value="11"/>
      <Setter Property="FontWeight" Value="Normal"/>
      <Setter Property="Margin"     Value="0,3"/>
    </Style>

    <Style TargetType="ComboBox">
      <Setter Property="FontSize"   Value="12"/>
      <Setter Property="FontWeight" Value="Normal"/>
    </Style>

  </Window.Resources>

  <Grid Margin="8">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <!-- ═══ HEADER ═══ -->
    <Border Grid.Row="0" Background="#FF1E3A5F" CornerRadius="8" Padding="16,12" Margin="0,0,0,8">
      <Border.Effect><DropShadowEffect ShadowDepth="2" BlurRadius="8" Opacity="0.18" Color="Black"/></Border.Effect>
      <Grid>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="AD Power Manager" FontSize="22" FontWeight="SemiBold" Foreground="White"/>
          <Border Background="#FF2D5A8E" CornerRadius="4" Padding="8,3" Margin="12,0,0,0" VerticalAlignment="Center">
            <TextBlock Text="v3.5 Enterprise" FontSize="11" Foreground="#FFB0C8E8"/>
          </Border>
        </StackPanel>
        <StackPanel HorizontalAlignment="Right" VerticalAlignment="Center">
          <TextBlock Text="Domaine AD" FontSize="10" Foreground="#FF94B8D8"/>
          <TextBlock x:Name="lblDomain" Text="Chargement..." FontSize="13" FontWeight="SemiBold" Foreground="White"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- ═══ TABLEAU DE BORD ═══ -->
    <Border Grid.Row="1" Background="White" CornerRadius="6" Padding="8" Margin="0,0,0,8">
      <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="5" Opacity="0.07" Color="Black"/></Border.Effect>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <Border Grid.Column="0" Background="#FFEEF2FF" CornerRadius="5" Padding="10,7" Margin="3,0">
          <StackPanel>
            <TextBlock Text="UTIL. SELECTIONNES" FontSize="9" Foreground="#FF4F46E5"/>
            <TextBlock x:Name="lblUsersStat" Text="0" FontSize="22" FontWeight="Normal" Foreground="#FF4F46E5" Margin="0,2,0,0"/>
          </StackPanel>
        </Border>

        <Border Grid.Column="1" Background="#FFF0FDF4" CornerRadius="5" Padding="10,7" Margin="3,0">
          <StackPanel>
            <TextBlock Text="GROUPES SELECT." FontSize="9" Foreground="#FF059669"/>
            <TextBlock x:Name="lblGroupsStat" Text="0" FontSize="22" FontWeight="Normal" Foreground="#FF059669" Margin="0,2,0,0"/>
          </StackPanel>
        </Border>

        <Border Grid.Column="2" Background="#FFFEFCE8" CornerRadius="5" Padding="10,7" Margin="3,0">
          <StackPanel>
            <TextBlock Text="OPERATIONS" FontSize="9" Foreground="#FFD97706"/>
            <TextBlock x:Name="lblOperationsStat" Text="0" FontSize="22" FontWeight="Normal" Foreground="#FFD97706" Margin="0,2,0,0"/>
          </StackPanel>
        </Border>

        <Border Grid.Column="3" Background="#FFFEF2F2" CornerRadius="5" Padding="10,7" Margin="3,0">
          <StackPanel>
            <TextBlock Text="VERROUILLES" FontSize="9" Foreground="#FFEF4444"/>
            <TextBlock x:Name="lblLockedStat" Text="0" FontSize="22" FontWeight="Normal" Foreground="#FFEF4444" Margin="0,2,0,0"/>
          </StackPanel>
        </Border>

        <Border Grid.Column="4" Background="#FFF5F3FF" CornerRadius="5" Padding="10,7" Margin="3,0">
          <StackPanel>
            <TextBlock Text="TOTAL AD" FontSize="9" Foreground="#FF7C3AED"/>
            <TextBlock x:Name="lblTotalStat" Text="..." FontSize="12" FontWeight="Normal" Foreground="#FF7C3AED" Margin="0,5,0,0"/>
          </StackPanel>
        </Border>
      </Grid>
    </Border>

    <!-- ═══ CONTENU PRINCIPAL ═══ -->
    <Grid Grid.Row="2">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="300"/>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="310"/>
      </Grid.ColumnDefinitions>

      <!-- COL 0 : RECHERCHE UTILISATEURS
           CORRECTION BUG#2 : boutons en Vertical, pas de Width fixe
           CORRECTION BUG#3 : textes courts lisibles
           CORRECTION BUG#4 : FontWeight Normal -->
      <GroupBox Grid.Column="0" Header="Recherche utilisateurs">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>

          <!-- Boutons en haut, empiles verticalement -->
          <StackPanel Grid.Row="0" Margin="0,0,0,8">
            <Button x:Name="btnSearchUsers"  Content="Rechercher"   Background="#FF4F46E5" Foreground="White" Height="34"/>
            <Button x:Name="btnLoadAllUsers" Content="Charger tous" Background="#FF0891B2" Foreground="White" Height="34"/>
            <CheckBox x:Name="chkActiveOnly"  Content="Comptes actifs uniquement"      IsChecked="True" Margin="2,6,0,0"/>
            <CheckBox x:Name="chkLockedOnly"  Content="Comptes verrouilles uniquement"  Margin="2,2,0,0"/>
            <ProgressBar x:Name="pbUsers" Height="3" Margin="0,6,0,0" Visibility="Collapsed"
                         Foreground="#FF4F46E5" Background="#FFE0E7FF"/>
          </StackPanel>

          <!-- Criteres de recherche -->
          <StackPanel Grid.Row="1">
            <TextBlock Text="Criteres (separes par ;)" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
            <TextBlock Text="Nom / Prenom:"  FontSize="11" Margin="0,0,0,2"/>
            <TextBox x:Name="txtSearchNames"  Height="40" TextWrapping="Wrap" AcceptsReturn="True" ToolTip="Ex: Dupont; Martin; Jean"/>
            <TextBlock Text="Email:"         FontSize="11" Margin="0,5,0,2"/>
            <TextBox x:Name="txtSearchEmails" Height="40" TextWrapping="Wrap" AcceptsReturn="True" ToolTip="Ex: jean@domaine.fr"/>
            <TextBlock Text="Departement:"  FontSize="11" Margin="0,5,0,2"/>
            <TextBox x:Name="txtSearchDepts"  Height="40" TextWrapping="Wrap" AcceptsReturn="True" ToolTip="Ex: Informatique; RH"/>
            <TextBlock Text="Login (SAM):"  FontSize="11" Margin="0,5,0,2"/>
            <TextBox x:Name="txtSearchLogins" Height="40" TextWrapping="Wrap" AcceptsReturn="True" ToolTip="Ex: jdupont"/>
          </StackPanel>

          <!-- Compteurs resultats -->
          <Border Grid.Row="2" Background="#FFF8FAFC" CornerRadius="4" Padding="8" Margin="0,8,0,0">
            <StackPanel>
              <TextBlock x:Name="lblUserResults"  Text="Resultats: 0"   FontSize="11" Foreground="#FF475569"/>
              <TextBlock x:Name="lblUserSelected" Text="Selectionnes: 0" FontSize="10" Foreground="#FF64748B" Margin="0,4,0,0"/>
            </StackPanel>
          </Border>

          <!-- Boutons selection - courts, lisibles -->
          <StackPanel Grid.Row="3" Margin="0,6,0,0">
            <Button x:Name="btnSelectAllUsers" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="28" FontSize="11"/>
            <Button x:Name="btnClearUsers"     Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="28" FontSize="11"/>
            <Button x:Name="btnExportUsers"    Content="Exporter"            Background="#FF10B981" Foreground="White" Height="28" FontSize="11"/>
          </StackPanel>
        </Grid>
      </GroupBox>

      <!-- COL 1 : LISTE UTILISATEURS -->
      <GroupBox Grid.Column="1" Header="Utilisateurs trouves">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <Grid Grid.Row="0" Margin="0,0,0,6">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="110"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="txtFilterUsers" Grid.Column="0" Height="30" Text="Filtrer..." Foreground="#FF9CA3AF"/>
            <ComboBox x:Name="cmbUserFilter" Grid.Column="1" Height="30" SelectedIndex="0" Margin="5,0,0,0">
              <ComboBoxItem Content="Tous"/>
              <ComboBoxItem Content="Actifs"/>
              <ComboBoxItem Content="Desactives"/>
              <ComboBoxItem Content="Verrouilles"/>
            </ComboBox>
          </Grid>

          <ListView x:Name="lvUsers" Grid.Row="1"
                    Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1">
            <ListView.View>
              <GridView>
                <GridViewColumn Header=" " Width="30">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Nom complet" Width="170">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <TextBlock Text="{Binding Name}" FontWeight="Normal" Foreground="#FF1E293B"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Login"  DisplayMemberBinding="{Binding SamAccountName}" Width="100"/>
                <GridViewColumn Header="Email"  DisplayMemberBinding="{Binding Email}"          Width="170"/>
                <GridViewColumn Header="Dept."  DisplayMemberBinding="{Binding Department}"     Width="110"/>
                <GridViewColumn Header="Titre"  DisplayMemberBinding="{Binding Title}"          Width="120"/>
                <GridViewColumn Header="Actif"  Width="42">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <TextBlock Text="{Binding Enabled}" FontSize="9" HorizontalAlignment="Center" Foreground="#FF475569"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Lock" Width="38">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <TextBlock Text="{Binding LockedOut}" FontSize="9" HorizontalAlignment="Center" Foreground="#FFEF4444"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
              </GridView>
            </ListView.View>
          </ListView>
        </Grid>
      </GroupBox>

      <!-- COL 2 : LISTE GROUPES -->
      <GroupBox Grid.Column="2" Header="Groupes disponibles">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,6">
            <Button x:Name="btnLoadGroups" Content="Charger groupes" Background="#FF7C3AED" Foreground="White" Height="34" Padding="12,6"/>
            <TextBlock x:Name="lblGroupCount" Text="0 groupes" VerticalAlignment="Center" Margin="10,0,0,0" FontSize="11" Foreground="#FF64748B"/>
          </StackPanel>

          <Grid Grid.Row="1" Margin="0,0,0,6">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="108"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="txtFilterGroups" Grid.Column="0" Height="30" Text="Filtrer groupes..." Foreground="#FF9CA3AF"/>
            <ComboBox x:Name="cmbGroupScope" Grid.Column="1" Height="30" SelectedIndex="0" Margin="5,0,0,0">
              <ComboBoxItem Content="Tous"/>
              <ComboBoxItem Content="Global"/>
              <ComboBoxItem Content="Universal"/>
              <ComboBoxItem Content="DomainLocal"/>
            </ComboBox>
          </Grid>

          <ListView x:Name="lvGroups" Grid.Row="2"
                    Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1">
            <ListView.View>
              <GridView>
                <GridViewColumn Header=" " Width="30">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Nom du groupe" Width="210">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <TextBlock Text="{Binding Name}" FontWeight="Normal" Foreground="#FF1E293B"/>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Scope" Width="80">
                  <GridViewColumn.CellTemplate><DataTemplate>
                    <Border Background="{Binding ScopeColor}" CornerRadius="3" Padding="4,2">
                      <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" HorizontalAlignment="Center"/>
                    </Border>
                  </DataTemplate></GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Type"    DisplayMemberBinding="{Binding Category}"    Width="75"/>
                <GridViewColumn Header="Membres" DisplayMemberBinding="{Binding MemberCount}" Width="58"/>
              </GridView>
            </ListView.View>
          </ListView>
        </Grid>
      </GroupBox>

      <!-- COL 3 : ACTIONS + JOURNAL -->
      <GroupBox Grid.Column="3" Header="Actions et Journal">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <ScrollViewer Grid.Row="0" VerticalScrollBarVisibility="Auto" MaxHeight="490">
            <StackPanel Margin="0,0,3,0">

              <TextBlock Text="Operations groupes" FontSize="10" Foreground="#FF64748B" Margin="0,4,0,5"/>
              <Button x:Name="btnSelectAllGroups" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="28" FontSize="11"/>
              <Button x:Name="btnClearGroups"     Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="28" FontSize="11"/>

              <Separator Margin="0,10,0,10" Background="#FFE2E8F0"/>

              <TextBlock Text="Executer" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,5"/>
              <Button x:Name="btnAssign" Content="Attribuer groupes" Background="#FF16A34A" Foreground="White" Height="42" FontSize="13"/>
              <Button x:Name="btnRemove" Content="Retirer groupes"   Background="#FFDC2626" Foreground="White" Height="42" FontSize="13"/>

              <Separator Margin="0,10,0,10" Background="#FFE2E8F0"/>

              <TextBlock Text="Gestion comptes" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,5"/>
              <Button x:Name="btnUnlockAccounts"  Content="Deverrouiller"   Background="#FFEA580C" Foreground="White" Height="34"/>
              <Button x:Name="btnResetPassword"   Content="Reinit. MDP"     Background="#FFDB2777" Foreground="White" Height="34"/>
              <Button x:Name="btnEnableAccounts"  Content="Activer comptes" Background="#FF059669" Foreground="White" Height="30"/>
              <Button x:Name="btnDisableAccounts" Content="Desactiver"      Background="#FFDC2626" Foreground="White" Height="30"/>

              <Separator Margin="0,10,0,10" Background="#FFE2E8F0"/>

              <TextBlock Text="Utilitaires" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,5"/>
              <Button x:Name="btnAuditUser"          Content="Audit utilisateur"    Background="#FF0891B2" Foreground="White" Height="34"/>
              <Button x:Name="btnCopyPermissions"    Content="Copier permissions"   Background="#FF7C3AED" Foreground="White" Height="34"/>
              <Button x:Name="btnFindLockedAccounts" Content="Trouver verrouilles"  Background="#FF9F1239" Foreground="White" Height="30"/>

              <Separator Margin="0,10,0,10" Background="#FFE2E8F0"/>

              <TextBlock Text="Exports" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,5"/>
              <Button x:Name="btnExportReport" Content="Exporter rapport" Background="#FF10B981" Foreground="White" Height="30"/>
              <Button x:Name="btnClearLog"     Content="Effacer journal"  Background="#FF94A3B8" Foreground="White" Height="28" FontSize="11"/>

            </StackPanel>
          </ScrollViewer>

          <!-- Journal -->
          <Border Grid.Row="1" BorderBrush="#FFE2E8F0" BorderThickness="1" CornerRadius="4" Margin="0,8,0,0">
            <TextBox x:Name="txtLog" IsReadOnly="True" TextWrapping="Wrap"
                     VerticalScrollBarVisibility="Auto" AcceptsReturn="True"
                     Background="#FFF8FAFC" Foreground="#FF334155"
                     FontFamily="Consolas" FontSize="10" BorderThickness="0" Padding="6"/>
          </Border>
        </Grid>
      </GroupBox>

    </Grid>

    <!-- ═══ BARRE DE STATUT ═══ -->
    <Border Grid.Row="3" Background="White" CornerRadius="6" Padding="10,7" Margin="0,6,0,0">
      <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="4" Opacity="0.06" Color="Black"/></Border.Effect>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock Grid.Column="0" x:Name="lblStatus"   Text="Pret" FontSize="11" Foreground="#FF059669"/>
        <ProgressBar Grid.Column="1" x:Name="pbMain"    Height="14" Margin="12,0" Visibility="Collapsed" Foreground="#FF4F46E5" Background="#FFE0E7FF"/>
        <TextBlock Grid.Column="2" x:Name="lblProgress" Text="" FontSize="10" Foreground="#FF94A3B8"/>
      </Grid>
    </Border>
  </Grid>
</Window>
"@

# ══════════════════════════════════════════════════════════════════
# CHARGEMENT DE LA FENETRE
# ══════════════════════════════════════════════════════════════════
try {
    $reader = New-Object System.Xml.XmlNodeReader $xaml
    $window = [Windows.Markup.XamlReader]::Load($reader)
}
catch {
    [System.Windows.MessageBox]::Show("Erreur chargement interface:`n$($_.Exception.Message)", "Erreur critique", "OK", "Error")
    exit
}

# ══════════════════════════════════════════════════════════════════
# RECUPERATION DES CONTROLES (centralise dans une hashtable)
# ══════════════════════════════════════════════════════════════════
$c = @{}   # raccourci : $c['btnSearchUsers'] etc.
foreach ($name in @(
    'txtSearchNames','txtSearchEmails','txtSearchDepts','txtSearchLogins',
    'btnSearchUsers','btnLoadAllUsers','chkActiveOnly','chkLockedOnly',
    'pbUsers','lblUserResults','lblUserSelected',
    'btnSelectAllUsers','btnClearUsers','btnExportUsers',
    'txtFilterUsers','cmbUserFilter','lvUsers',
    'btnLoadGroups','lblGroupCount','txtFilterGroups','cmbGroupScope','lvGroups',
    'btnSelectAllGroups','btnClearGroups',
    'btnAssign','btnRemove',
    'btnUnlockAccounts','btnResetPassword','btnEnableAccounts','btnDisableAccounts',
    'btnAuditUser','btnCopyPermissions','btnFindLockedAccounts',
    'btnExportReport','btnClearLog','txtLog',
    'lblDomain','lblUsersStat','lblGroupsStat','lblOperationsStat',
    'lblLockedStat','lblTotalStat','lblStatus','pbMain','lblProgress'
)) { $c[$name] = $window.FindName($name) }

# Aliases directs pour les controles utilises dans les fonctions
$txtLog      = $c['txtLog']
$lblStatus   = $c['lblStatus']
$pbMain      = $c['pbMain']
$lblProgress = $c['lblProgress']
$lvUsers     = $c['lvUsers']
$lvGroups    = $c['lvGroups']

# ══════════════════════════════════════════════════════════════════
# ETAT GLOBAL — OPT#1 : List[T] plutot que @() pour performances
# ══════════════════════════════════════════════════════════════════
$script:AllUsers  = [System.Collections.Generic.List[UserItem]]::new()
$script:AllGroups = [System.Collections.Generic.List[GroupItem]]::new()

# ══════════════════════════════════════════════════════════════════
# FONCTIONS UTILITAIRES
# ══════════════════════════════════════════════════════════════════
function Write-Log {
    param([string]$Message, [string]$Type = "Info")
    $ts     = Get-Date -Format "HH:mm:ss"
    $prefix = switch ($Type) {
        "Success" { "[OK]  " }; "Error" { "[ERR] " }
        "Warning" { "[WARN]" }; default { "[INFO]" }
    }
    $txtLog.AppendText("[$ts] $prefix $Message`r`n")
    $txtLog.ScrollToEnd()
}

function Set-Status {
    param([string]$Message, [bool]$Busy = $false)
    $lblStatus.Text       = $Message
    $lblStatus.Foreground = if ($Busy) { "#FF4F46E5" } else { "#FF059669" }
    $pbMain.Visibility    = if ($Busy) { "Visible"   } else { "Collapsed" }
    $pbMain.IsIndeterminate = $Busy
}

function Get-ScopeColor {
    param([string]$Scope)
    switch ($Scope) {
        "Global"      { "#FF3B82F6" }
        "Universal"   { "#FFA855F7" }
        "DomainLocal" { "#FF10B981" }
        default       { "#FF6B7280" }
    }
}

# OPT#5 : factories pour eviter la repetition de construction d'objets
$adProps = 'Name','SamAccountName','mail','Department','Title','Enabled','LockedOut'

function New-UserItem {
    param($adUser)
    $u = [UserItem]::new()
    $u.Name           = $adUser.Name
    $u.SamAccountName = $adUser.SamAccountName
    $u.Email          = if ($adUser.mail)       { $adUser.mail }       else { "-" }
    $u.Department     = if ($adUser.Department) { $adUser.Department } else { "-" }
    $u.Title          = if ($adUser.Title)      { $adUser.Title }      else { "-" }
    $u.DN             = $adUser.DistinguishedName
    $u.Enabled        = [bool]$adUser.Enabled
    $u.LockedOut      = [bool]$adUser.LockedOut
    $u.IsSelected     = $false
    return $u
}

function New-GroupItem {
    param($adGroup)
    $g = [GroupItem]::new()
    $g.Name        = $adGroup.Name
    $g.DN          = $adGroup.DistinguishedName
    $g.Scope       = $adGroup.GroupScope.ToString()
    $g.Category    = $adGroup.GroupCategory.ToString()
    $g.MemberCount = if ($adGroup.Members) { $adGroup.Members.Count } else { 0 }
    $g.ScopeColor  = Get-ScopeColor $g.Scope
    $g.Description = if ($adGroup.Description) { $adGroup.Description } else { "" }
    $g.IsSelected  = $false
    return $g
}

function Update-Statistics {
    $su = ($script:AllUsers  | Where-Object IsSelected).Count
    $sg = ($script:AllGroups | Where-Object IsSelected).Count
    $sl = ($script:AllUsers  | Where-Object LockedOut ).Count
    $c['lblUsersStat'].Text      = $su
    $c['lblGroupsStat'].Text     = $sg
    $c['lblOperationsStat'].Text = $su * $sg
    $c['lblLockedStat'].Text     = $sl
    $c['lblUserSelected'].Text   = "Selectionnes: $su"
}

function Get-SelectedUsers  { @($script:AllUsers  | Where-Object IsSelected) }
function Get-SelectedGroups { @($script:AllGroups | Where-Object IsSelected) }

function Assert-HasSelection {
    param([string]$Label, $Items)
    if ($Items.Count -gt 0) { return $true }
    [System.Windows.MessageBox]::Show("Aucun $Label selectionne.", "Attention", "OK", "Warning") | Out-Null
    return $false
}

# ══════════════════════════════════════════════════════════════════
# CHARGEMENT / RECHERCHE AD
# ══════════════════════════════════════════════════════════════════
function Search-MultiCriteriaUsers {
    param([string]$Names,[string]$Emails,[string]$Depts,[string]$Logins,
          [bool]$ActiveOnly,[bool]$LockedOnly)

    Write-Log "Recherche multi-criteres..." "Info"

    # OPT#2 : HashSet pour deduplication O(1)
    $seen = [System.Collections.Generic.HashSet[string]]::new(
                [System.StringComparer]::OrdinalIgnoreCase)
    $raw  = [System.Collections.Generic.List[object]]::new()

    $split = { param($s) $s -split ";" | ForEach-Object Trim | Where-Object { $_ -ne "" } }

    $queries = @(
        @{ terms=(& $split $Names);  prop="Name"           }
        @{ terms=(& $split $Emails); prop="mail"           }
        @{ terms=(& $split $Depts);  prop="Department"     }
        @{ terms=(& $split $Logins); prop="SamAccountName" }
    )

    foreach ($q in $queries) {
        foreach ($t in $q.terms) {
            $f = "$($q.prop) -like '*$t*'"
            if ($ActiveOnly) { $f += " -and Enabled -eq `$true" }
            Get-ADUser -Filter $f -Properties $adProps -ErrorAction SilentlyContinue |
                Where-Object { $seen.Add($_.DistinguishedName) } |
                ForEach-Object { $raw.Add($_) }
        }
    }

    if ($LockedOnly) { $raw = @($raw | Where-Object LockedOut) }
    $result = @($raw | ForEach-Object { New-UserItem $_ } | Sort-Object Name)
    Write-Log "Trouves: $($result.Count) utilisateurs" "Success"
    return $result
}

function Load-AllUsers {
    param([bool]$ActiveOnly, [bool]$LockedOnly)
    Write-Log "Chargement de tous les utilisateurs..." "Info"
    $f = if ($ActiveOnly) { "Enabled -eq `$true" } else { "*" }
    $all = Get-ADUser -Filter $f -Properties $adProps -ErrorAction Stop
    if ($LockedOnly) { $all = @($all | Where-Object LockedOut) }
    $result = @($all | ForEach-Object { New-UserItem $_ } | Sort-Object Name)
    Write-Log "Charges: $($result.Count) utilisateurs" "Success"
    return $result
}

function Load-AllGroups {
    Write-Log "Chargement des groupes..." "Info"
    $result = @(
        Get-ADGroup -Filter * -Properties GroupScope,GroupCategory,Members,Description -ErrorAction Stop |
        ForEach-Object { New-GroupItem $_ } | Sort-Object Name
    )
    Write-Log "Charges: $($result.Count) groupes" "Success"
    return $result
}

# ══════════════════════════════════════════════════════════════════
# MISE A JOUR DES LISTVIEWS
# ══════════════════════════════════════════════════════════════════
function Update-UsersListView {
    $lvUsers.Items.Clear()
    $ft = $c['txtFilterUsers'].Text.ToLower()
    if ($ft -eq "filtrer...") { $ft = "" }
    $sf = $c['cmbUserFilter'].SelectedItem.Content

    $list = $script:AllUsers
    $list = switch ($sf) {
        "Actifs"      { $list | Where-Object { $_.Enabled   -eq $true  } }
        "Desactives"  { $list | Where-Object { $_.Enabled   -eq $false } }
        "Verrouilles" { $list | Where-Object { $_.LockedOut -eq $true  } }
        default       { $list }
    }
    if ($ft) {
        $list = $list | Where-Object {
            $_.Name.ToLower().Contains($ft) -or $_.SamAccountName.ToLower().Contains($ft) -or
            $_.Email.ToLower().Contains($ft) -or $_.Department.ToLower().Contains($ft)
        }
    }
    foreach ($u in $list) { $lvUsers.Items.Add($u) }
    $c['lblUserResults'].Text = "Resultats: $($lvUsers.Items.Count)"
    Update-Statistics
}

function Update-GroupsListView {
    $lvGroups.Items.Clear()
    $ft = $c['txtFilterGroups'].Text.ToLower()
    if ($ft -eq "filtrer groupes...") { $ft = "" }
    $sf = $c['cmbGroupScope'].SelectedItem.Content

    $list = $script:AllGroups
    if ($sf -ne "Tous") { $list = $list | Where-Object { $_.Scope -eq $sf } }
    if ($ft)            { $list = $list | Where-Object { $_.Name.ToLower().Contains($ft) } }

    foreach ($g in $list) { $lvGroups.Items.Add($g) }
    $c['lblGroupCount'].Text = "$($lvGroups.Items.Count) groupes"
    Update-Statistics
}

# ══════════════════════════════════════════════════════════════════
# OPT#3 : Fonction unifiee pour attribution et retrait
# ══════════════════════════════════════════════════════════════════
function Invoke-MassOperation {
    param([object[]]$Users, [object[]]$Groups, [ValidateSet("Add","Remove")][string]$Action)

    $ok=0; $skip=0; $err=0
    $total=$Users.Count*$Groups.Count; $cur=0

    foreach ($u in $Users) {
        foreach ($g in $Groups) {
            $cur++; $lblProgress.Text="$cur / $total"
            try {
                if ($Action -eq "Add") {
                    Add-ADGroupMember    -Identity $g.DN -Members $u.DN -ErrorAction Stop
                } else {
                    Remove-ADGroupMember -Identity $g.DN -Members $u.DN -Confirm:$false -ErrorAction Stop
                }
                $ok++
            }
            catch {
                $m = $_.Exception.Message
                if ($m -match "already a member|deja membre|not a member|pas membre") { $skip++ }
                else { $err++; Write-Log "$($u.Name) -> $($g.Name): $m" "Error" }
            }
        }
    }
    $verb = if ($Action -eq "Add") { "Ajoutes" } else { "Retires" }
    Write-Log "${verb}: $ok | Ignores: $skip | Erreurs: $err" "Success"
    return @{ Ok=$ok; Skip=$skip; Err=$err }
}

# ══════════════════════════════════════════════════════════════════
# OPT#4 : Fonction unifiee pour Enable / Disable / Unlock
# ══════════════════════════════════════════════════════════════════
function Invoke-AccountAction {
    param([object[]]$Users, [ValidateSet("Enable","Disable","Unlock")][string]$Action)

    $ok=0; $skip=0; $err=0
    foreach ($u in $Users) {
        try {
            $doAction = switch ($Action) {
                "Enable"  { -not $u.Enabled  }
                "Disable" { $u.Enabled        }
                "Unlock"  { $u.LockedOut      }
            }
            if ($doAction) {
                switch ($Action) {
                    "Enable"  { Enable-ADAccount   -Identity $u.DN -ErrorAction Stop; $u.Enabled=$true  }
                    "Disable" { Disable-ADAccount  -Identity $u.DN -ErrorAction Stop; $u.Enabled=$false }
                    "Unlock"  { Unlock-ADAccount   -Identity $u.DN -ErrorAction Stop; $u.LockedOut=$false }
                }
                $ok++; Write-Log "$Action OK: $($u.Name)" "Success"
            } else {
                $skip++; Write-Log "Ignore (etat deja correct): $($u.Name)" "Warning"
            }
        }
        catch { $err++; Write-Log "Erreur $($u.Name): $($_.Exception.Message)" "Error" }
    }
    Write-Log "Termine - OK:$ok Ignores:$skip Erreurs:$err" "Success"
    return @{ Ok=$ok; Skip=$skip; Err=$err }
}

# ══════════════════════════════════════════════════════════════════
# AUDIT UTILISATEUR
# ══════════════════════════════════════════════════════════════════
function Get-UserAudit {
    param([string]$UserDN)
    try {
        $u = Get-ADUser -Identity $UserDN -Properties * -ErrorAction Stop
        $groups = @(Get-ADPrincipalGroupMembership -Identity $UserDN -ErrorAction SilentlyContinue |
                    Select-Object -ExpandProperty Name | Sort-Object)

        Write-Log "=== AUDIT: $($u.Name) ===" "Info"
        Write-Log "Login:$($u.SamAccountName) | Email:$($u.mail) | Dept:$($u.Department)" "Info"
        Write-Log "Actif:$(if($u.Enabled){'OUI'}else{'NON'}) | Verr:$(if($u.LockedOut){'OUI'}else{'NON'})" "Info"
        Write-Log "Derniere connexion: $($u.LastLogonDate)" "Info"
        Write-Log "MDP expire:$(if($u.PasswordExpired){'OUI'}else{'NON'}) | Jamais expire:$(if($u.PasswordNeverExpires){'OUI'}else{'NON'})" "Info"
        Write-Log "Groupes ($($groups.Count)):" "Info"
        foreach ($g in $groups) { Write-Log "  - $g" "Info" }
        Write-Log "=== FIN AUDIT ===" "Success"

        $dlg = New-Object Microsoft.Win32.SaveFileDialog
        $dlg.Filter   = "Texte (*.txt)|*.txt"
        $dlg.FileName = "audit_$($u.SamAccountName)_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
        if ($dlg.ShowDialog()) {
            @"
================================================================
AUDIT UTILISATEUR AD - $($u.Name)
Date    : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
Domaine : $((Get-ADDomain).DNSRoot)
================================================================
Login (SAM)  : $($u.SamAccountName)
UPN          : $($u.UserPrincipalName)
Email        : $($u.mail)
Departement  : $($u.Department)
Titre        : $($u.Title)
Manager      : $($u.Manager)
Telephone    : $($u.telephoneNumber)

--- ETAT DU COMPTE ---
Actif        : $(if($u.Enabled){'OUI'}else{'NON'})
Verrouille   : $(if($u.LockedOut){'OUI'}else{'NON'})
Expiration   : $($u.AccountExpirationDate)

--- MOT DE PASSE ---
Expire       : $(if($u.PasswordExpired){'OUI'}else{'NON'})
Jamais expire: $(if($u.PasswordNeverExpires){'OUI'}else{'NON'})
Derniere modif: $($u.PasswordLastSet)

--- CONNEXIONS ---
Derniere connexion  : $($u.LastLogonDate)
Dernier mauvais MDP : $($u.LastBadPasswordAttempt)
Nb mauvais MDP      : $($u.BadLogonCount)

--- CREATION / MODIFICATION ---
Creation    : $($u.Created)
Modification: $($u.Modified)

--- GROUPES ($($groups.Count)) ---
$($groups | ForEach-Object { "- $_" } | Out-String)
================================================================
"@ | Out-File -FilePath $dlg.FileName -Encoding UTF8
            Write-Log "Audit exporte: $($dlg.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Audit exporte!", "Export", "OK", "Information")
        }
    }
    catch { Write-Log "Erreur audit: $($_.Exception.Message)" "Error" }
}

# ══════════════════════════════════════════════════════════════════
# REINITIALISATION MOT DE PASSE
# ══════════════════════════════════════════════════════════════════
function Reset-UserPasswords {
    param([object[]]$Users)

    $dlg = New-Object System.Windows.Window
    $dlg.Title  = "Reinitialisation mot de passe"
    $dlg.Width  = 440; $dlg.Height = 265
    $dlg.WindowStartupLocation = "CenterOwner"; $dlg.Owner = $window
    $dlg.ResizeMode = "NoResize"

    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Margin="20"; $dlg.Content=$sp

    $mkLbl = { param($t,$m="0,0,0,4")
        $b=New-Object System.Windows.Controls.TextBlock; $b.Text=$t; $b.Margin=$m; $b }

    $sp.Children.Add((& $mkLbl "Nouveau mot de passe pour $($Users.Count) compte(s):" "0,0,0,12"))
    $sp.Children.Add((& $mkLbl "Nouveau mot de passe:"))
    $pwd1 = New-Object System.Windows.Controls.PasswordBox; $pwd1.Height=30; $pwd1.Margin="0,0,0,10"; $sp.Children.Add($pwd1)
    $sp.Children.Add((& $mkLbl "Confirmer:"))
    $pwd2 = New-Object System.Windows.Controls.PasswordBox; $pwd2.Height=30; $pwd2.Margin="0,0,0,10"; $sp.Children.Add($pwd2)
    $chk  = New-Object System.Windows.Controls.CheckBox
    $chk.Content="Changer a la prochaine connexion"; $chk.IsChecked=$true; $chk.Margin="0,0,0,14"; $sp.Children.Add($chk)

    $bp = New-Object System.Windows.Controls.StackPanel; $bp.Orientation="Horizontal"; $bp.HorizontalAlignment="Right"; $sp.Children.Add($bp)
    $btnOk = New-Object System.Windows.Controls.Button; $btnOk.Content="Appliquer"; $btnOk.Width=100; $btnOk.Height=32; $btnOk.Margin="0,0,8,0"; $btnOk.Background="#FF059669"; $btnOk.Foreground="White"; $bp.Children.Add($btnOk)
    $btnCx = New-Object System.Windows.Controls.Button; $btnCx.Content="Annuler";   $btnCx.Width=100; $btnCx.Height=32; $btnCx.Background="#FFEF4444"; $btnCx.Foreground="White"; $bp.Children.Add($btnCx)

    $script:_pwd=$null; $script:_chg=$false
    $btnOk.Add_Click({
        if ($pwd1.Password -ne $pwd2.Password) { [System.Windows.MessageBox]::Show("Mots de passe differents!","Erreur","OK","Error"); return }
        if ($pwd1.Password.Length -lt 8)       { [System.Windows.MessageBox]::Show("Minimum 8 caracteres!","Erreur","OK","Error"); return }
        $script:_pwd=$pwd1.Password; $script:_chg=$chk.IsChecked; $dlg.DialogResult=$true; $dlg.Close()
    })
    $btnCx.Add_Click({ $dlg.DialogResult=$false; $dlg.Close() })

    if (-not $dlg.ShowDialog()) { Write-Log "Reinitialisation annulee" "Warning"; return $null }

    $sec=ConvertTo-SecureString -String $script:_pwd -AsPlainText -Force
    $ok=0; $err=0
    foreach ($u in $Users) {
        try {
            Set-ADAccountPassword -Identity $u.DN -NewPassword $sec -Reset -ErrorAction Stop
            if ($script:_chg) { Set-ADUser -Identity $u.DN -ChangePasswordAtLogon $true }
            $ok++; Write-Log "MDP reinitialise: $($u.Name)" "Success"
        }
        catch { $err++; Write-Log "Erreur $($u.Name): $($_.Exception.Message)" "Error" }
    }
    Write-Log "MDP - OK:$ok Erreurs:$err" "Success"
    return @{ Ok=$ok; Err=$err }
}

# ══════════════════════════════════════════════════════════════════
# COPIE DE PERMISSIONS
# ══════════════════════════════════════════════════════════════════
function Copy-UserPermissions {
    $targets = Get-SelectedUsers
    if ($targets.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Selectionnez les utilisateurs CIBLES d'abord.", "Attention", "OK", "Warning")
        return
    }

    $dlg = New-Object System.Windows.Window
    $dlg.Title="Copier permissions"; $dlg.Width=500; $dlg.Height=280
    $dlg.WindowStartupLocation="CenterOwner"; $dlg.Owner=$window; $dlg.ResizeMode="NoResize"

    $sp=New-Object System.Windows.Controls.StackPanel; $sp.Margin="20"; $dlg.Content=$sp
    $mkLbl2={ param($t,$m="0,0,0,4") $b=New-Object System.Windows.Controls.TextBlock;$b.Text=$t;$b.Margin=$m;$b }

    $sp.Children.Add((& $mkLbl2 "Utilisateur SOURCE (login ou nom complet):" "0,0,0,4"))
    $srcBox=New-Object System.Windows.Controls.TextBox; $srcBox.Height=30;$srcBox.Margin="0,0,0,12";$sp.Children.Add($srcBox)
    $sp.Children.Add((& $mkLbl2 "Cibles ($($targets.Count) utilisateurs selectionnes):"))
    $tgtBox=New-Object System.Windows.Controls.TextBox; $tgtBox.Height=48; $tgtBox.IsReadOnly=$true
    $tgtBox.TextWrapping="Wrap"; $tgtBox.Text=($targets|ForEach-Object Name)-join", "; $tgtBox.Margin="0,0,0,12"; $sp.Children.Add($tgtBox)
    $warn=New-Object System.Windows.Controls.TextBlock
    $warn.Text="ATTENTION: Tous les groupes de la source seront copies vers les cibles!"
    $warn.Foreground="#FFEF4444"; $warn.TextWrapping="Wrap"; $warn.Margin="0,0,0,16"; $sp.Children.Add($warn)

    $bp=New-Object System.Windows.Controls.StackPanel; $bp.Orientation="Horizontal"; $bp.HorizontalAlignment="Right"; $sp.Children.Add($bp)
    $btnOk=New-Object System.Windows.Controls.Button; $btnOk.Content="Copier"; $btnOk.Width=100;$btnOk.Height=32;$btnOk.Margin="0,0,8,0";$btnOk.Background="#FF059669";$btnOk.Foreground="White";$bp.Children.Add($btnOk)
    $btnCx=New-Object System.Windows.Controls.Button; $btnCx.Content="Annuler";$btnCx.Width=100;$btnCx.Height=32;$btnCx.Background="#FFEF4444";$btnCx.Foreground="White";$bp.Children.Add($btnCx)

    $script:_src=$null
    $btnOk.Add_Click({ if ([string]::IsNullOrWhiteSpace($srcBox.Text)){[System.Windows.MessageBox]::Show("Saisissez un utilisateur source!","Erreur","OK","Error");return}; $script:_src=$srcBox.Text; $dlg.DialogResult=$true; $dlg.Close() })
    $btnCx.Add_Click({ $dlg.DialogResult=$false; $dlg.Close() })

    if (-not $dlg.ShowDialog()) { Write-Log "Copie annulee" "Warning"; return }

    try {
        $srcAD = Get-ADUser -Filter "SamAccountName -eq '$($script:_src)' -or Name -like '*$($script:_src)*'" -ErrorAction Stop | Select-Object -First 1
        if (-not $srcAD) { [System.Windows.MessageBox]::Show("Source introuvable!","Erreur","OK","Error"); return }

        $srcGroups = @(Get-ADPrincipalGroupMembership -Identity $srcAD.DistinguishedName -ErrorAction Stop)
        Write-Log "Source: $($srcAD.Name) | $($srcGroups.Count) groupes -> $($targets.Count) cible(s)" "Info"

        $ok=0; $err=0; $total=$targets.Count*$srcGroups.Count; $cur=0
        foreach ($t in $targets) {
            foreach ($g in $srcGroups) {
                $cur++; $lblProgress.Text="$cur/$total"
                try { Add-ADGroupMember -Identity $g.DistinguishedName -Members $t.DN -ErrorAction Stop; $ok++ }
                catch { if ($_.Exception.Message -notmatch "already a member") { $err++ } }
            }
        }
        Write-Log "Copie terminee - OK:$ok Erreurs:$err" "Success"
        [System.Windows.MessageBox]::Show("Copie terminee!`nOK: $ok | Erreurs: $err","Termine","OK","Information")
    }
    catch { Write-Log "Erreur copie: $($_.Exception.Message)" "Error" }
}

# ══════════════════════════════════════════════════════════════════
# EVENEMENTS
# ══════════════════════════════════════════════════════════════════

# --- Recherche ---
$c['btnSearchUsers'].Add_Click({
    Set-Status "Recherche..." $true; $c['btnSearchUsers'].IsEnabled=$false
    $script:AllUsers.Clear(); $lvUsers.Items.Clear()
    try {
        $found = Search-MultiCriteriaUsers `
            -Names      $c['txtSearchNames'].Text  -Emails $c['txtSearchEmails'].Text `
            -Depts      $c['txtSearchDepts'].Text  -Logins $c['txtSearchLogins'].Text `
            -ActiveOnly ([bool]$c['chkActiveOnly'].IsChecked) `
            -LockedOnly ([bool]$c['chkLockedOnly'].IsChecked)
        foreach ($u in $found) { $script:AllUsers.Add($u) }
        Update-UsersListView
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnSearchUsers'].IsEnabled=$true; $lblProgress.Text="" }
})

$c['btnLoadAllUsers'].Add_Click({
    if ([System.Windows.MessageBox]::Show("Charger TOUS les utilisateurs?`n(Peut prendre du temps)","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Chargement..." $true; $c['btnLoadAllUsers'].IsEnabled=$false
    $script:AllUsers.Clear(); $lvUsers.Items.Clear()
    try {
        $all = Load-AllUsers -ActiveOnly ([bool]$c['chkActiveOnly'].IsChecked) -LockedOnly ([bool]$c['chkLockedOnly'].IsChecked)
        foreach ($u in $all) { $script:AllUsers.Add($u) }
        Update-UsersListView
        [System.Windows.MessageBox]::Show("$($script:AllUsers.Count) utilisateurs charges.","Succes","OK","Information")
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnLoadAllUsers'].IsEnabled=$true; $lblProgress.Text="" }
})

$c['btnLoadGroups'].Add_Click({
    Set-Status "Chargement groupes..." $true; $c['btnLoadGroups'].IsEnabled=$false
    $script:AllGroups.Clear(); $lvGroups.Items.Clear()
    try {
        $all = Load-AllGroups
        foreach ($g in $all) { $script:AllGroups.Add($g) }
        Update-GroupsListView
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnLoadGroups'].IsEnabled=$true }
})

# --- Selection ---
$c['btnSelectAllUsers'].Add_Click({  foreach ($u in $script:AllUsers)  { $u.IsSelected=$true  }; $lvUsers.Items.Refresh();  Update-Statistics })
$c['btnClearUsers'].Add_Click({      foreach ($u in $script:AllUsers)  { $u.IsSelected=$false }; $lvUsers.Items.Refresh();  Update-Statistics })
$c['btnSelectAllGroups'].Add_Click({ foreach ($g in $script:AllGroups) { $g.IsSelected=$true  }; $lvGroups.Items.Refresh(); Update-Statistics })
$c['btnClearGroups'].Add_Click({     foreach ($g in $script:AllGroups) { $g.IsSelected=$false }; $lvGroups.Items.Refresh(); Update-Statistics })

# --- Attribution / Retrait ---
$c['btnAssign'].Add_Click({
    $su=Get-SelectedUsers; $sg=Get-SelectedGroups
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if (-not (Assert-HasSelection "groupe" $sg))      { return }
    if ([System.Windows.MessageBox]::Show(
            "Attribuer $($su.Count) util. a $($sg.Count) groupe(s)?`n($($su.Count*$sg.Count) operations)",
            "Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Attribution..." $true; $c['btnAssign'].IsEnabled=$false
    try {
        Write-Log "=== ATTRIBUTION MASSIVE ===" "Info"
        $r = Invoke-MassOperation -Users $su -Groups $sg -Action "Add"
        [System.Windows.MessageBox]::Show("Attribution terminee!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnAssign'].IsEnabled=$true; $lblProgress.Text="" }
})

$c['btnRemove'].Add_Click({
    $su=Get-SelectedUsers; $sg=Get-SelectedGroups
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if (-not (Assert-HasSelection "groupe" $sg))      { return }
    if ([System.Windows.MessageBox]::Show(
            "RETIRER $($su.Count) util. de $($sg.Count) groupe(s)?`n($($su.Count*$sg.Count) operations)`n`nAction irreversible!",
            "Confirmation","YesNo","Warning") -eq "No") { return }
    Set-Status "Retrait..." $true; $c['btnRemove'].IsEnabled=$false
    try {
        Write-Log "=== RETRAIT MASSIF ===" "Info"
        $r = Invoke-MassOperation -Users $su -Groups $sg -Action "Remove"
        [System.Windows.MessageBox]::Show("Retrait termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnRemove'].IsEnabled=$true; $lblProgress.Text="" }
})

# --- Gestion comptes ---
$c['btnUnlockAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if (@($su | Where-Object LockedOut).Count -eq 0) { [System.Windows.MessageBox]::Show("Aucun compte verrouille dans la selection.","Info","OK","Information"); return }
    if ([System.Windows.MessageBox]::Show("Deverrouiller $(@($su|Where-Object LockedOut).Count) compte(s)?","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Deverrouillage..." $true; $c['btnUnlockAccounts'].IsEnabled=$false
    try {
        $r = Invoke-AccountAction -Users $su -Action "Unlock"
        $lvUsers.Items.Refresh(); Update-Statistics
        [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnUnlockAccounts'].IsEnabled=$true }
})

$c['btnResetPassword'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    Set-Status "Reinit. MDP..." $true; $c['btnResetPassword'].IsEnabled=$false
    try {
        $r = Reset-UserPasswords -Users $su
        if ($r) { [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Erreurs: $($r.Err)","Resultat","OK","Information") }
    }
    finally { Set-Status "Pret" $false; $c['btnResetPassword'].IsEnabled=$true }
})

$c['btnEnableAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if ([System.Windows.MessageBox]::Show("Activer $($su.Count) compte(s)?","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Activation..." $true; $c['btnEnableAccounts'].IsEnabled=$false
    try {
        $r = Invoke-AccountAction -Users $su -Action "Enable"
        $lvUsers.Items.Refresh()
        [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnEnableAccounts'].IsEnabled=$true }
})

$c['btnDisableAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if ([System.Windows.MessageBox]::Show("DESACTIVER $($su.Count) compte(s)?`nLes utilisateurs ne pourront plus se connecter!","ATTENTION","YesNo","Warning") -eq "No") { return }
    Set-Status "Desactivation..." $true; $c['btnDisableAccounts'].IsEnabled=$false
    try {
        $r = Invoke-AccountAction -Users $su -Action "Disable"
        $lvUsers.Items.Refresh()
        [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnDisableAccounts'].IsEnabled=$true }
})

# --- Utilitaires ---
$c['btnAuditUser'].Add_Click({
    $su=Get-SelectedUsers
    if ($su.Count -ne 1) { [System.Windows.MessageBox]::Show("Selectionnez exactement UN utilisateur.","Attention","OK","Warning"); return }
    Set-Status "Audit..." $true; $c['btnAuditUser'].IsEnabled=$false
    try { Get-UserAudit -UserDN $su[0].DN }
    finally { Set-Status "Pret" $false; $c['btnAuditUser'].IsEnabled=$true }
})

$c['btnCopyPermissions'].Add_Click({
    Set-Status "Copie permissions..." $true; $c['btnCopyPermissions'].IsEnabled=$false
    try { Copy-UserPermissions }
    finally { Set-Status "Pret" $false; $c['btnCopyPermissions'].IsEnabled=$true; $lblProgress.Text="" }
})

$c['btnFindLockedAccounts'].Add_Click({
    Set-Status "Recherche verrouilles..." $true; $c['btnFindLockedAccounts'].IsEnabled=$false
    try {
        $locked = @(Search-ADAccount -LockedOut -UsersOnly -ErrorAction Stop)
        Write-Log "Comptes verrouilles trouves: $($locked.Count)" "Warning"
        foreach ($a in $locked) { Write-Log "  - $($a.Name) ($($a.SamAccountName))" "Warning" }
        if ($locked.Count -eq 0) { [System.Windows.MessageBox]::Show("Aucun compte verrouille.","Info","OK","Information"); return }
        if ([System.Windows.MessageBox]::Show("$($locked.Count) compte(s) verrouille(s).`nCharger dans la liste?","Verrouilles","YesNo","Question") -eq "Yes") {
            $script:AllUsers.Clear()
            foreach ($a in $locked) {
                try {
                    $ad = Get-ADUser -Identity $a.DistinguishedName -Properties $adProps -ErrorAction Stop
                    $script:AllUsers.Add((New-UserItem $ad))
                } catch {}
            }
            Update-UsersListView
        }
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnFindLockedAccounts'].IsEnabled=$true }
})

# --- Exports ---
$c['btnExportUsers'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    $dlg=New-Object Microsoft.Win32.SaveFileDialog; $dlg.Filter="CSV (*.csv)|*.csv"; $dlg.FileName="users_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog()) {
        try {
            $su | Select-Object Name,SamAccountName,Email,Department,Title,Enabled,LockedOut |
                Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            Write-Log "Export: $($dlg.FileName)" "Success"
            [System.Windows.MessageBox]::Show("$($su.Count) utilisateurs exportes.","Succes","OK","Information")
        } catch { Write-Log "Erreur export: $($_.Exception.Message)" "Error" }
    }
})

$c['btnExportReport'].Add_Click({
    $su=Get-SelectedUsers; $sg=Get-SelectedGroups
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if (-not (Assert-HasSelection "groupe" $sg))      { return }
    $dlg=New-Object Microsoft.Win32.SaveFileDialog; $dlg.Filter="CSV (*.csv)|*.csv"; $dlg.FileName="rapport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog()) {
        try {
            $rows = foreach ($u in $su) { foreach ($g in $sg) {
                [PSCustomObject]@{ Utilisateur=$u.Name; Login=$u.SamAccountName; Email=$u.Email
                    Groupe=$g.Name; Scope=$g.Scope; Type=$g.Category; Actif=$u.Enabled; Verr=$u.LockedOut }
            }}
            $rows | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            Write-Log "Rapport: $($dlg.FileName) ($($rows.Count) lignes)" "Success"
            [System.Windows.MessageBox]::Show("Rapport genere: $($rows.Count) lignes.","Succes","OK","Information")
        } catch { Write-Log "Erreur rapport: $($_.Exception.Message)" "Error" }
    }
})

$c['btnClearLog'].Add_Click({ $txtLog.Clear(); Write-Log "Journal efface" "Info" })

# --- Filtres en temps reel ---
$c['txtFilterUsers'].Add_GotFocus({
    if ($c['txtFilterUsers'].Text -eq "Filtrer...") { $c['txtFilterUsers'].Text=""; $c['txtFilterUsers'].Foreground="#FF1E293B" }
})
$c['txtFilterUsers'].Add_LostFocus({
    if ([string]::IsNullOrWhiteSpace($c['txtFilterUsers'].Text)) { $c['txtFilterUsers'].Text="Filtrer..."; $c['txtFilterUsers'].Foreground="#FF9CA3AF" }
})
$c['txtFilterUsers'].Add_TextChanged({ Update-UsersListView })
$c['cmbUserFilter'].Add_SelectionChanged({ Update-UsersListView })

$c['txtFilterGroups'].Add_GotFocus({
    if ($c['txtFilterGroups'].Text -eq "Filtrer groupes...") { $c['txtFilterGroups'].Text=""; $c['txtFilterGroups'].Foreground="#FF1E293B" }
})
$c['txtFilterGroups'].Add_LostFocus({
    if ([string]::IsNullOrWhiteSpace($c['txtFilterGroups'].Text)) { $c['txtFilterGroups'].Text="Filtrer groupes..."; $c['txtFilterGroups'].Foreground="#FF9CA3AF" }
})
$c['txtFilterGroups'].Add_TextChanged({ Update-GroupsListView })
$c['cmbGroupScope'].Add_SelectionChanged({ Update-GroupsListView })

$c['chkActiveOnly'].Add_Checked({ Update-UsersListView });  $c['chkActiveOnly'].Add_Unchecked({ Update-UsersListView })
$c['chkLockedOnly'].Add_Checked({ Update-UsersListView });  $c['chkLockedOnly'].Add_Unchecked({ Update-UsersListView })

# --- Timer statistiques ---
$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(350)
$timer.Add_Tick({ if ($script:AllUsers.Count -gt 0 -or $script:AllGroups.Count -gt 0) { Update-Statistics } })
$timer.Start()

# ══════════════════════════════════════════════════════════════════
# INIT DOMAINE (chargement en arriere-plan)
# ══════════════════════════════════════════════════════════════════
try {
    $domain = (Get-ADDomain -ErrorAction Stop).DNSRoot.ToUpper()
    $c['lblDomain'].Text = $domain
    $window.Dispatcher.InvokeAsync({
        try {
            $uc = (Get-ADUser  -Filter * -ResultSetSize 2000 -ErrorAction SilentlyContinue).Count
            $gc = (Get-ADGroup -Filter * -ResultSetSize 2000 -ErrorAction SilentlyContinue).Count
            $lc = (Search-ADAccount -LockedOut -UsersOnly   -ErrorAction SilentlyContinue).Count
            $c['lblTotalStat'].Text  = "$uc users | $gc groupes"
            $c['lblLockedStat'].Text = $lc
        }
        catch { $c['lblTotalStat'].Text = "N/A" }
    }, [System.Windows.Threading.DispatcherPriority]::Background)
}
catch { $c['lblDomain'].Text = "Erreur domaine"; $c['lblTotalStat'].Text = "N/A" }

# ══════════════════════════════════════════════════════════════════
# LOG DE DEMARRAGE
# ══════════════════════════════════════════════════════════════════
Write-Log "=== AD POWER MANAGER v3.5-Fixed DEMARRE ===" "Success"
Write-Log "Bugs corriges: TYPE_ALREADY_EXISTS, boutons debordants, textes illisibles, gras excessif" "Info"
Write-Log "Optimisations: List[T], HashSet dedup, fonctions unifiees, style Fluent" "Info"
Write-Log "Pret pour utilisation." "Success"

# ══════════════════════════════════════════════════════════════════
# AFFICHAGE
# ══════════════════════════════════════════════════════════════════
$window.ShowDialog() | Out-Null
$timer.Stop()
