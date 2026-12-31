#Requires -Version 5.1
#Requires -Modules ActiveDirectory

<#
.SYNOPSIS
    AD Power Manager - Enterprise Edition
.DESCRIPTION
    Corrections v4.5.1:
      - InputBox VisualBasic remplace par dialog WPF natif (Show-TextInputDialog)
      - btnResetPassword : dialog WPF + generation MDP aleatoire securise
      - btnFindLockedAccounts : charge les verrouilles dans la liste
      - btnCopyPermissions : handler complet avec dialog WPF
      - btnManageUserRights : fenetre dediee avec double liste groupes actuels/disponibles
      - cmbGroupScopeSearch.Add_SelectionChanged : ajoute
      - chkLockedOnly : filtre applique dans Update-UsersListView
      - Search-ADGroups : cas edge filtre vide corrige (HashSet + fonction interne)
      - UserItem.LockedOut : protege contre conflit de type entre sessions
      - Generic List partout, HashSet pour deduplication O(1)
      - $timer.Stop() garanti apres ShowDialog
.VERSION
    4.5.1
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
# VERIFICATION PRIVILEGES
# ══════════════════════════════════════════════════════════════════
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    [System.Windows.MessageBox]::Show("Ce script necessite des privileges administratifs.", "Privileges insuffisants", "OK", "Warning")
    exit
}

# ══════════════════════════════════════════════════════════════════
# CLASSES C# — protection TYPE_ALREADY_EXISTS
# ══════════════════════════════════════════════════════════════════
if (-not ([System.Management.Automation.PSTypeName]'UserItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;
public class UserItem : INotifyPropertyChanged {
    private bool isSelected;
    public string Name { get; set; }
    public string SamAccountName { get; set; }
    public string Email { get; set; }
    public string Department { get; set; }
    public string Title { get; set; }
    public string DN { get; set; }
    public bool Enabled { get; set; }
    public bool LockedOut { get; set; }
    public bool IsSelected {
        get { return isSelected; }
        set { if (isSelected != value) { isSelected = value; OnPropertyChanged("IsSelected"); } }
    }
    public event PropertyChangedEventHandler PropertyChanged;
    protected void OnPropertyChanged(string p) {
        if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs(p));
    }
}
"@ -ReferencedAssemblies "System","System.ComponentModel.Primitives" -ErrorAction SilentlyContinue
}

if (-not ([System.Management.Automation.PSTypeName]'GroupItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;
public class GroupItem : INotifyPropertyChanged {
    private bool isSelected;
    public string Name { get; set; }
    public string DN { get; set; }
    public string Scope { get; set; }
    public string Category { get; set; }
    public int MemberCount { get; set; }
    public string ScopeColor { get; set; }
    public string Description { get; set; }
    public bool IsSelected {
        get { return isSelected; }
        set { if (isSelected != value) { isSelected = value; OnPropertyChanged("IsSelected"); } }
    }
    public event PropertyChangedEventHandler PropertyChanged;
    protected void OnPropertyChanged(string p) {
        if (PropertyChanged != null) PropertyChanged(this, new PropertyChangedEventArgs(p));
    }
}
"@ -ReferencedAssemblies "System","System.ComponentModel.Primitives" -ErrorAction SilentlyContinue
}

# ══════════════════════════════════════════════════════════════════
# XAML
# ══════════════════════════════════════════════════════════════════
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="AD Power Manager - Enterprise Edition"
        Height="920" Width="1850" MinHeight="700" MinWidth="1400"
        WindowStartupLocation="CenterScreen"
        Background="#FFF5F7FA" ResizeMode="CanResize">

  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="12,8"/><Setter Property="Margin" Value="0,3"/>
      <Setter Property="FontWeight" Value="Normal"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Cursor" Value="Hand"/><Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="6" Opacity="0.08" Color="Black"/></Border.Effect>
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.85"/></Trigger>
            <Trigger Property="IsPressed"   Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.70"/></Trigger>
            <Trigger Property="IsEnabled"   Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.45"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="10,7"/><Setter Property="Margin" Value="0,3"/>
      <Setter Property="BorderBrush" Value="#FFE2E8F0"/><Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontSize" Value="12"/><Setter Property="Background" Value="White"/>
    </Style>
    <Style TargetType="GroupBox">
      <Setter Property="Foreground" Value="#FF1E293B"/><Setter Property="BorderBrush" Value="#FFE2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="12"/>
      <Setter Property="Margin" Value="5"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="Effect"><Setter.Value>
        <DropShadowEffect ShadowDepth="2" BlurRadius="8" Opacity="0.06" Color="Black"/>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="FontSize" Value="11"/><Setter Property="Margin" Value="0,4"/>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="FontSize" Value="12"/><Setter Property="Padding" Value="8,6"/>
    </Style>
  </Window.Resources>

  <Grid Margin="12">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <!-- HEADER -->
    <Border Grid.Row="0" Background="#FF1E3A8A" CornerRadius="10" Padding="20,14" Margin="0,0,0,10">
      <Border.Effect><DropShadowEffect ShadowDepth="2" BlurRadius="10" Opacity="0.15" Color="Black"/></Border.Effect>
      <Grid>
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="AD Power Manager" FontSize="24" FontWeight="SemiBold" Foreground="White"/>
          <Border Background="#FF2563EB" CornerRadius="5" Padding="10,4" Margin="14,0,0,0" VerticalAlignment="Center">
            <TextBlock Text="v4.5 Enterprise" FontSize="10" Foreground="#FFBFDBFE"/>
          </Border>
        </StackPanel>
        <StackPanel HorizontalAlignment="Right" VerticalAlignment="Center">
          <TextBlock Text="DOMAINE AD" FontSize="9" Foreground="#FF93C5FD"/>
          <TextBlock x:Name="lblDomain" Text="Chargement..." FontSize="14" FontWeight="SemiBold" Foreground="White"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- DASHBOARD -->
    <Border Grid.Row="1" Background="White" CornerRadius="8" Padding="10" Margin="0,0,0,10">
      <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="6" Opacity="0.05" Color="Black"/></Border.Effect>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/><ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <Border Grid.Column="0" Background="#FFEEF2FF" CornerRadius="6" Padding="12,8" Margin="4,0">
          <StackPanel>
            <TextBlock Text="UTILISATEURS" FontSize="9" Foreground="#FF4F46E5"/>
            <TextBlock x:Name="lblUsersStat" Text="0" FontSize="24" Foreground="#FF4F46E5" Margin="0,3,0,0"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="1" Background="#FFF0FDF4" CornerRadius="6" Padding="12,8" Margin="4,0">
          <StackPanel>
            <TextBlock Text="GROUPES" FontSize="9" Foreground="#FF059669"/>
            <TextBlock x:Name="lblGroupsStat" Text="0" FontSize="24" Foreground="#FF059669" Margin="0,3,0,0"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="2" Background="#FFFEF3C7" CornerRadius="6" Padding="12,8" Margin="4,0">
          <StackPanel>
            <TextBlock Text="OPERATIONS" FontSize="9" Foreground="#FFD97706"/>
            <TextBlock x:Name="lblOperationsStat" Text="0" FontSize="24" Foreground="#FFD97706" Margin="0,3,0,0"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="3" Background="#FFFEF2F2" CornerRadius="6" Padding="12,8" Margin="4,0">
          <StackPanel>
            <TextBlock Text="VERROUILLES" FontSize="9" Foreground="#FFEF4444"/>
            <TextBlock x:Name="lblLockedStat" Text="0" FontSize="24" Foreground="#FFEF4444" Margin="0,3,0,0"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="4" Background="#FFF5F3FF" CornerRadius="6" Padding="12,8" Margin="4,0">
          <StackPanel>
            <TextBlock Text="TOTAL AD" FontSize="9" Foreground="#FF7C3AED"/>
            <TextBlock x:Name="lblTotalStat" Text="..." FontSize="11" Foreground="#FF7C3AED" Margin="0,6,0,0"/>
          </StackPanel>
        </Border>
      </Grid>
    </Border>

    <!-- ONGLETS -->
    <TabControl Grid.Row="2" Margin="0,0,0,8">
      <TabControl.Resources>
        <Style TargetType="TabItem">
          <Setter Property="FontSize" Value="13"/><Setter Property="Padding" Value="18,8"/>
          <Setter Property="Background" Value="White"/>
        </Style>
      </TabControl.Resources>

      <!-- ═══ ONGLET UTILISATEURS ═══ -->
      <TabItem Header="Gestion Utilisateurs">
        <Grid Margin="8">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="310"/><ColumnDefinition Width="*"/>
            <ColumnDefinition Width="*"/> <ColumnDefinition Width="320"/>
          </Grid.ColumnDefinitions>

          <!-- Recherche -->
          <GroupBox Grid.Column="0" Header="Recherche utilisateurs">
            <Grid>
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
              </Grid.RowDefinitions>
              <StackPanel Grid.Row="0" Margin="0,0,0,10">
                <Button x:Name="btnSearchUsers"  Content="Rechercher"   Background="#FF4F46E5" Foreground="White" Height="36"/>
                <Button x:Name="btnLoadAllUsers" Content="Charger tous" Background="#FF0891B2" Foreground="White" Height="36"/>
                <CheckBox x:Name="chkActiveOnly" Content="Comptes actifs uniquement"      IsChecked="True" Margin="2,8,0,0"/>
                <CheckBox x:Name="chkLockedOnly" Content="Comptes verrouilles uniquement" Margin="2,3,0,0"/>
                <ProgressBar x:Name="pbUsers" Height="3" Margin="0,8,0,0" Visibility="Collapsed"
                             Foreground="#FF4F46E5" Background="#FFE0E7FF"/>
              </StackPanel>
              <StackPanel Grid.Row="1">
                <TextBlock Text="Criteres (separes par ;)" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,8"/>
                <TextBlock Text="Nom / Prenom:"  FontSize="11" Margin="0,0,0,2"/>
                <TextBox x:Name="txtSearchNames"  Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
                <TextBlock Text="Email:"          FontSize="11" Margin="0,6,0,2"/>
                <TextBox x:Name="txtSearchEmails" Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
                <TextBlock Text="Departement:"    FontSize="11" Margin="0,6,0,2"/>
                <TextBox x:Name="txtSearchDepts"  Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
                <TextBlock Text="Login (SAM):"    FontSize="11" Margin="0,6,0,2"/>
                <TextBox x:Name="txtSearchLogins" Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
              </StackPanel>
              <Border Grid.Row="2" Background="#FFF8FAFC" CornerRadius="5" Padding="10" Margin="0,10,0,0">
                <StackPanel>
                  <TextBlock x:Name="lblUserResults"  Text="Resultats: 0"    FontSize="11" Foreground="#FF475569"/>
                  <TextBlock x:Name="lblUserSelected" Text="Selectionnes: 0" FontSize="10" Foreground="#FF64748B" Margin="0,5,0,0"/>
                  <StackPanel Margin="0,10,0,0">
                    <Button x:Name="btnSelectAllUsers" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="30" FontSize="11"/>
                    <Button x:Name="btnClearUsers"     Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="30" FontSize="11"/>
                    <Button x:Name="btnExportUsers"    Content="Exporter"            Background="#FF10B981" Foreground="White" Height="30" FontSize="11"/>
                  </StackPanel>
                </StackPanel>
              </Border>
            </Grid>
          </GroupBox>

          <!-- Liste utilisateurs -->
          <GroupBox Grid.Column="1" Header="Utilisateurs trouves">
            <Grid>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
              <Grid Grid.Row="0" Margin="0,0,0,8">
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="115"/></Grid.ColumnDefinitions>
                <TextBox x:Name="txtFilterUsers"  Grid.Column="0" Height="32" Text="Filtrer..." Foreground="#FF9CA3AF"/>
                <ComboBox x:Name="cmbUserFilter"  Grid.Column="1" Height="32" SelectedIndex="0" Margin="6,0,0,0">
                  <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Actifs"/>
                  <ComboBoxItem Content="Desactives"/><ComboBoxItem Content="Verrouilles"/>
                </ComboBox>
              </Grid>
              <ListView x:Name="lvUsers" Grid.Row="1" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1">
                <ListView.View><GridView>
                  <GridViewColumn Header="" Width="32">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Nom complet" Width="180">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding Name}" Foreground="#FF1E293B"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Login"  DisplayMemberBinding="{Binding SamAccountName}" Width="110"/>
                  <GridViewColumn Header="Email"  DisplayMemberBinding="{Binding Email}"          Width="180"/>
                  <GridViewColumn Header="Dept."  DisplayMemberBinding="{Binding Department}"     Width="120"/>
                  <GridViewColumn Header="Titre"  DisplayMemberBinding="{Binding Title}"          Width="130"/>
                  <GridViewColumn Header="Actif" Width="45">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding Enabled}" FontSize="9" HorizontalAlignment="Center"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Lock" Width="40">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding LockedOut}" FontSize="9" HorizontalAlignment="Center" Foreground="#FFEF4444"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                </GridView></ListView.View>
              </ListView>
            </Grid>
          </GroupBox>

          <!-- Liste groupes -->
          <GroupBox Grid.Column="2" Header="Groupes disponibles">
            <Grid>
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/>
              </Grid.RowDefinitions>
              <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,8">
                <Button x:Name="btnLoadGroups" Content="Charger groupes" Background="#FF7C3AED" Foreground="White" Height="36" Padding="14,8"/>
                <TextBlock x:Name="lblGroupCount" Text="0 groupes" VerticalAlignment="Center" Margin="12,0,0,0" FontSize="11" Foreground="#FF64748B"/>
              </StackPanel>
              <Grid Grid.Row="1" Margin="0,0,0,8">
                <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="110"/></Grid.ColumnDefinitions>
                <TextBox x:Name="txtFilterGroups"  Grid.Column="0" Height="32" Text="Filtrer groupes..." Foreground="#FF9CA3AF"/>
                <ComboBox x:Name="cmbGroupScope"   Grid.Column="1" Height="32" SelectedIndex="0" Margin="6,0,0,0">
                  <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Global"/>
                  <ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/>
                </ComboBox>
              </Grid>
              <ListView x:Name="lvGroups" Grid.Row="2" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1">
                <ListView.View><GridView>
                  <GridViewColumn Header="" Width="32">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Nom du groupe" Width="220">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding Name}" Foreground="#FF1E293B"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Scope" Width="85">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <Border Background="{Binding ScopeColor}" CornerRadius="4" Padding="5,2">
                        <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" HorizontalAlignment="Center"/>
                      </Border>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Type"    DisplayMemberBinding="{Binding Category}"    Width="80"/>
                  <GridViewColumn Header="Membres" DisplayMemberBinding="{Binding MemberCount}" Width="60"/>
                </GridView></ListView.View>
              </ListView>
            </Grid>
          </GroupBox>

          <!-- Actions + journal -->
          <GroupBox Grid.Column="3" Header="Actions et Journal">
            <Grid>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
              <ScrollViewer Grid.Row="0" VerticalScrollBarVisibility="Auto" MaxHeight="510">
                <StackPanel Margin="0,0,4,0">
                  <TextBlock Text="Gestion groupes" FontSize="10" Foreground="#FF64748B" Margin="0,4,0,6"/>
                  <Button x:Name="btnSelectAllGroups" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="30" FontSize="11"/>
                  <Button x:Name="btnClearGroups"     Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="30" FontSize="11"/>
                  <Separator Margin="0,12" Background="#FFE2E8F0"/>
                  <TextBlock Text="Executer" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                  <Button x:Name="btnAssign" Content="Attribuer groupes" Background="#FF16A34A" Foreground="White" Height="44" FontSize="13"/>
                  <Button x:Name="btnRemove" Content="Retirer groupes"   Background="#FFDC2626" Foreground="White" Height="44" FontSize="13"/>
                  <Separator Margin="0,12" Background="#FFE2E8F0"/>
                  <TextBlock Text="Gestion comptes" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                  <Button x:Name="btnUnlockAccounts"  Content="Deverrouiller"  Background="#FFEA580C" Foreground="White" Height="36"/>
                  <Button x:Name="btnResetPassword"   Content="Reinit. MDP"    Background="#FFDB2777" Foreground="White" Height="36"/>
                  <Button x:Name="btnEnableAccounts"  Content="Activer comptes" Background="#FF059669" Foreground="White" Height="32"/>
                  <Button x:Name="btnDisableAccounts" Content="Desactiver"      Background="#FFDC2626" Foreground="White" Height="32"/>
                  <Separator Margin="0,12" Background="#FFE2E8F0"/>
                  <TextBlock Text="Utilitaires" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                  <Button x:Name="btnAuditUser"          Content="Audit utilisateur"   Background="#FF0891B2" Foreground="White" Height="36"/>
                  <Button x:Name="btnCopyPermissions"    Content="Copier permissions"  Background="#FF7C3AED" Foreground="White" Height="36"/>
                  <Button x:Name="btnManageUserRights"   Content="Gerer droits"        Background="#FFDB2777" Foreground="White" Height="36"/>
                  <Button x:Name="btnFindLockedAccounts" Content="Trouver verrouilles" Background="#FF9F1239" Foreground="White" Height="32"/>
                  <Separator Margin="0,12" Background="#FFE2E8F0"/>
                  <TextBlock Text="Exports" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                  <Button x:Name="btnExportReport" Content="Exporter rapport" Background="#FF10B981" Foreground="White" Height="32"/>
                  <Button x:Name="btnClearLog"     Content="Effacer journal"  Background="#FF94A3B8" Foreground="White" Height="30" FontSize="11"/>
                </StackPanel>
              </ScrollViewer>
              <Border Grid.Row="1" BorderBrush="#FFE2E8F0" BorderThickness="1" CornerRadius="5" Margin="0,10,0,0">
                <TextBox x:Name="txtLog" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
                         AcceptsReturn="True" Background="#FFF8FAFC" Foreground="#FF334155"
                         FontFamily="Consolas" FontSize="10" BorderThickness="0" Padding="8"/>
              </Border>
            </Grid>
          </GroupBox>
        </Grid>
      </TabItem>

      <!-- ═══ ONGLET GROUPES ═══ -->
      <TabItem Header="Gestion Groupes">
        <Grid Margin="8">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="310"/><ColumnDefinition Width="*"/>
            <ColumnDefinition Width="*"/> <ColumnDefinition Width="320"/>
          </Grid.ColumnDefinitions>

          <!-- Recherche groupes -->
          <GroupBox Grid.Column="0" Header="Recherche groupes">
            <Grid>
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
              </Grid.RowDefinitions>
              <StackPanel Grid.Row="0">
                <TextBlock Text="Criteres (separes par ;)" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,8"/>
                <TextBlock Text="Nom du groupe:"  FontSize="11" Margin="0,0,0,2"/>
                <TextBox x:Name="txtSearchGroupName" Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
                <TextBlock Text="Description:"    FontSize="11" Margin="0,6,0,2"/>
                <TextBox x:Name="txtSearchGroupDesc" Height="42" TextWrapping="Wrap" AcceptsReturn="True"/>
                <TextBlock Text="Categorie:"      FontSize="11" Margin="0,6,0,2"/>
                <ComboBox x:Name="cmbGroupCategory" Height="32" SelectedIndex="0">
                  <ComboBoxItem Content="Toutes"/><ComboBoxItem Content="Security"/><ComboBoxItem Content="Distribution"/>
                </ComboBox>
                <TextBlock Text="Scope:"          FontSize="11" Margin="0,6,0,2"/>
                <ComboBox x:Name="cmbGroupScopeSearch" Height="32" SelectedIndex="0">
                  <ComboBoxItem Content="Tous les scopes"/><ComboBoxItem Content="Global"/>
                  <ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/>
                </ComboBox>
                <StackPanel Margin="0,12,0,0">
                  <Button x:Name="btnSearchGroup"    Content="Rechercher"  Background="#FF4F46E5" Foreground="White" Height="36"/>
                  <Button x:Name="btnLoadAllGroups2" Content="Charger tous" Background="#FF0891B2" Foreground="White" Height="36"/>
                </StackPanel>
                <ProgressBar x:Name="pbGroups" Height="3" Margin="0,8,0,0" Visibility="Collapsed"
                             Foreground="#FF4F46E5" Background="#FFE0E7FF"/>
              </StackPanel>
              <Border Grid.Row="1" Background="#FFF8FAFC" CornerRadius="5" Padding="10" Margin="0,10,0,0">
                <StackPanel>
                  <TextBlock x:Name="lblGroupResults"   Text="Resultats: 0"       FontSize="11" Foreground="#FF475569"/>
                  <TextBlock x:Name="lblGroupSelected2" Text="Selectionne: Aucun" FontSize="10" Foreground="#FF64748B" Margin="0,5,0,0"/>
                </StackPanel>
              </Border>
              <StackPanel Grid.Row="2" Margin="0,10,0,0">
                <Button x:Name="btnClearGroupSearch" Content="Effacer recherche" Background="#FF94A3B8" Foreground="White" Height="32" FontSize="11"/>
              </StackPanel>
            </Grid>
          </GroupBox>

          <!-- Groupes trouves -->
          <GroupBox Grid.Column="1" Header="Groupes trouves">
            <Grid>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
              <TextBox x:Name="txtFilterGroupList" Grid.Row="0" Height="32" Text="Filtrer la liste..." Foreground="#FF9CA3AF" Margin="0,0,0,8"/>
              <ListView x:Name="lvGroupsFound" Grid.Row="1" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1" SelectionMode="Single">
                <ListView.View><GridView>
                  <GridViewColumn Header="Nom du groupe" Width="260">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding Name}" Foreground="#FF1E293B"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Scope" Width="90">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <Border Background="{Binding ScopeColor}" CornerRadius="4" Padding="5,2">
                        <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" HorizontalAlignment="Center"/>
                      </Border>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Type"        DisplayMemberBinding="{Binding Category}"    Width="85"/>
                  <GridViewColumn Header="Membres"     DisplayMemberBinding="{Binding MemberCount}" Width="70"/>
                  <GridViewColumn Header="Description" DisplayMemberBinding="{Binding Description}" Width="180"/>
                </GridView></ListView.View>
              </ListView>
            </Grid>
          </GroupBox>

          <!-- Membres du groupe -->
          <GroupBox Grid.Column="2" Header="Membres du groupe">
            <Grid>
              <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>  <RowDefinition Height="Auto"/>
              </Grid.RowDefinitions>
              <Border Grid.Row="0" Background="#FFEEF2FF" CornerRadius="6" Padding="10" Margin="0,0,0,8">
                <StackPanel>
                  <TextBlock x:Name="lblSelectedGroupName" Text="Aucun groupe selectionne" Foreground="#FF4F46E5" FontSize="12" TextWrapping="Wrap"/>
                  <TextBlock x:Name="lblMemberCount"       Text="0 membre(s)"              Foreground="#FF64748B" FontSize="10" Margin="0,4,0,0"/>
                </StackPanel>
              </Border>
              <TextBox x:Name="txtFilterMembers" Grid.Row="1" Height="32" Text="Filtrer membres..." Foreground="#FF9CA3AF" Margin="0,0,0,8"/>
              <ListView x:Name="lvGroupMembers" Grid.Row="2" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1" SelectionMode="Multiple">
                <ListView.View><GridView>
                  <GridViewColumn Header="" Width="32">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Nom"   Width="190">
                    <GridViewColumn.CellTemplate><DataTemplate>
                      <TextBlock Text="{Binding Name}"/>
                    </DataTemplate></GridViewColumn.CellTemplate>
                  </GridViewColumn>
                  <GridViewColumn Header="Login" DisplayMemberBinding="{Binding SamAccountName}" Width="110"/>
                  <GridViewColumn Header="Email" DisplayMemberBinding="{Binding Email}"          Width="170"/>
                  <GridViewColumn Header="Type"  DisplayMemberBinding="{Binding Title}"          Width="75"/>
                </GridView></ListView.View>
              </ListView>
              <StackPanel Grid.Row="3" Margin="0,8,0,0">
                <Button x:Name="btnSelectAllMembers" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="30" FontSize="11"/>
                <Button x:Name="btnClearMembers"     Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="30" FontSize="11"/>
              </StackPanel>
            </Grid>
          </GroupBox>

          <!-- Actions groupes -->
          <GroupBox Grid.Column="3" Header="Actions">
            <Grid>
              <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
              <StackPanel Grid.Row="0">
                <TextBlock Text="Ajouter des membres" FontSize="10" Foreground="#FF64748B" Margin="0,4,0,6"/>
                <Button x:Name="btnAddUsersToGroup"      Content="Ajouter utilisateurs" Background="#FF16A34A" Foreground="White" Height="42" FontSize="12"/>
                <Separator Margin="0,12" Background="#FFE2E8F0"/>
                <TextBlock Text="Retirer des membres" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                <Button x:Name="btnRemoveUsersFromGroup" Content="Retirer selectionnes" Background="#FFDC2626" Foreground="White" Height="42" FontSize="12"/>
                <Separator Margin="0,12" Background="#FFE2E8F0"/>
                <TextBlock Text="Utilitaires" FontSize="10" Foreground="#FF64748B" Margin="0,0,0,6"/>
                <Button x:Name="btnRefreshMembers"  Content="Actualiser membres" Background="#FF0891B2" Foreground="White" Height="38"/>
                <Button x:Name="btnExportMembers"   Content="Exporter membres"   Background="#FF10B981" Foreground="White" Height="38"/>
                <Button x:Name="btnClearLogGroups"  Content="Effacer journal"    Background="#FF94A3B8" Foreground="White" Height="32" FontSize="11"/>
              </StackPanel>
              <Border Grid.Row="1" BorderBrush="#FFE2E8F0" BorderThickness="1" CornerRadius="5" Margin="0,12,0,0">
                <TextBox x:Name="txtLogGroups" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto"
                         AcceptsReturn="True" Background="#FFF8FAFC" Foreground="#FF334155"
                         FontFamily="Consolas" FontSize="10" BorderThickness="0" Padding="8"/>
              </Border>
            </Grid>
          </GroupBox>
        </Grid>
      </TabItem>
    </TabControl>

    <!-- BARRE DE STATUT -->
    <Border Grid.Row="3" Background="White" CornerRadius="8" Padding="14,10" Margin="0,8,0,0">
      <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="6" Opacity="0.05" Color="Black"/></Border.Effect>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock Grid.Column="0" x:Name="lblStatus"   Text="Pret" FontSize="12" Foreground="#FF059669"/>
        <ProgressBar Grid.Column="1" x:Name="pbMain"    Height="16" Margin="14,0" Visibility="Collapsed"
                     Foreground="#FF4F46E5" Background="#FFE0E7FF" IsIndeterminate="True"/>
        <TextBlock Grid.Column="2" x:Name="lblProgress" Text="" FontSize="11" Foreground="#FF94A3B8"/>
      </Grid>
    </Border>
  </Grid>
</Window>
"@

# ══════════════════════════════════════════════════════════════════
# CHARGEMENT INTERFACE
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
# RECUPERATION DES CONTROLES
# ══════════════════════════════════════════════════════════════════
$c = @{}
foreach ($name in @(
    'txtSearchNames','txtSearchEmails','txtSearchDepts','txtSearchLogins',
    'btnSearchUsers','btnLoadAllUsers','chkActiveOnly','chkLockedOnly','pbUsers',
    'lblUserResults','lblUserSelected','btnSelectAllUsers','btnClearUsers','btnExportUsers',
    'txtFilterUsers','cmbUserFilter','lvUsers',
    'btnLoadGroups','lblGroupCount','txtFilterGroups','cmbGroupScope','lvGroups',
    'btnSelectAllGroups','btnClearGroups',
    'btnAssign','btnRemove',
    'btnUnlockAccounts','btnResetPassword','btnEnableAccounts','btnDisableAccounts',
    'btnAuditUser','btnCopyPermissions','btnManageUserRights','btnFindLockedAccounts',
    'btnExportReport','btnClearLog','txtLog',
    'lblDomain','lblUsersStat','lblGroupsStat','lblOperationsStat','lblLockedStat','lblTotalStat',
    'lblStatus','pbMain','lblProgress',
    'txtSearchGroupName','txtSearchGroupDesc','cmbGroupCategory','cmbGroupScopeSearch',
    'btnSearchGroup','btnLoadAllGroups2','pbGroups','lblGroupResults','lblGroupSelected2',
    'btnClearGroupSearch','txtFilterGroupList','lvGroupsFound',
    'lblSelectedGroupName','lblMemberCount','txtFilterMembers','lvGroupMembers',
    'btnSelectAllMembers','btnClearMembers',
    'btnAddUsersToGroup','btnRemoveUsersFromGroup','btnRefreshMembers','btnExportMembers',
    'btnClearLogGroups','txtLogGroups'
)) {
    $ctrl = $window.FindName($name)
    if ($ctrl) { $c[$name] = $ctrl }
    else { Write-Warning "Controle '$name' introuvable" }
}

# Aliases directs
$txtLog          = $c['txtLog']
$txtLogGroups    = $c['txtLogGroups']
$lblStatus       = $c['lblStatus']
$pbMain          = $c['pbMain']
$lblProgress     = $c['lblProgress']
$lvUsers         = $c['lvUsers']
$lvGroups        = $c['lvGroups']
$lvGroupsFound   = $c['lvGroupsFound']
$lvGroupMembers  = $c['lvGroupMembers']

# ══════════════════════════════════════════════════════════════════
# ETAT GLOBAL
# ══════════════════════════════════════════════════════════════════
$script:AllUsers             = [System.Collections.Generic.List[UserItem]]::new()
$script:AllGroups            = [System.Collections.Generic.List[GroupItem]]::new()
$script:GroupsSearchResults  = [System.Collections.Generic.List[GroupItem]]::new()
$script:SelectedGroupMembers = [System.Collections.Generic.List[UserItem]]::new()
$script:CurrentSelectedGroup = $null

# ══════════════════════════════════════════════════════════════════
# FONCTIONS UTILITAIRES
# ══════════════════════════════════════════════════════════════════
function Write-Log {
    param([string]$Message, [string]$Type = "Info")
    $ts     = Get-Date -Format "HH:mm:ss"
    $prefix = switch ($Type) {
        "Success" { "[OK]  " } "Error" { "[ERR] " } "Warning" { "[WARN]" } default { "[INFO]" }
    }
    if ($txtLog) { $txtLog.AppendText("[$ts] $prefix $Message`r`n"); $txtLog.ScrollToEnd() }
}

function Write-LogGroups {
    param([string]$Message, [string]$Type = "Info")
    $ts     = Get-Date -Format "HH:mm:ss"
    $prefix = switch ($Type) {
        "Success" { "[OK]  " } "Error" { "[ERR] " } "Warning" { "[WARN]" } default { "[INFO]" }
    }
    if ($txtLogGroups) { $txtLogGroups.AppendText("[$ts] $prefix $Message`r`n"); $txtLogGroups.ScrollToEnd() }
}

function Set-Status {
    param([string]$Message, [bool]$Busy = $false)
    if ($lblStatus) {
        $lblStatus.Text       = $Message
        $lblStatus.Foreground = if ($Busy) { "#FF4F46E5" } else { "#FF059669" }
    }
    if ($pbMain) { $pbMain.Visibility = if ($Busy) { "Visible" } else { "Collapsed" } }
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
    $u.LockedOut      = if ($null -ne $adUser.LockedOut) { [bool]$adUser.LockedOut } else { $false }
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
    $sl = ($script:AllUsers  | Where-Object { $_.LockedOut -eq $true }).Count
    if ($c['lblUsersStat'])      { $c['lblUsersStat'].Text      = $su }
    if ($c['lblGroupsStat'])     { $c['lblGroupsStat'].Text     = $sg }
    if ($c['lblOperationsStat']) { $c['lblOperationsStat'].Text = $su * $sg }
    if ($c['lblLockedStat'])     { $c['lblLockedStat'].Text     = $sl }
    if ($c['lblUserSelected'])   { $c['lblUserSelected'].Text   = "Selectionnes: $su" }
}

function Get-SelectedUsers  { @($script:AllUsers  | Where-Object IsSelected) }
function Get-SelectedGroups { @($script:AllGroups | Where-Object IsSelected) }

function Assert-HasSelection {
    param([string]$Label, $Items)
    if ($Items.Count -gt 0) { return $true }
    [System.Windows.MessageBox]::Show("Aucun $Label selectionne.", "Attention", "OK", "Warning") | Out-Null
    return $false
}

# ── Dialog WPF natif (remplace Microsoft.VisualBasic.InputBox) ───
function Show-TextInputDialog {
    param(
        [string]$Title,
        [string]$Label,
        [string]$Default    = "",
        [bool]  $MultiLine  = $false,
        [int]   $Width      = 520,
        [int]   $Height     = 270
    )

    $d = New-Object System.Windows.Window
    $d.Title                  = $Title
    $d.Width                  = $Width
    $d.Height                 = $Height
    $d.WindowStartupLocation  = "CenterScreen"
    $d.ResizeMode             = "NoResize"
    $d.Background             = "#FFF5F7FA"
    $d.FontFamily             = "Segoe UI"

    $root = New-Object System.Windows.Controls.Grid
    $root.Margin = "20"
    $d.Content = $root
    0..3 | ForEach-Object { $root.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
    $root.RowDefinitions[0].Height = "Auto"
    $root.RowDefinitions[1].Height = "*"
    $root.RowDefinitions[2].Height = "8"
    $root.RowDefinitions[3].Height = "Auto"

    $lbl = New-Object System.Windows.Controls.TextBlock
    $lbl.Text        = $Label
    $lbl.FontSize    = 12
    $lbl.Foreground  = "#FF1E293B"
    $lbl.TextWrapping = "Wrap"
    $lbl.Margin      = "0,0,0,10"
    [System.Windows.Controls.Grid]::SetRow($lbl, 0)
    $root.Children.Add($lbl)

    $txt = New-Object System.Windows.Controls.TextBox
    $txt.Text            = $Default
    $txt.FontSize        = 12
    $txt.Padding         = "8"
    $txt.BorderBrush     = "#FFE2E8F0"
    $txt.BorderThickness = "1"
    $txt.Background      = "White"
    $txt.Margin          = "0,0,0,0"
    if ($MultiLine) {
        $txt.TextWrapping              = "Wrap"
        $txt.AcceptsReturn             = $true
        $txt.VerticalScrollBarVisibility = "Auto"
        $txt.FontFamily               = "Consolas"
    }
    [System.Windows.Controls.Grid]::SetRow($txt, 1)
    $root.Children.Add($txt)

    $bp = New-Object System.Windows.Controls.StackPanel
    $bp.Orientation       = "Horizontal"
    $bp.HorizontalAlignment = "Right"
    [System.Windows.Controls.Grid]::SetRow($bp, 3)
    $root.Children.Add($bp)

    $btnOK = New-Object System.Windows.Controls.Button
    $btnOK.Content         = "OK"
    $btnOK.Width           = 90; $btnOK.Height = 34
    $btnOK.Background      = "#FF4F46E5"; $btnOK.Foreground = "White"
    $btnOK.BorderThickness = "0"; $btnOK.Cursor = "Hand"
    $btnOK.Margin          = "6,0,0,0"
    $bp.Children.Add($btnOK)

    $btnCancel = New-Object System.Windows.Controls.Button
    $btnCancel.Content         = "Annuler"
    $btnCancel.Width           = 90; $btnCancel.Height = 34
    $btnCancel.Background      = "#FFE2E8F0"; $btnCancel.Foreground = "#FF1E293B"
    $btnCancel.BorderThickness = "0"; $btnCancel.Cursor = "Hand"
    $btnCancel.Margin          = "6,0,0,0"
    $bp.Children.Add($btnCancel)

    $script:__dlgResult = $null
    $btnOK.Add_Click({     $script:__dlgResult = $txt.Text; $d.DialogResult = $true;  $d.Close() })
    $btnCancel.Add_Click({ $script:__dlgResult = $null;      $d.DialogResult = $false; $d.Close() })
    $d.Add_ContentRendered({ $txt.Focus(); $txt.SelectAll() })

    if ($d.ShowDialog()) { return $script:__dlgResult } else { return $null }
}

# ══════════════════════════════════════════════════════════════════
# FONCTIONS AD
# ══════════════════════════════════════════════════════════════════
function Get-LockedDNs {
    $h = @{}
    try {
        Search-ADAccount -LockedOut -UsersOnly -ErrorAction SilentlyContinue |
            ForEach-Object { $h[$_.DistinguishedName] = $true }
    } catch {}
    return $h
}

function Search-MultiCriteriaUsers {
    param([string]$Names,[string]$Emails,[string]$Depts,[string]$Logins,[bool]$ActiveOnly,[bool]$LockedOnly)
    Write-Log "Recherche multi-criteres..." "Info"

    $seen      = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $raw       = [System.Collections.Generic.List[object]]::new()
    $split     = { param($s) $s -split ";" | ForEach-Object Trim | Where-Object { $_ -ne "" } }
    $lockedDNs = if ($LockedOnly) { Get-LockedDNs } else { @{} }

    $queries = @(
        @{ terms=(& $split $Names);  prop="Name" }
        @{ terms=(& $split $Emails); prop="mail" }
        @{ terms=(& $split $Depts);  prop="Department" }
        @{ terms=(& $split $Logins); prop="SamAccountName" }
    )

    foreach ($q in $queries) {
        foreach ($t in $q.terms) {
            $f = "$($q.prop) -like '*$t*'"
            if ($ActiveOnly) { $f += " -and Enabled -eq `$true" }
            Get-ADUser -Filter $f -Properties Name,SamAccountName,mail,Department,Title,Enabled,DistinguishedName `
                -ErrorAction SilentlyContinue |
            ForEach-Object {
                if ($seen.Add($_.DistinguishedName)) {
                    $locked = $lockedDNs.ContainsKey($_.DistinguishedName)
                    $_ | Add-Member -NotePropertyName 'LockedOut' -NotePropertyValue $locked -Force
                    if ($LockedOnly -and -not $locked) { return }
                    $raw.Add($_)
                }
            }
        }
    }

    $result = @($raw | ForEach-Object { New-UserItem $_ } | Sort-Object Name)
    Write-Log "Trouves: $($result.Count) utilisateurs" "Success"
    return $result
}

function Load-AllUsers {
    param([bool]$ActiveOnly, [bool]$LockedOnly)
    Write-Log "Chargement de tous les utilisateurs..." "Info"
    $f   = if ($ActiveOnly) { "Enabled -eq `$true" } else { "*" }
    $all = Get-ADUser -Filter $f -Properties Name,SamAccountName,mail,Department,Title,Enabled,DistinguishedName -ErrorAction Stop

    $lockedDNs = Get-LockedDNs
    Write-Log "Comptes verrouilles detectes: $($lockedDNs.Count)" "Info"
    foreach ($u in $all) {
        $u | Add-Member -NotePropertyName 'LockedOut' -NotePropertyValue $lockedDNs.ContainsKey($u.DistinguishedName) -Force
    }
    if ($LockedOnly) { $all = @($all | Where-Object { $_.LockedOut -eq $true }) }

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

function Search-ADGroups {
    param([string]$GroupNames,[string]$Descriptions,[string]$Scope,[string]$Category)
    Write-LogGroups "Recherche groupes..." "Info"

    $seen  = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $raw   = [System.Collections.Generic.List[object]]::new()
    $split = { param($s) $s -split ";" | ForEach-Object Trim | Where-Object { $_ -ne "" } }
    $nameList = & $split $GroupNames
    $descList = & $split $Descriptions

    # Fonction interne pour eviter la repetition
    function Invoke-GrpQuery([string]$BaseFilter) {
        $f = $BaseFilter
        if ($Scope     -ne "Tous les scopes") { $f += " -and GroupScope -eq '$Scope'" }
        if ($Category  -ne "Toutes")          { $f += " -and GroupCategory -eq '$Category'" }
        Get-ADGroup -Filter $f -Properties GroupScope,GroupCategory,Members,Description -ErrorAction SilentlyContinue |
            Where-Object { $seen.Add($_.DistinguishedName) } |
            ForEach-Object { $raw.Add($_) }
    }

    foreach ($n in $nameList)  { Invoke-GrpQuery "Name -like '*$n*'" }
    foreach ($d in $descList)  { Invoke-GrpQuery "Description -like '*$d*'" }

    # Cas : aucun terme texte mais filtres scope/category actifs
    if ($nameList.Count -eq 0 -and $descList.Count -eq 0) {
        $parts = @()
        if ($Scope    -ne "Tous les scopes") { $parts += "GroupScope -eq '$Scope'" }
        if ($Category -ne "Toutes")          { $parts += "GroupCategory -eq '$Category'" }
        $f = if ($parts.Count -gt 0) { $parts -join " -and " } else { "*" }
        Get-ADGroup -Filter $f -Properties GroupScope,GroupCategory,Members,Description -ErrorAction SilentlyContinue |
            Where-Object { $seen.Add($_.DistinguishedName) } |
            ForEach-Object { $raw.Add($_) }
    }

    $result = @($raw | ForEach-Object { New-GroupItem $_ } | Sort-Object Name)
    Write-LogGroups "Trouves: $($result.Count) groupes" "Success"
    return $result
}

function Load-GroupMembers {
    param([string]$GroupDN)
    Write-LogGroups "Chargement membres..." "Info"
    try {
        $members = Get-ADGroupMember -Identity $GroupDN -ErrorAction Stop
        $result  = [System.Collections.Generic.List[UserItem]]::new()
        foreach ($m in $members) {
            $item = [UserItem]::new()
            switch ($m.objectClass) {
                'user' {
                    $u = Get-ADUser -Identity $m.DistinguishedName -Properties mail,SamAccountName -ErrorAction SilentlyContinue
                    if ($u) { $item.Name=$u.Name; $item.SamAccountName=$u.SamAccountName; $item.Email=if($u.mail){$u.mail}else{"-"} }
                    $item.Title = "Utilisateur"
                }
                'group'    { $item.Name=$m.Name; $item.SamAccountName=$m.SamAccountName; $item.Title="Groupe" }
                'computer' { $item.Name=$m.Name; $item.SamAccountName=$m.SamAccountName; $item.Title="Ordinateur" }
                default    { $item.Name=$m.Name; $item.SamAccountName=$m.SamAccountName; $item.Title=$m.objectClass }
            }
            if ([string]::IsNullOrEmpty($item.Email)) { $item.Email = "-" }
            $item.DN = $m.DistinguishedName; $item.IsSelected = $false
            $result.Add($item)
        }
        Write-LogGroups "Charges: $($result.Count) membres" "Success"
        return $result | Sort-Object Name
    }
    catch { Write-LogGroups "Erreur: $($_.Exception.Message)" "Error"; return @() }
}

# ══════════════════════════════════════════════════════════════════
# AFFICHAGE LISTES
# ══════════════════════════════════════════════════════════════════
function Update-UsersListView {
    if (-not $lvUsers) { return }
    $lvUsers.Items.Clear()
    $ft  = $c['txtFilterUsers'].Text.ToLower(); if ($ft -eq "filtrer...") { $ft = "" }
    $sf  = $c['cmbUserFilter'].SelectedItem.Content
    # FIX: applique le filtre chkLockedOnly independamment du combobox
    $lok = if ($c['chkLockedOnly']) { [bool]$c['chkLockedOnly'].IsChecked } else { $false }

    $list = $script:AllUsers
    $list = switch ($sf) {
        "Actifs"      { $list | Where-Object { $_.Enabled   -eq $true  } }
        "Desactives"  { $list | Where-Object { $_.Enabled   -eq $false } }
        "Verrouilles" { $list | Where-Object { $_.LockedOut -eq $true  } }
        default       { $list }
    }
    if ($lok) { $list = $list | Where-Object { $_.LockedOut -eq $true } }
    if ($ft)  {
        $list = $list | Where-Object {
            $_.Name.ToLower().Contains($ft)           -or
            $_.SamAccountName.ToLower().Contains($ft) -or
            $_.Email.ToLower().Contains($ft)           -or
            $_.Department.ToLower().Contains($ft)
        }
    }
    foreach ($u in $list) { $lvUsers.Items.Add($u) }
    if ($c['lblUserResults']) { $c['lblUserResults'].Text = "Resultats: $($lvUsers.Items.Count)" }
    Update-Statistics
}

function Update-GroupsListView {
    if (-not $lvGroups) { return }
    $lvGroups.Items.Clear()
    $ft = $c['txtFilterGroups'].Text.ToLower(); if ($ft -eq "filtrer groupes...") { $ft = "" }
    $sf = $c['cmbGroupScope'].SelectedItem.Content
    $list = $script:AllGroups
    if ($sf -ne "Tous") { $list = $list | Where-Object { $_.Scope -eq $sf } }
    if ($ft)            { $list = $list | Where-Object { $_.Name.ToLower().Contains($ft) } }
    foreach ($g in $list) { $lvGroups.Items.Add($g) }
    if ($c['lblGroupCount']) { $c['lblGroupCount'].Text = "$($lvGroups.Items.Count) groupes" }
    Update-Statistics
}

function Update-GroupsFoundView {
    if (-not $lvGroupsFound) { return }
    $lvGroupsFound.Items.Clear()
    $ft   = $c['txtFilterGroupList'].Text.ToLower(); if ($ft -eq "filtrer la liste...") { $ft = "" }
    $list = $script:GroupsSearchResults
    if ($ft) { $list = $list | Where-Object { $_.Name.ToLower().Contains($ft) -or $_.Description.ToLower().Contains($ft) } }
    foreach ($g in $list) { $lvGroupsFound.Items.Add($g) }
    if ($c['lblGroupResults']) { $c['lblGroupResults'].Text = "Resultats: $($lvGroupsFound.Items.Count)" }
}

function Update-GroupMembersView {
    if (-not $lvGroupMembers) { return }
    $lvGroupMembers.Items.Clear()
    $ft   = $c['txtFilterMembers'].Text.ToLower(); if ($ft -eq "filtrer membres...") { $ft = "" }
    $list = $script:SelectedGroupMembers
    if ($ft) {
        $list = $list | Where-Object {
            $_.Name.ToLower().Contains($ft) -or
            $_.SamAccountName.ToLower().Contains($ft) -or
            $_.Email.ToLower().Contains($ft)
        }
    }
    foreach ($m in $list) { $lvGroupMembers.Items.Add($m) }
    if ($c['lblMemberCount']) { $c['lblMemberCount'].Text = "$($lvGroupMembers.Items.Count) membre(s)" }
}

# ══════════════════════════════════════════════════════════════════
# OPERATIONS MASSIVES
# ══════════════════════════════════════════════════════════════════
function Invoke-MassOperation {
    param([object[]]$Users,[object[]]$Groups,[ValidateSet("Add","Remove")][string]$Action)
    $ok=0; $skip=0; $err=0; $total=$Users.Count*$Groups.Count; $cur=0
    foreach ($u in $Users) {
        foreach ($g in $Groups) {
            $cur++
            if ($lblProgress) { $lblProgress.Text = "$cur / $total" }
            try {
                if ($Action -eq "Add") { Add-ADGroupMember    -Identity $g.DN -Members $u.DN -ErrorAction Stop }
                else                   { Remove-ADGroupMember -Identity $g.DN -Members $u.DN -Confirm:$false -ErrorAction Stop }
                $ok++
            }
            catch {
                if ($_.Exception.Message -match "already a member|deja membre|not a member|pas membre") { $skip++ }
                else { $err++; Write-Log "$($u.Name) -> $($g.Name): $($_.Exception.Message)" "Error" }
            }
        }
    }
    $verb = if ($Action -eq "Add") { "Ajoutes" } else { "Retires" }
    Write-Log "${verb}: $ok | Ignores: $skip | Erreurs: $err" "Success"
    return @{ Ok=$ok; Skip=$skip; Err=$err }
}

function Invoke-AccountAction {
    param([object[]]$Users,[ValidateSet("Enable","Disable","Unlock")][string]$Action)
    $ok=0; $skip=0; $err=0
    foreach ($u in $Users) {
        try {
            $doAction = switch ($Action) {
                "Enable"  { -not $u.Enabled }
                "Disable" { $u.Enabled }
                "Unlock"  { $u.LockedOut }
            }
            if ($doAction) {
                switch ($Action) {
                    "Enable"  { Enable-ADAccount  -Identity $u.DN -ErrorAction Stop; $u.Enabled=$true }
                    "Disable" { Disable-ADAccount -Identity $u.DN -ErrorAction Stop; $u.Enabled=$false }
                    "Unlock"  { Unlock-ADAccount  -Identity $u.DN -ErrorAction Stop; $u.LockedOut=$false }
                }
                $ok++; Write-Log "$Action OK: $($u.Name)" "Success"
            } else { $skip++; Write-Log "Ignore (etat deja correct): $($u.Name)" "Warning" }
        }
        catch { $err++; Write-Log "Erreur $($u.Name): $($_.Exception.Message)" "Error" }
    }
    Write-Log "Termine - OK:$ok Ignores:$skip Erreurs:$err" "Success"
    return @{ Ok=$ok; Skip=$skip; Err=$err }
}

# ══════════════════════════════════════════════════════════════════
# REINITIALISATION MDP — dialog WPF natif (FIX: plus de VisualBasic)
# ══════════════════════════════════════════════════════════════════
function Invoke-ResetPassword {
    param([object[]]$Users)
    $pwd = Show-TextInputDialog `
        -Title  "Reinitialiser le mot de passe" `
        -Label  "Nouveau mot de passe pour $($Users.Count) compte(s).`nLaissez vide pour generer un mot de passe aleatoire securise." `
        -Default "" -MultiLine $false -Width 520 -Height 240

    if ($null -eq $pwd) { Write-Log "Reinit. MDP annulee" "Warning"; return }

    if ([string]::IsNullOrWhiteSpace($pwd)) {
        $chars = 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789!@#$%&*'
        $rng   = [System.Security.Cryptography.RandomNumberGenerator]::Create()
        $bytes = New-Object byte[] 16
        $rng.GetBytes($bytes)
        $pwd   = -join ($bytes | ForEach-Object { $chars[$_ % $chars.Length] })
        Write-Log "MDP aleatoire genere" "Warning"
        [System.Windows.MessageBox]::Show(
            "Mot de passe genere pour $($Users.Count) compte(s):`n`n$pwd`n`nCopiez-le maintenant — il ne sera plus affiche!",
            "Mot de passe genere", "OK", "Warning")
    }

    $secPwd = ConvertTo-SecureString $pwd -AsPlainText -Force
    $ok=0; $err=0
    foreach ($u in $Users) {
        try {
            Set-ADAccountPassword -Identity $u.DN -NewPassword $secPwd -Reset -ErrorAction Stop
            Set-ADUser -Identity $u.DN -ChangePasswordAtLogon $true -ErrorAction SilentlyContinue
            $ok++; Write-Log "MDP reinitialise: $($u.Name)" "Success"
        }
        catch { $err++; Write-Log "Erreur MDP $($u.Name): $($_.Exception.Message)" "Error" }
    }
    [System.Windows.MessageBox]::Show("Reinit. terminee!`nOK: $ok | Erreurs: $err", "Resultat", "OK", "Information")
}

# ══════════════════════════════════════════════════════════════════
# TROUVER COMPTES VERROUILLES — charge dans la liste principale
# ══════════════════════════════════════════════════════════════════
function Find-LockedAccounts {
    Write-Log "Recherche comptes verrouilles..." "Info"
    Set-Status "Recherche verrouilles..." $true
    try {
        $locked = @(Search-ADAccount -LockedOut -UsersOnly -ErrorAction Stop)
        if ($locked.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Aucun compte verrouille trouve.", "Information", "OK", "Information")
            Write-Log "Aucun compte verrouille" "Info"
            return
        }
        $script:AllUsers.Clear(); $lvUsers.Items.Clear()
        foreach ($l in $locked) {
            try {
                $u = Get-ADUser -Identity $l.DistinguishedName `
                    -Properties Name,SamAccountName,mail,Department,Title,Enabled,DistinguishedName `
                    -ErrorAction SilentlyContinue
                if ($u) {
                    $u | Add-Member -NotePropertyName 'LockedOut' -NotePropertyValue $true -Force
                    $script:AllUsers.Add((New-UserItem $u))
                }
            } catch {}
        }
        Update-UsersListView
        Write-Log "$($script:AllUsers.Count) compte(s) verrouille(s) charges" "Success"
        [System.Windows.MessageBox]::Show(
            "$($script:AllUsers.Count) compte(s) verrouille(s) charges dans la liste.",
            "Comptes verrouilles", "OK", "Warning")
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false }
}

# ══════════════════════════════════════════════════════════════════
# COPIER PERMISSIONS — dialog WPF natif
# ══════════════════════════════════════════════════════════════════
function Copy-UserPermissions {
    param([object[]]$TargetUsers)
    $sourceName = Show-TextInputDialog `
        -Title  "Copier les permissions" `
        -Label  "Utilisateur SOURCE (login SAM ou nom complet) :`nSes groupes seront copies vers $($TargetUsers.Count) utilisateur(s)." `
        -Default "" -MultiLine $false -Width 520 -Height 230

    if ([string]::IsNullOrWhiteSpace($sourceName)) { Write-Log "Copie permissions annulee" "Warning"; return }

    try {
        $srcAD = Get-ADUser -Filter "SamAccountName -eq '$sourceName' -or Name -like '*$sourceName*'" `
            -ErrorAction Stop | Select-Object -First 1
        if (-not $srcAD) {
            [System.Windows.MessageBox]::Show("Utilisateur source '$sourceName' introuvable!", "Erreur", "OK", "Error")
            return
        }
        $srcGroups = @(Get-ADPrincipalGroupMembership -Identity $srcAD.DistinguishedName -ErrorAction Stop)
        Write-Log "Source: $($srcAD.Name) — $($srcGroups.Count) groupe(s) a copier" "Info"

        $ok=0; $skip=0; $err=0; $total=$TargetUsers.Count * $srcGroups.Count; $cur=0
        foreach ($t in $TargetUsers) {
            Write-Log "-> Copie vers: $($t.Name)" "Info"
            foreach ($g in $srcGroups) {
                $cur++
                if ($lblProgress) { $lblProgress.Text = "$cur / $total" }
                try {
                    Add-ADGroupMember -Identity $g.DistinguishedName -Members $t.DN -ErrorAction Stop
                    $ok++
                }
                catch {
                    if ($_.Exception.Message -match "already a member|deja membre") { $skip++ }
                    else { $err++; Write-Log "Erreur $($g.Name): $($_.Exception.Message)" "Error" }
                }
            }
        }
        Write-Log "Copie terminee — OK:$ok | Deja membres:$skip | Erreurs:$err" "Success"
        [System.Windows.MessageBox]::Show(
            "Copie terminee!`nOK: $ok | Deja membres: $skip | Erreurs: $err",
            "Resultat", "OK", "Information")
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { if ($lblProgress) { $lblProgress.Text = "" } }
}

# ══════════════════════════════════════════════════════════════════
# AUDIT UTILISATEUR
# ══════════════════════════════════════════════════════════════════
function Get-UserAudit {
    param([string]$UserDN)
    try {
        $u      = Get-ADUser -Identity $UserDN -Properties * -ErrorAction Stop
        $groups = @(Get-ADPrincipalGroupMembership -Identity $UserDN -ErrorAction SilentlyContinue |
                    Select-Object -ExpandProperty Name | Sort-Object)

        Write-Log "=== AUDIT: $($u.Name) ===" "Info"
        Write-Log "Login:$($u.SamAccountName) | Email:$($u.mail) | Dept:$($u.Department)" "Info"
        Write-Log "Actif:$(if($u.Enabled){'OUI'}else{'NON'}) | Verr:$(if($u.LockedOut){'OUI'}else{'NON'})" "Info"
        Write-Log "Derniere connexion: $($u.LastLogonDate)" "Info"
        Write-Log "Groupes ($($groups.Count)): $($groups -join ', ')" "Info"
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
Login        : $($u.SamAccountName)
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
Expire        : $(if($u.PasswordExpired){'OUI'}else{'NON'})
Jamais expire : $(if($u.PasswordNeverExpires){'OUI'}else{'NON'})
Derniere modif: $($u.PasswordLastSet)

--- CONNEXIONS ---
Derniere connexion  : $($u.LastLogonDate)
Nb mauvais MDP      : $($u.BadLogonCount)

--- GROUPES ($($groups.Count)) ---
$($groups | ForEach-Object { "  - $_" } | Out-String)
================================================================
"@ | Out-File -FilePath $dlg.FileName -Encoding UTF8
            Write-Log "Audit exporte: $($dlg.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Audit exporte!", "Export", "OK", "Information")
        }
    }
    catch { Write-Log "Erreur audit: $($_.Exception.Message)" "Error" }
}

# ══════════════════════════════════════════════════════════════════
# GESTION MEMBRES DE GROUPES (onglet Gestion Groupes)
# ══════════════════════════════════════════════════════════════════
function Add-UsersToSelectedGroup {
    if (-not $script:CurrentSelectedGroup) {
        [System.Windows.MessageBox]::Show("Aucun groupe selectionne!", "Attention", "OK", "Warning"); return
    }
    # FIX: dialog WPF natif au lieu de VisualBasic.InputBox
    $input = Show-TextInputDialog `
        -Title     "Ajouter des utilisateurs" `
        -Label     "Utilisateurs a ajouter au groupe [$($script:CurrentSelectedGroup.Name)]`n(un par ligne : login, nom complet ou email)" `
        -Default   "" -MultiLine $true -Width 560 -Height 340

    if ($null -eq $input -or [string]::IsNullOrWhiteSpace($input)) {
        Write-LogGroups "Ajout annule" "Warning"; return
    }

    $usersList = $input -split "`n" | ForEach-Object Trim | Where-Object { $_ -ne "" }
    Write-LogGroups "=== AJOUT AU GROUPE: $($script:CurrentSelectedGroup.Name) ===" "Info"
    $ok=0; $err=0; $notFound=0; $already=0

    foreach ($userName in $usersList) {
        try {
            $user = Get-ADUser -Filter "SamAccountName -eq '$userName' -or Name -like '*$userName*' -or mail -like '*$userName*'" `
                -ErrorAction Stop | Select-Object -First 1
            if (-not $user) { $notFound++; Write-LogGroups "Introuvable: $userName" "Error"; continue }
            Add-ADGroupMember -Identity $script:CurrentSelectedGroup.DN -Members $user.DistinguishedName -ErrorAction Stop
            $ok++; Write-LogGroups "Ajoute: $($user.Name)" "Success"
        }
        catch {
            if ($_.Exception.Message -match "already a member|deja membre") {
                $already++; Write-LogGroups "Deja membre: $userName" "Warning"
            } else { $err++; Write-LogGroups "Erreur $userName : $($_.Exception.Message)" "Error" }
        }
    }
    Write-LogGroups "Ajoutes:$ok | Deja:$already | Introuvables:$notFound | Erreurs:$err" "Success"
    [System.Windows.MessageBox]::Show(
        "Ajout termine!`nAjoutes: $ok`nDeja membres: $already`nIntrouvables: $notFound`nErreurs: $err",
        "Resultat", "OK", "Information")
    if ($ok -gt 0) {
        $script:SelectedGroupMembers = Load-GroupMembers -GroupDN $script:CurrentSelectedGroup.DN
        Update-GroupMembersView
    }
}

function Remove-UsersFromSelectedGroup {
    if (-not $script:CurrentSelectedGroup) {
        [System.Windows.MessageBox]::Show("Aucun groupe selectionne!", "Attention", "OK", "Warning"); return
    }
    $selected = $script:SelectedGroupMembers | Where-Object IsSelected
    if ($selected.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun membre selectionne!", "Attention", "OK", "Warning"); return
    }
    if ([System.Windows.MessageBox]::Show(
        "Retirer $($selected.Count) membre(s) du groupe?`n`nGroupe: $($script:CurrentSelectedGroup.Name)",
        "Confirmation", "YesNo", "Warning") -eq "No") {
        Write-LogGroups "Retrait annule" "Warning"; return
    }
    Write-LogGroups "=== RETRAIT DU GROUPE: $($script:CurrentSelectedGroup.Name) ===" "Info"
    $ok=0; $err=0
    foreach ($member in $selected) {
        try {
            Remove-ADGroupMember -Identity $script:CurrentSelectedGroup.DN -Members $member.DN -Confirm:$false -ErrorAction Stop
            $ok++; Write-LogGroups "Retire: $($member.Name)" "Success"
        }
        catch { $err++; Write-LogGroups "Erreur $($member.Name): $($_.Exception.Message)" "Error" }
    }
    Write-LogGroups "Retires:$ok | Erreurs:$err" "Success"
    [System.Windows.MessageBox]::Show("Retrait termine!`nRetires: $ok`nErreurs: $err", "Resultat", "OK", "Information")
    if ($ok -gt 0) {
        $script:SelectedGroupMembers = Load-GroupMembers -GroupDN $script:CurrentSelectedGroup.DN
        Update-GroupMembersView
    }
}

# ══════════════════════════════════════════════════════════════════
# GERER DROITS — fenetre dediee double liste
# ══════════════════════════════════════════════════════════════════
function Show-UserRightsManagement {
    param([object]$User)
    try { $au = Get-ADUser -Identity $User.DN -Properties mail,SamAccountName,Name -ErrorAction Stop }
    catch { [System.Windows.MessageBox]::Show("Erreur: $($_.Exception.Message)", "Erreur", "OK", "Error"); return }

    [xml]$mx = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gestion des Droits Utilisateur" Height="750" Width="1200"
        WindowStartupLocation="CenterScreen" Background="#FFF5F7FA" ResizeMode="CanResize">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="10,7"/><Setter Property="Margin" Value="0,4"/>
      <Setter Property="FontSize" Value="12"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
            <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="5" Opacity="0.07" Color="Black"/></Border.Effect>
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.85"/></Trigger>
            <Trigger Property="IsPressed"   Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.70"/></Trigger>
            <Trigger Property="IsEnabled"   Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.40"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8,6"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#FFE2E8F0"/>
      <Setter Property="BorderThickness" Value="1"/>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="FontSize" Value="12"/><Setter Property="Padding" Value="7,5"/>
    </Style>
  </Window.Resources>
  <Grid Margin="14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#FF1E3A8A" CornerRadius="8" Padding="16,11" Margin="0,0,0,12">
      <Grid>
        <StackPanel>
          <TextBlock Text="Gestion des Droits Utilisateur" FontSize="17" FontWeight="SemiBold" Foreground="White"/>
          <TextBlock x:Name="lblMUserInfo" Text="" FontSize="11" Foreground="#FF93C5FD" Margin="0,3,0,0"/>
        </StackPanel>
        <TextBlock x:Name="lblMStatus" Text="Pret" HorizontalAlignment="Right" VerticalAlignment="Center"
                   FontSize="11" Foreground="#FF93C5FD"/>
      </Grid>
    </Border>

    <Grid Grid.Row="1">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="*"/><ColumnDefinition Width="190"/><ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>

      <!-- Groupes actuels -->
      <GroupBox Grid.Column="0" Header="Groupes actuels" FontSize="12" Background="White" Padding="10" Margin="0,0,6,0">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>
          <StackPanel Grid.Row="0" Margin="0,0,0,8">
            <TextBlock x:Name="lblCurrCount" Text="0 groupe(s)" FontSize="11" Foreground="#FF4F46E5" Margin="0,0,0,5"/>
            <TextBox x:Name="txtMFilterCurr" Height="30" Text="Filtrer..." Foreground="#FF9CA3AF"/>
          </StackPanel>
          <ListView x:Name="lvMCurr" Grid.Row="1" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1" SelectionMode="Multiple">
            <ListView.View><GridView>
              <GridViewColumn Header="" Width="32">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Nom du groupe" Width="210">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <TextBlock Text="{Binding Name}" Foreground="#FF1E293B"/>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Scope" Width="82">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <Border Background="{Binding ScopeColor}" CornerRadius="4" Padding="4,2">
                    <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" HorizontalAlignment="Center"/>
                  </Border>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="68"/>
            </GridView></ListView.View>
          </ListView>
          <StackPanel Grid.Row="2" Margin="0,6,0,0">
            <Button x:Name="btnMSelAllCurr" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="28" FontSize="11"/>
            <Button x:Name="btnMClrCurr"    Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="28" FontSize="11"/>
          </StackPanel>
        </Grid>
      </GroupBox>

      <!-- Boutons centraux -->
      <StackPanel Grid.Column="1" VerticalAlignment="Center" Margin="10,0">
        <Button x:Name="btnMAdd"     Content="Ajouter ▶"  Background="#FF16A34A" Foreground="White" Height="46" FontSize="12" Margin="0,8"/>
        <TextBlock Text="Ajouter les groupes selectionnes a droite" FontSize="9" Foreground="#FF64748B"
                   TextAlignment="Center" TextWrapping="Wrap" Margin="4,0,4,14"/>
        <Button x:Name="btnMRemove"  Content="◀ Retirer"  Background="#FFDC2626" Foreground="White" Height="46" FontSize="12" Margin="0,8"/>
        <TextBlock Text="Retirer les groupes selectionnes a gauche" FontSize="9" Foreground="#FF64748B"
                   TextAlignment="Center" TextWrapping="Wrap" Margin="4,0,4,14"/>
        <Separator Margin="4,10" Background="#FFE2E8F0"/>
        <Button x:Name="btnMCopyTo"  Content="Copier vers..." Background="#FF7C3AED" Foreground="White" Height="40" FontSize="12" Margin="0,8"/>
        <TextBlock Text="Copier tous les groupes vers d'autres utilisateurs" FontSize="9" Foreground="#FF64748B"
                   TextAlignment="Center" TextWrapping="Wrap" Margin="4,0,4,14"/>
        <Separator Margin="4,10" Background="#FFE2E8F0"/>
        <Button x:Name="btnMRefresh" Content="↺ Actualiser" Background="#FF0891B2" Foreground="White" Height="34" Margin="0,4"/>
      </StackPanel>

      <!-- Groupes disponibles -->
      <GroupBox Grid.Column="2" Header="Groupes disponibles" FontSize="12" Background="White" Padding="10" Margin="6,0,0,0">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>
          <StackPanel Grid.Row="0" Margin="0,0,0,8">
            <TextBlock x:Name="lblAvailCount" Text="0 groupe(s)" FontSize="11" Foreground="#FF4F46E5" Margin="0,0,0,5"/>
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="108"/></Grid.ColumnDefinitions>
              <TextBox x:Name="txtMFilterAvail" Grid.Column="0" Height="30" Text="Filtrer..." Foreground="#FF9CA3AF"/>
              <ComboBox x:Name="cmbMScope" Grid.Column="1" Height="30" SelectedIndex="0" Margin="5,0,0,0">
                <ComboBoxItem Content="Tous"/><ComboBoxItem Content="Global"/>
                <ComboBoxItem Content="Universal"/><ComboBoxItem Content="DomainLocal"/>
              </ComboBox>
            </Grid>
          </StackPanel>
          <ListView x:Name="lvMAvail" Grid.Row="1" Background="White" BorderBrush="#FFE2E8F0" BorderThickness="1" SelectionMode="Multiple">
            <ListView.View><GridView>
              <GridViewColumn Header="" Width="32">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Nom du groupe" Width="210">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <TextBlock Text="{Binding Name}" Foreground="#FF1E293B"/>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Scope" Width="82">
                <GridViewColumn.CellTemplate><DataTemplate>
                  <Border Background="{Binding ScopeColor}" CornerRadius="4" Padding="4,2">
                    <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" HorizontalAlignment="Center"/>
                  </Border>
                </DataTemplate></GridViewColumn.CellTemplate>
              </GridViewColumn>
              <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="68"/>
            </GridView></ListView.View>
          </ListView>
          <StackPanel Grid.Row="2" Margin="0,6,0,0">
            <Button x:Name="btnMSelAllAvail" Content="Tout selectionner"   Background="#FF6366F1" Foreground="White" Height="28" FontSize="11"/>
            <Button x:Name="btnMClrAvail"    Content="Tout deselectionner" Background="#FF8B5CF6" Foreground="White" Height="28" FontSize="11"/>
          </StackPanel>
        </Grid>
      </GroupBox>
    </Grid>

    <Border Grid.Row="2" Background="White" CornerRadius="6" Padding="12,8" Margin="0,10,0,0">
      <Border.Effect><DropShadowEffect ShadowDepth="1" BlurRadius="5" Opacity="0.05" Color="Black"/></Border.Effect>
      <Grid>
        <TextBlock x:Name="lblMStatusBar" Text="Pret" FontSize="11" Foreground="#FF059669" VerticalAlignment="Center"/>
        <Button x:Name="btnMClose" Content="Fermer" HorizontalAlignment="Right" Width="100" Height="32"
                Background="#FFE2E8F0" Foreground="#FF1E293B"/>
      </Grid>
    </Border>
  </Grid>
</Window>
"@

    $mr = New-Object System.Xml.XmlNodeReader $mx
    $mw = [Windows.Markup.XamlReader]::Load($mr)

    # Controles de la fenetre droits
    $lblMUserInfo   = $mw.FindName("lblMUserInfo")
    $lblMStatus     = $mw.FindName("lblMStatus")
    $lblMStatusBar  = $mw.FindName("lblMStatusBar")
    $lblCurrCount   = $mw.FindName("lblCurrCount")
    $lblAvailCount  = $mw.FindName("lblAvailCount")
    $txtMFilterCurr = $mw.FindName("txtMFilterCurr")
    $txtMFilterAvail= $mw.FindName("txtMFilterAvail")
    $cmbMScope      = $mw.FindName("cmbMScope")
    $lvMCurr        = $mw.FindName("lvMCurr")
    $lvMAvail       = $mw.FindName("lvMAvail")
    $btnMSelAllCurr = $mw.FindName("btnMSelAllCurr")
    $btnMClrCurr    = $mw.FindName("btnMClrCurr")
    $btnMSelAllAvail= $mw.FindName("btnMSelAllAvail")
    $btnMClrAvail   = $mw.FindName("btnMClrAvail")
    $btnMAdd        = $mw.FindName("btnMAdd")
    $btnMRemove     = $mw.FindName("btnMRemove")
    $btnMCopyTo     = $mw.FindName("btnMCopyTo")
    $btnMRefresh    = $mw.FindName("btnMRefresh")
    $btnMClose      = $mw.FindName("btnMClose")

    $lblMUserInfo.Text = "$($au.Name)  —  $($au.SamAccountName)  —  $($au.mail)"

    $script:MCurrGroups  = [System.Collections.Generic.List[GroupItem]]::new()
    $script:MAvailGroups = [System.Collections.Generic.List[GroupItem]]::new()

    function Set-MStatus { param([string]$Msg)
        $lblMStatus.Text = $Msg; $lblMStatusBar.Text = $Msg
    }

    function Update-MCurrView {
        $lvMCurr.Items.Clear()
        $ft = $txtMFilterCurr.Text.ToLower(); if ($ft -eq "filtrer...") { $ft = "" }
        $fl = $script:MCurrGroups
        if ($ft) { $fl = $fl | Where-Object { $_.Name.ToLower().Contains($ft) } }
        foreach ($g in ($fl | Sort-Object Name)) { $lvMCurr.Items.Add($g) }
        $lblCurrCount.Text = "$($lvMCurr.Items.Count) groupe(s)"
    }

    function Update-MAvailView {
        $lvMAvail.Items.Clear()
        $ft = $txtMFilterAvail.Text.ToLower(); if ($ft -eq "filtrer...") { $ft = "" }
        $sc = $cmbMScope.SelectedItem.Content
        $fl = $script:MAvailGroups
        if ($sc -ne "Tous") { $fl = $fl | Where-Object { $_.Scope -eq $sc } }
        if ($ft)            { $fl = $fl | Where-Object { $_.Name.ToLower().Contains($ft) } }
        foreach ($g in ($fl | Sort-Object Name)) { $lvMAvail.Items.Add($g) }
        $lblAvailCount.Text = "$($lvMAvail.Items.Count) groupe(s)"
    }

    function Load-MGroups {
        Set-MStatus "Chargement des groupes..."
        $script:MCurrGroups.Clear(); $script:MAvailGroups.Clear()
        try {
            $currDNs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            Get-ADPrincipalGroupMembership -Identity $User.DN -ErrorAction Stop |
                ForEach-Object {
                    $currDNs.Add($_.DistinguishedName) | Out-Null
                    $gi = [GroupItem]::new()
                    $gi.Name = $_.Name; $gi.DN = $_.DistinguishedName
                    $gi.Scope = $_.GroupScope.ToString()
                    $gi.Category = $_.GroupCategory.ToString()
                    $gi.ScopeColor = Get-ScopeColor $gi.Scope
                    $gi.IsSelected = $false
                    $script:MCurrGroups.Add($gi)
                }

            Get-ADGroup -Filter * -Properties GroupScope,GroupCategory,Description -ErrorAction Stop |
                Where-Object { -not $currDNs.Contains($_.DistinguishedName) } |
                ForEach-Object {
                    $gi = [GroupItem]::new()
                    $gi.Name = $_.Name; $gi.DN = $_.DistinguishedName
                    $gi.Scope = $_.GroupScope.ToString()
                    $gi.Category = $_.GroupCategory.ToString()
                    $gi.ScopeColor = Get-ScopeColor $gi.Scope
                    $gi.Description = if ($_.Description) { $_.Description } else { "" }
                    $gi.IsSelected = $false
                    $script:MAvailGroups.Add($gi)
                }
            Set-MStatus "Pret — $($script:MCurrGroups.Count) actuels, $($script:MAvailGroups.Count) disponibles"
        }
        catch { Set-MStatus "Erreur chargement: $($_.Exception.Message)" }
        Update-MCurrView; Update-MAvailView
    }

    # Evenements fenetre droits
    $txtMFilterCurr.Add_GotFocus({  if ($txtMFilterCurr.Text  -eq "Filtrer...") { $txtMFilterCurr.Text="";  $txtMFilterCurr.Foreground="#FF1E293B" } })
    $txtMFilterCurr.Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($txtMFilterCurr.Text))  { $txtMFilterCurr.Text="Filtrer...";  $txtMFilterCurr.Foreground="#FF9CA3AF" } })
    $txtMFilterCurr.Add_TextChanged({ Update-MCurrView })

    $txtMFilterAvail.Add_GotFocus({  if ($txtMFilterAvail.Text -eq "Filtrer...") { $txtMFilterAvail.Text=""; $txtMFilterAvail.Foreground="#FF1E293B" } })
    $txtMFilterAvail.Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($txtMFilterAvail.Text)) { $txtMFilterAvail.Text="Filtrer..."; $txtMFilterAvail.Foreground="#FF9CA3AF" } })
    $txtMFilterAvail.Add_TextChanged({ Update-MAvailView })
    $cmbMScope.Add_SelectionChanged({ Update-MAvailView })

    $btnMSelAllCurr.Add_Click({  foreach ($g in $script:MCurrGroups)  { $g.IsSelected=$true  }; $lvMCurr.Items.Refresh() })
    $btnMClrCurr.Add_Click({    foreach ($g in $script:MCurrGroups)  { $g.IsSelected=$false }; $lvMCurr.Items.Refresh() })
    $btnMSelAllAvail.Add_Click({ foreach ($g in $script:MAvailGroups) { $g.IsSelected=$true  }; $lvMAvail.Items.Refresh() })
    $btnMClrAvail.Add_Click({   foreach ($g in $script:MAvailGroups) { $g.IsSelected=$false }; $lvMAvail.Items.Refresh() })

    $btnMAdd.Add_Click({
        $sel = @($script:MAvailGroups | Where-Object IsSelected)
        if ($sel.Count -eq 0) { [System.Windows.MessageBox]::Show("Aucun groupe disponible selectionne.","Attention","OK","Warning"); return }
        if ([System.Windows.MessageBox]::Show("Ajouter $($sel.Count) groupe(s) a $($au.Name)?","Confirmation","YesNo","Question") -eq "No") { return }
        $ok=0; $err=0
        foreach ($g in $sel) {
            try { Add-ADGroupMember -Identity $g.DN -Members $User.DN -ErrorAction Stop; $ok++
                  Write-Log "Ajoute au groupe: $($g.Name)" "Success" }
            catch { $err++; Write-Log "Erreur ajout $($g.Name): $($_.Exception.Message)" "Error" }
        }
        [System.Windows.MessageBox]::Show("Ajoutes: $ok | Erreurs: $err","Resultat","OK","Information")
        if ($ok -gt 0) { Load-MGroups }
    })

    $btnMRemove.Add_Click({
        $sel = @($script:MCurrGroups | Where-Object IsSelected)
        if ($sel.Count -eq 0) { [System.Windows.MessageBox]::Show("Aucun groupe actuel selectionne.","Attention","OK","Warning"); return }
        if ([System.Windows.MessageBox]::Show("Retirer $($sel.Count) groupe(s) de $($au.Name)?","Confirmation","YesNo","Warning") -eq "No") { return }
        $ok=0; $err=0
        foreach ($g in $sel) {
            try { Remove-ADGroupMember -Identity $g.DN -Members $User.DN -Confirm:$false -ErrorAction Stop; $ok++
                  Write-Log "Retire du groupe: $($g.Name)" "Success" }
            catch { $err++; Write-Log "Erreur retrait $($g.Name): $($_.Exception.Message)" "Error" }
        }
        [System.Windows.MessageBox]::Show("Retires: $ok | Erreurs: $err","Resultat","OK","Information")
        if ($ok -gt 0) { Load-MGroups }
    })

    $btnMCopyTo.Add_Click({
        $targets = Show-TextInputDialog `
            -Title   "Copier vers d'autres utilisateurs" `
            -Label   "Utilisateurs cibles (un par ligne : login, nom ou email) :`n`nTous les groupes actuels de $($au.Name) seront copies." `
            -Default "" -MultiLine $true -Width 560 -Height 360
        if ($null -eq $targets -or [string]::IsNullOrWhiteSpace($targets)) { return }

        $targetList = $targets -split "`n" | ForEach-Object Trim | Where-Object { $_ -ne "" }
        $currGroups = @($script:MCurrGroups)
        $ok=0; $err=0; $notFound=0; $already=0

        foreach ($tName in $targetList) {
            try {
                $tUser = Get-ADUser -Filter "SamAccountName -eq '$tName' -or Name -like '*$tName*' -or mail -like '*$tName*'" `
                    -ErrorAction Stop | Select-Object -First 1
                if (-not $tUser) { $notFound++; Write-Log "Cible introuvable: $tName" "Warning"; continue }
                foreach ($g in $currGroups) {
                    try { Add-ADGroupMember -Identity $g.DN -Members $tUser.DistinguishedName -ErrorAction Stop; $ok++ }
                    catch {
                        if ($_.Exception.Message -match "already a member|deja membre") { $already++ }
                        else { $err++; Write-Log "Erreur $($g.Name) -> ${tName}: $($_.Exception.Message)" "Error" }
                    }
                }
            }
            catch { $err++; Write-Log "Erreur cible ${tName}: $($_.Exception.Message)" "Error" }
        }
        Write-Log "Copie vers: OK:$ok | Deja:$already | Introuvables:$notFound | Erreurs:$err" "Success"
        [System.Windows.MessageBox]::Show(
            "Copie terminee!`nOK: $ok | Deja membres: $already`nIntrouvables: $notFound | Erreurs: $err",
            "Resultat", "OK", "Information")
    })

    $btnMRefresh.Add_Click({ Load-MGroups })
    $btnMClose.Add_Click({  $mw.Close() })

    Load-MGroups
    $mw.ShowDialog() | Out-Null
}

# ══════════════════════════════════════════════════════════════════
# EVENEMENTS — ONGLET UTILISATEURS
# ══════════════════════════════════════════════════════════════════

# Recherche / Chargement
$c['btnSearchUsers'].Add_Click({
    Set-Status "Recherche..." $true; $c['btnSearchUsers'].IsEnabled=$false
    $script:AllUsers.Clear(); $lvUsers.Items.Clear()
    try {
        $found = Search-MultiCriteriaUsers `
            -Names      $c['txtSearchNames'].Text  -Emails  $c['txtSearchEmails'].Text `
            -Depts      $c['txtSearchDepts'].Text  -Logins  $c['txtSearchLogins'].Text `
            -ActiveOnly ([bool]$c['chkActiveOnly'].IsChecked) `
            -LockedOnly ([bool]$c['chkLockedOnly'].IsChecked)
        foreach ($u in $found) { $script:AllUsers.Add($u) }
        Update-UsersListView
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnSearchUsers'].IsEnabled=$true; if($lblProgress){$lblProgress.Text=""} }
})

$c['btnLoadAllUsers'].Add_Click({
    if ([System.Windows.MessageBox]::Show("Charger TOUS les utilisateurs?","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Chargement..." $true; $c['btnLoadAllUsers'].IsEnabled=$false
    $script:AllUsers.Clear(); $lvUsers.Items.Clear()
    try {
        $all = Load-AllUsers -ActiveOnly ([bool]$c['chkActiveOnly'].IsChecked) -LockedOnly ([bool]$c['chkLockedOnly'].IsChecked)
        foreach ($u in $all) { $script:AllUsers.Add($u) }
        Update-UsersListView
        [System.Windows.MessageBox]::Show("$($script:AllUsers.Count) utilisateurs charges.","Succes","OK","Information")
    }
    catch { Write-Log "Erreur: $($_.Exception.Message)" "Error" }
    finally { Set-Status "Pret" $false; $c['btnLoadAllUsers'].IsEnabled=$true; if($lblProgress){$lblProgress.Text=""} }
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

# Selection utilisateurs / groupes
$c['btnSelectAllUsers'].Add_Click({ foreach($u in $script:AllUsers){$u.IsSelected=$true};  $lvUsers.Items.Refresh();  Update-Statistics })
$c['btnClearUsers'].Add_Click({     foreach($u in $script:AllUsers){$u.IsSelected=$false}; $lvUsers.Items.Refresh();  Update-Statistics })
$c['btnSelectAllGroups'].Add_Click({ foreach($g in $script:AllGroups){$g.IsSelected=$true};  $lvGroups.Items.Refresh(); Update-Statistics })
$c['btnClearGroups'].Add_Click({     foreach($g in $script:AllGroups){$g.IsSelected=$false}; $lvGroups.Items.Refresh(); Update-Statistics })

# Attribution / Retrait massif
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
    finally { Set-Status "Pret" $false; $c['btnAssign'].IsEnabled=$true; if($lblProgress){$lblProgress.Text=""} }
})

$c['btnRemove'].Add_Click({
    $su=Get-SelectedUsers; $sg=Get-SelectedGroups
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if (-not (Assert-HasSelection "groupe" $sg))      { return }
    if ([System.Windows.MessageBox]::Show(
        "RETIRER $($su.Count) util. de $($sg.Count) groupe(s)?`n($($su.Count*$sg.Count) operations) — Action irreversible!",
        "Confirmation","YesNo","Warning") -eq "No") { return }
    Set-Status "Retrait..." $true; $c['btnRemove'].IsEnabled=$false
    try {
        Write-Log "=== RETRAIT MASSIF ===" "Info"
        $r = Invoke-MassOperation -Users $su -Groups $sg -Action "Remove"
        [System.Windows.MessageBox]::Show("Retrait termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnRemove'].IsEnabled=$true; if($lblProgress){$lblProgress.Text=""} }
})

# Gestion comptes
$c['btnUnlockAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    $locked = @($su | Where-Object { $_.LockedOut -eq $true })
    if ($locked.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun compte verrouille dans la selection.","Info","OK","Information"); return
    }
    if ([System.Windows.MessageBox]::Show("Deverrouiller $($locked.Count) compte(s)?","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Deverrouillage..." $true; $c['btnUnlockAccounts'].IsEnabled=$false
    try {
        $r = Invoke-AccountAction -Users $su -Action "Unlock"
        $lvUsers.Items.Refresh(); Update-Statistics
        [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information")
    }
    finally { Set-Status "Pret" $false; $c['btnUnlockAccounts'].IsEnabled=$true }
})

# FIX: btnResetPassword — handler complet avec dialog WPF natif
$c['btnResetPassword'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    Set-Status "Reinitialisation MDP..." $true; $c['btnResetPassword'].IsEnabled=$false
    try { Invoke-ResetPassword -Users $su }
    finally { Set-Status "Pret" $false; $c['btnResetPassword'].IsEnabled=$true }
})

$c['btnEnableAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if ([System.Windows.MessageBox]::Show("Activer $($su.Count) compte(s)?","Confirmation","YesNo","Question") -eq "No") { return }
    Set-Status "Activation..." $true; $c['btnEnableAccounts'].IsEnabled=$false
    try { $r=Invoke-AccountAction -Users $su -Action "Enable"; $lvUsers.Items.Refresh()
          [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information") }
    finally { Set-Status "Pret" $false; $c['btnEnableAccounts'].IsEnabled=$true }
})

$c['btnDisableAccounts'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    if ([System.Windows.MessageBox]::Show("DESACTIVER $($su.Count) compte(s)?`nLes utilisateurs ne pourront plus se connecter!","ATTENTION","YesNo","Warning") -eq "No") { return }
    Set-Status "Desactivation..." $true; $c['btnDisableAccounts'].IsEnabled=$false
    try { $r=Invoke-AccountAction -Users $su -Action "Disable"; $lvUsers.Items.Refresh()
          [System.Windows.MessageBox]::Show("Termine!`nOK: $($r.Ok) | Ignores: $($r.Skip) | Erreurs: $($r.Err)","Resultat","OK","Information") }
    finally { Set-Status "Pret" $false; $c['btnDisableAccounts'].IsEnabled=$true }
})

# Utilitaires
$c['btnAuditUser'].Add_Click({
    $su=Get-SelectedUsers
    if ($su.Count -ne 1) { [System.Windows.MessageBox]::Show("Selectionnez exactement UN utilisateur.","Attention","OK","Warning"); return }
    Set-Status "Audit..." $true; $c['btnAuditUser'].IsEnabled=$false
    try { Get-UserAudit -UserDN $su[0].DN }
    finally { Set-Status "Pret" $false; $c['btnAuditUser'].IsEnabled=$true }
})

# FIX: btnCopyPermissions — handler complet
$c['btnCopyPermissions'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    Set-Status "Copie permissions..." $true; $c['btnCopyPermissions'].IsEnabled=$false
    try { Copy-UserPermissions -TargetUsers $su }
    finally { Set-Status "Pret" $false; $c['btnCopyPermissions'].IsEnabled=$true; if($lblProgress){$lblProgress.Text=""} }
})

# FIX: btnManageUserRights — handler complet avec fenetre dediee
$c['btnManageUserRights'].Add_Click({
    $su=Get-SelectedUsers
    if ($su.Count -ne 1) { [System.Windows.MessageBox]::Show("Selectionnez exactement UN utilisateur.","Attention","OK","Warning"); return }
    $c['btnManageUserRights'].IsEnabled=$false
    try { Show-UserRightsManagement -User $su[0] }
    finally { $c['btnManageUserRights'].IsEnabled=$true }
})

# FIX: btnFindLockedAccounts — handler complet
$c['btnFindLockedAccounts'].Add_Click({
    $c['btnFindLockedAccounts'].IsEnabled=$false
    try { Find-LockedAccounts }
    finally { $c['btnFindLockedAccounts'].IsEnabled=$true }
})

# Exports
$c['btnExportUsers'].Add_Click({
    $su=Get-SelectedUsers
    if (-not (Assert-HasSelection "utilisateur" $su)) { return }
    $dlg=New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter="CSV (*.csv)|*.csv"; $dlg.FileName="users_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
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
    $dlg=New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter="CSV (*.csv)|*.csv"; $dlg.FileName="rapport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog()) {
        try {
            $rows = foreach ($u in $su) { foreach ($g in $sg) {
                [PSCustomObject]@{
                    Utilisateur=$u.Name; Login=$u.SamAccountName; Email=$u.Email
                    Groupe=$g.Name; Scope=$g.Scope; Type=$g.Category
                    Actif=$u.Enabled; Verrouille=$u.LockedOut
                }
            }}
            $rows | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            Write-Log "Rapport: $($dlg.FileName) ($($rows.Count) lignes)" "Success"
            [System.Windows.MessageBox]::Show("Rapport genere: $($rows.Count) lignes.","Succes","OK","Information")
        } catch { Write-Log "Erreur rapport: $($_.Exception.Message)" "Error" }
    }
})

$c['btnClearLog'].Add_Click({ if($txtLog){$txtLog.Clear()}; Write-Log "Journal efface" "Info" })

# Filtres temps reel — Utilisateurs
$c['txtFilterUsers'].Add_GotFocus({  if ($c['txtFilterUsers'].Text -eq "Filtrer...") { $c['txtFilterUsers'].Text=""; $c['txtFilterUsers'].Foreground="#FF1E293B" } })
$c['txtFilterUsers'].Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($c['txtFilterUsers'].Text)) { $c['txtFilterUsers'].Text="Filtrer..."; $c['txtFilterUsers'].Foreground="#FF9CA3AF" } })
$c['txtFilterUsers'].Add_TextChanged({ Update-UsersListView })
$c['cmbUserFilter'].Add_SelectionChanged({ Update-UsersListView })
$c['chkActiveOnly'].Add_Checked({ Update-UsersListView });  $c['chkActiveOnly'].Add_Unchecked({ Update-UsersListView })
$c['chkLockedOnly'].Add_Checked({ Update-UsersListView });  $c['chkLockedOnly'].Add_Unchecked({ Update-UsersListView })

# Filtres temps reel — Groupes
$c['txtFilterGroups'].Add_GotFocus({  if ($c['txtFilterGroups'].Text -eq "Filtrer groupes...") { $c['txtFilterGroups'].Text=""; $c['txtFilterGroups'].Foreground="#FF1E293B" } })
$c['txtFilterGroups'].Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($c['txtFilterGroups'].Text)) { $c['txtFilterGroups'].Text="Filtrer groupes..."; $c['txtFilterGroups'].Foreground="#FF9CA3AF" } })
$c['txtFilterGroups'].Add_TextChanged({ Update-GroupsListView })
$c['cmbGroupScope'].Add_SelectionChanged({ Update-GroupsListView })

# ══════════════════════════════════════════════════════════════════
# EVENEMENTS — ONGLET GESTION GROUPES
# ══════════════════════════════════════════════════════════════════
$c['btnSearchGroup'].Add_Click({
    $c['pbGroups'].Visibility="Visible"; $c['btnSearchGroup'].IsEnabled=$false
    $script:GroupsSearchResults.Clear(); $lvGroupsFound.Items.Clear()
    try {
        $hasName  = -not [string]::IsNullOrWhiteSpace($c['txtSearchGroupName'].Text)
        $hasDesc  = -not [string]::IsNullOrWhiteSpace($c['txtSearchGroupDesc'].Text)
        $hasScope = $c['cmbGroupScopeSearch'].SelectedItem.Content -ne "Tous les scopes"
        $hasCat   = $c['cmbGroupCategory'].SelectedItem.Content    -ne "Toutes"
        if (-not $hasName -and -not $hasDesc -and -not $hasScope -and -not $hasCat) {
            [System.Windows.MessageBox]::Show("Saisissez au moins un critere.","Critere requis","OK","Warning"); return
        }
        $found = Search-ADGroups `
            -GroupNames   $c['txtSearchGroupName'].Text `
            -Descriptions $c['txtSearchGroupDesc'].Text `
            -Scope        $c['cmbGroupScopeSearch'].SelectedItem.Content `
            -Category     $c['cmbGroupCategory'].SelectedItem.Content
        foreach ($g in $found) { $script:GroupsSearchResults.Add($g) }
        Update-GroupsFoundView
        if ($script:GroupsSearchResults.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Aucun groupe trouve.","Aucun resultat","OK","Information")
        }
    }
    finally { $c['pbGroups'].Visibility="Collapsed"; $c['btnSearchGroup'].IsEnabled=$true }
})

$c['btnLoadAllGroups2'].Add_Click({
    if ([System.Windows.MessageBox]::Show("Charger TOUS les groupes?","Confirmation","YesNo","Question") -eq "No") { return }
    $c['pbGroups'].Visibility="Visible"; $c['btnLoadAllGroups2'].IsEnabled=$false
    $script:GroupsSearchResults.Clear(); $lvGroupsFound.Items.Clear()
    try {
        $found = Search-ADGroups `
            -GroupNames   "" -Descriptions "" `
            -Scope        $c['cmbGroupScopeSearch'].SelectedItem.Content `
            -Category     $c['cmbGroupCategory'].SelectedItem.Content
        foreach ($g in $found) { $script:GroupsSearchResults.Add($g) }
        Update-GroupsFoundView
        if ($script:GroupsSearchResults.Count -gt 0) {
            [System.Windows.MessageBox]::Show("$($script:GroupsSearchResults.Count) groupe(s) charges.","Chargement termine","OK","Information")
        }
    }
    finally { $c['pbGroups'].Visibility="Collapsed"; $c['btnLoadAllGroups2'].IsEnabled=$true }
})

# FIX: cmbGroupScopeSearch — SelectionChanged manquant dans v4.5
$c['cmbGroupScopeSearch'].Add_SelectionChanged({ Update-GroupsFoundView })
$c['cmbGroupCategory'].Add_SelectionChanged({ Update-GroupsFoundView })

$lvGroupsFound.Add_SelectionChanged({
    if ($lvGroupsFound.SelectedItem) {
        $script:CurrentSelectedGroup = $lvGroupsFound.SelectedItem
        if ($c['lblSelectedGroupName']) { $c['lblSelectedGroupName'].Text = $script:CurrentSelectedGroup.Name }
        if ($c['lblGroupSelected2'])    { $c['lblGroupSelected2'].Text    = "Selectionne: $($script:CurrentSelectedGroup.Name)" }
        $script:SelectedGroupMembers = Load-GroupMembers -GroupDN $script:CurrentSelectedGroup.DN
        Update-GroupMembersView
    }
})

$c['btnSelectAllMembers'].Add_Click({ foreach($m in $script:SelectedGroupMembers){$m.IsSelected=$true};  $lvGroupMembers.Items.Refresh() })
$c['btnClearMembers'].Add_Click({     foreach($m in $script:SelectedGroupMembers){$m.IsSelected=$false}; $lvGroupMembers.Items.Refresh() })

$c['btnAddUsersToGroup'].Add_Click({
    $c['btnAddUsersToGroup'].IsEnabled=$false
    try { Add-UsersToSelectedGroup } finally { $c['btnAddUsersToGroup'].IsEnabled=$true }
})

$c['btnRemoveUsersFromGroup'].Add_Click({
    $c['btnRemoveUsersFromGroup'].IsEnabled=$false
    try { Remove-UsersFromSelectedGroup } finally { $c['btnRemoveUsersFromGroup'].IsEnabled=$true }
})

$c['btnRefreshMembers'].Add_Click({
    if ($script:CurrentSelectedGroup) {
        $script:SelectedGroupMembers = Load-GroupMembers -GroupDN $script:CurrentSelectedGroup.DN
        Update-GroupMembersView
        Write-LogGroups "Liste actualisee" "Success"
    }
})

$c['btnExportMembers'].Add_Click({
    if (-not $script:CurrentSelectedGroup) { [System.Windows.MessageBox]::Show("Aucun groupe selectionne!","Info","OK","Information"); return }
    if ($script:SelectedGroupMembers.Count -eq 0) { [System.Windows.MessageBox]::Show("Aucun membre!","Info","OK","Information"); return }
    $dlg=New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter="CSV (*.csv)|*.csv"
    $dlg.FileName="membres_$($script:CurrentSelectedGroup.Name)_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog()) {
        try {
            $script:SelectedGroupMembers |
                Select-Object Name,SamAccountName,Email,@{Name="Type";Expression={$_.Title}} |
                Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            Write-LogGroups "Export: $($dlg.FileName)" "Success"
            [System.Windows.MessageBox]::Show("$($script:SelectedGroupMembers.Count) membre(s) exportes.","Succes","OK","Information")
        } catch { Write-LogGroups "Erreur: $($_.Exception.Message)" "Error" }
    }
})

$c['btnClearLogGroups'].Add_Click({ if($txtLogGroups){$txtLogGroups.Clear()}; Write-LogGroups "Journal efface" "Info" })

$c['btnClearGroupSearch'].Add_Click({
    $c['txtSearchGroupName'].Clear(); $c['txtSearchGroupDesc'].Clear()
    $c['cmbGroupCategory'].SelectedIndex=0; $c['cmbGroupScopeSearch'].SelectedIndex=0
    $script:GroupsSearchResults.Clear(); $lvGroupsFound.Items.Clear()
    $script:CurrentSelectedGroup=$null; $script:SelectedGroupMembers.Clear(); $lvGroupMembers.Items.Clear()
    if ($c['lblSelectedGroupName']) { $c['lblSelectedGroupName'].Text="Aucun groupe selectionne" }
    if ($c['lblGroupSelected2'])    { $c['lblGroupSelected2'].Text="Selectionne: Aucun" }
    if ($c['lblMemberCount'])       { $c['lblMemberCount'].Text="0 membre(s)" }
    if ($c['lblGroupResults'])      { $c['lblGroupResults'].Text="Resultats: 0" }
    Write-LogGroups "Recherche reinitialise" "Info"
})

# Filtres temps reel — Onglet Groupes
$c['txtFilterGroupList'].Add_GotFocus({  if ($c['txtFilterGroupList'].Text -eq "Filtrer la liste...") { $c['txtFilterGroupList'].Text=""; $c['txtFilterGroupList'].Foreground="#FF1E293B" } })
$c['txtFilterGroupList'].Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($c['txtFilterGroupList'].Text)) { $c['txtFilterGroupList'].Text="Filtrer la liste..."; $c['txtFilterGroupList'].Foreground="#FF9CA3AF" } })
$c['txtFilterGroupList'].Add_TextChanged({ Update-GroupsFoundView })

$c['txtFilterMembers'].Add_GotFocus({  if ($c['txtFilterMembers'].Text -eq "Filtrer membres...") { $c['txtFilterMembers'].Text=""; $c['txtFilterMembers'].Foreground="#FF1E293B" } })
$c['txtFilterMembers'].Add_LostFocus({ if ([string]::IsNullOrWhiteSpace($c['txtFilterMembers'].Text)) { $c['txtFilterMembers'].Text="Filtrer membres..."; $c['txtFilterMembers'].Foreground="#FF9CA3AF" } })
$c['txtFilterMembers'].Add_TextChanged({ Update-GroupMembersView })

# ══════════════════════════════════════════════════════════════════
# TIMER STATISTIQUES (350ms)
# ══════════════════════════════════════════════════════════════════
$script:timer = New-Object System.Windows.Threading.DispatcherTimer
$script:timer.Interval = [TimeSpan]::FromMilliseconds(350)
$script:timer.Add_Tick({
    if ($script:AllUsers.Count -gt 0 -or $script:AllGroups.Count -gt 0) { Update-Statistics }
})
$script:timer.Start()

# ══════════════════════════════════════════════════════════════════
# INIT DOMAINE
# ══════════════════════════════════════════════════════════════════
try {
    $domain = (Get-ADDomain -ErrorAction Stop).DNSRoot.ToUpper()
    if ($c['lblDomain']) { $c['lblDomain'].Text = $domain }
    $window.Dispatcher.InvokeAsync({
        try {
            $uc = (Get-ADUser  -Filter * -ResultSetSize 2000 -ErrorAction SilentlyContinue).Count
            $gc = (Get-ADGroup -Filter * -ResultSetSize 2000 -ErrorAction SilentlyContinue).Count
            $lc = (Search-ADAccount -LockedOut -UsersOnly -ErrorAction SilentlyContinue).Count
            if ($c['lblTotalStat'])  { $c['lblTotalStat'].Text  = "$uc users | $gc groupes" }
            if ($c['lblLockedStat']) { $c['lblLockedStat'].Text = $lc }
        }
        catch { if ($c['lblTotalStat']) { $c['lblTotalStat'].Text = "N/A" } }
    }, [System.Windows.Threading.DispatcherPriority]::Background)
}
catch {
    if ($c['lblDomain'])   { $c['lblDomain'].Text   = "Erreur domaine" }
    if ($c['lblTotalStat']){ $c['lblTotalStat'].Text = "N/A" }
}

# ══════════════════════════════════════════════════════════════════
# LOG DEMARRAGE
# ══════════════════════════════════════════════════════════════════
Write-Log "=== AD POWER MANAGER v4.5.1 ===" "Success"
Write-Log "Corrections: InputBox->WPF | btnResetPassword | btnFindLockedAccounts | btnCopyPermissions | btnManageUserRights | cmbGroupScopeSearch" "Info"
Write-Log "Optimisations: HashSet O(1) | Generic List | filtres chkLockedOnly fixes | Search-ADGroups cas edge corrige" "Info"
Write-Log "Pret." "Success"

Write-LogGroups "=== GESTION GROUPES INITIALISEE ===" "Success"
Write-LogGroups "Pret." "Success"

# ══════════════════════════════════════════════════════════════════
# AFFICHAGE — FIX: timer.Stop() garanti apres fermeture
# ══════════════════════════════════════════════════════════════════
try {
    $window.ShowDialog() | Out-Null
}
finally {
    $script:timer.Stop()
}
