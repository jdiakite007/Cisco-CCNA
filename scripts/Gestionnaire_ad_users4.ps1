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
    3.5 - Enhanced Enterprise Edition
#>

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms
Import-Module ActiveDirectory

# Classe UserItem - AVEC VERIFICATION
if (-not ([System.Management.Automation.PSTypeName]'UserItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;

public class UserItem : INotifyPropertyChanged
{
    private bool isSelected;
    
    public string Name { get; set; }
    public string SamAccountName { get; set; }
    public string Email { get; set; }
    public string Department { get; set; }
    public string Title { get; set; }
    public string DN { get; set; }
    public bool Enabled { get; set; }
    public bool LockedOut { get; set; }
    
    public bool IsSelected
    {
        get { return isSelected; }
        set
        {
            if (isSelected != value)
            {
                isSelected = value;
                OnPropertyChanged("IsSelected");
            }
        }
    }
    
    public event PropertyChangedEventHandler PropertyChanged;
    
    protected void OnPropertyChanged(string propertyName)
    {
        if (PropertyChanged != null)
        {
            PropertyChanged(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
"@ -ReferencedAssemblies "System", "System.ComponentModel.Primitives" -ErrorAction SilentlyContinue
}




# Classe GroupItem - AVEC VERIFICATION
if (-not ([System.Management.Automation.PSTypeName]'GroupItem').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;

public class GroupItem : INotifyPropertyChanged
{
    private bool isSelected;
    
    public string Name { get; set; }
    public string DN { get; set; }
    public string Scope { get; set; }
    public string Category { get; set; }
    public int MemberCount { get; set; }
    public string ScopeColor { get; set; }
    public string Description { get; set; }
    
    public bool IsSelected
    {
        get { return isSelected; }
        set
        {
            if (isSelected != value)
            {
                isSelected = value;
                OnPropertyChanged("IsSelected");
            }
        }
    }
    
    public event PropertyChangedEventHandler PropertyChanged;
    
    protected void OnPropertyChanged(string propertyName)
    {
        if (PropertyChanged != null)
        {
            PropertyChanged(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
"@ -ReferencedAssemblies "System", "System.ComponentModel.Primitives" -ErrorAction SilentlyContinue
}


[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="AD Power Manager - Enhanced Enterprise Edition" 
        Height="950" Width="1900" 
        WindowStartupLocation="CenterScreen"
        Background="#FFF8FAFC">
  
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="12,8"/>
      <Setter Property="Margin" Value="5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="FontSize" Value="13"/>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8"/>
      <Setter Property="Margin" Value="5"/>
      <Setter Property="BorderBrush" Value="#FFD1D5DB"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontSize" Value="13"/>
    </Style>
    <Style TargetType="GroupBox">
      <Setter Property="Foreground" Value="#FF1F2937"/>
      <Setter Property="BorderBrush" Value="#FFE5E7EB"/>
      <Setter Property="BorderThickness" Value="2"/>
      <Setter Property="Padding" Value="12"/>
      <Setter Property="Margin" Value="5"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="Background" Value="White"/>
    </Style>
  </Window.Resources>

  <Grid Margin="10">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <!-- Header -->
    <Border Grid.Row="0" Background="White" CornerRadius="10" Padding="20" Margin="0,0,0,10">
      <Grid>
        <StackPanel Orientation="Horizontal">
          <TextBlock Text="AD Power Manager" FontSize="28" FontWeight="Bold" Foreground="#FF1E40AF"/>
          <TextBlock Text="Enhanced Edition v3.5" FontSize="14" Foreground="#FF6B7280" Margin="15,10,0,0"/>
        </StackPanel>
        <StackPanel HorizontalAlignment="Right">
          <TextBlock Text="Domaine" FontSize="10" Foreground="#FF6B7280"/>
          <TextBlock x:Name="lblDomain" Text="CONTOSO.COM" FontSize="14" FontWeight="Bold" Foreground="#FF1E40AF"/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- Statistiques -->
    <Border Grid.Row="1" Background="White" CornerRadius="10" Padding="15" Margin="0,0,0,10">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        
        <Border Grid.Column="0" Background="#FFDBEAFE" CornerRadius="8" Padding="15" Margin="5">
          <StackPanel>
            <TextBlock Text="Utilisateurs Selectionnes" FontSize="11" Foreground="#FF1E40AF"/>
            <TextBlock x:Name="lblUsersStat" Text="0" FontSize="24" FontWeight="Bold" Foreground="#FF1E40AF"/>
          </StackPanel>
        </Border>
        
        <Border Grid.Column="1" Background="#FFDCFCE7" CornerRadius="8" Padding="15" Margin="5">
          <StackPanel>
            <TextBlock Text="Groupes Selectionnes" FontSize="11" Foreground="#FF166534"/>
            <TextBlock x:Name="lblGroupsStat" Text="0" FontSize="24" FontWeight="Bold" Foreground="#FF166534"/>
          </StackPanel>
        </Border>
        
        <Border Grid.Column="2" Background="#FFFEF3C7" CornerRadius="8" Padding="15" Margin="5">
          <StackPanel>
            <TextBlock Text="Operations a Executer" FontSize="11" Foreground="#FF854D0E"/>
            <TextBlock x:Name="lblOperationsStat" Text="0" FontSize="24" FontWeight="Bold" Foreground="#FF854D0E"/>
          </StackPanel>
        </Border>
        
        <Border Grid.Column="3" Background="#FFFECACA" CornerRadius="8" Padding="15" Margin="5">
          <StackPanel>
            <TextBlock Text="Comptes Verrouilles" FontSize="11" Foreground="#FF991B1B"/>
            <TextBlock x:Name="lblLockedStat" Text="0" FontSize="24" FontWeight="Bold" Foreground="#FF991B1B"/>
          </StackPanel>
        </Border>
        
        <Border Grid.Column="4" Background="#FFE0E7FF" CornerRadius="8" Padding="15" Margin="5">
          <StackPanel>
            <TextBlock Text="Total AD" FontSize="11" Foreground="#FF1E40AF"/>
            <TextBlock x:Name="lblTotalStat" Text="Chargement..." FontSize="20" FontWeight="Bold" Foreground="#FF1E40AF"/>
          </StackPanel>
        </Border>
      </Grid>
    </Border>

    <!-- Contenu Principal -->
    <Grid Grid.Row="2">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="380"/>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="400"/>
      </Grid.ColumnDefinitions>

      <!-- Panel Recherche Utilisateurs -->
      <GroupBox Grid.Column="0" Header="Recherche Utilisateurs">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
          </Grid.RowDefinitions>

          <StackPanel Grid.Row="0">
            <TextBlock Text="Criteres (separes par ;)" FontSize="11" Foreground="#FF6B7280" Margin="5,5,5,10"/>
            
            <TextBlock Text="Noms/Prenoms:" FontWeight="SemiBold" Margin="5,5,5,2"/>
            <TextBox x:Name="txtSearchNames" Height="50" TextWrapping="Wrap" AcceptsReturn="True"/>
            
            <TextBlock Text="Emails:" FontWeight="SemiBold" Margin="5,8,5,2"/>
            <TextBox x:Name="txtSearchEmails" Height="50" TextWrapping="Wrap" AcceptsReturn="True"/>
            
            <TextBlock Text="Departements:" FontWeight="SemiBold" Margin="5,8,5,2"/>
            <TextBox x:Name="txtSearchDepts" Height="50" TextWrapping="Wrap" AcceptsReturn="True"/>
            
            <TextBlock Text="Logins:" FontWeight="SemiBold" Margin="5,8,5,2"/>
            <TextBox x:Name="txtSearchLogins" Height="50" TextWrapping="Wrap" AcceptsReturn="True"/>
            
            <StackPanel Orientation="Horizontal" Margin="0,15,0,0">
              <Button x:Name="btnSearchUsers" Content="Rechercher" Background="#FF2563EB" Foreground="White" Height="38" Width="170"/>
              <Button x:Name="btnLoadAllUsers" Content="Charger Tous" Background="#FF7C3AED" Foreground="White" Height="38" Width="170"/>
            </StackPanel>
            
            <CheckBox x:Name="chkActiveOnly" Content="Comptes actifs uniquement" Margin="5,10,5,5" IsChecked="True"/>
            <CheckBox x:Name="chkLockedOnly" Content="Comptes verrouilles uniquement" Margin="5,5,5,5"/>
            
            <ProgressBar x:Name="pbUsers" Height="4" Margin="5,10,5,5" Visibility="Collapsed" Foreground="#FF2563EB"/>
          </StackPanel>

          <Border Grid.Row="1" Background="#FFF9FAFB" CornerRadius="8" Padding="10" Margin="5,10,5,5">
            <StackPanel>
              <TextBlock x:Name="lblUserResults" Text="Resultats: 0" FontWeight="Bold" Foreground="#FF1E40AF" FontSize="12"/>
              <TextBlock x:Name="lblUserSelected" Text="Selectionnes: 0" Foreground="#FF16A34A" FontSize="11" Margin="0,5,0,0"/>
            </StackPanel>
          </Border>

          <StackPanel Grid.Row="2" Margin="0,5,0,0">
            <Button x:Name="btnSelectAllUsers" Content="Selectionner Tous" Background="#FF6366F1" Foreground="White" Height="32"/>
            <Button x:Name="btnClearUsers" Content="Deselectionner Tous" Background="#FF8B5CF6" Foreground="White" Height="32"/>
            <Button x:Name="btnExportUsers" Content="Exporter Selection" Background="#FF10B981" Foreground="White" Height="32"/>
          </StackPanel>
        </Grid>
      </GroupBox>

      <!-- Panel Liste Utilisateurs -->
      <GroupBox Grid.Column="1" Header="Utilisateurs Trouves" Margin="5,0">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <Grid Grid.Row="0" Margin="5">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="120"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="txtFilterUsers" Grid.Column="0" Height="30" Text="Filtrer..." Foreground="#FF9CA3AF"/>
            <ComboBox x:Name="cmbUserFilter" Grid.Column="1" Height="30" SelectedIndex="0" Margin="5,0,0,0">
              <ComboBoxItem Content="Tous"/>
              <ComboBoxItem Content="Actifs"/>
              <ComboBoxItem Content="Desactives"/>
              <ComboBoxItem Content="Verrouilles"/>
            </ComboBox>
          </Grid>

          <ListView x:Name="lvUsers" Grid.Row="1" Margin="5"
                    Background="White" BorderBrush="#FFD1D5DB" BorderThickness="1">
            <ListView.View>
              <GridView>
                <GridViewColumn Header="S" Width="30">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Nom Complet" Width="180">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <TextBlock Text="{Binding Name}" FontWeight="Medium" Foreground="#FF1F2937"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Login" DisplayMemberBinding="{Binding SamAccountName}" Width="110"/>
                <GridViewColumn Header="Email" DisplayMemberBinding="{Binding Email}" Width="180"/>
                <GridViewColumn Header="Departement" DisplayMemberBinding="{Binding Department}" Width="120"/>
                <GridViewColumn Header="Titre" DisplayMemberBinding="{Binding Title}" Width="130"/>
                <GridViewColumn Header="Etat" Width="50">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <TextBlock Text="{Binding Enabled}" FontSize="9" FontWeight="Bold" HorizontalAlignment="Center"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Lock" Width="40">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <TextBlock Text="{Binding LockedOut}" FontSize="9" FontWeight="Bold" HorizontalAlignment="Center" Foreground="#FFDC2626"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
              </GridView>
            </ListView.View>
          </ListView>
        </Grid>
      </GroupBox>

      <!-- Panel Liste Groupes -->
      <GroupBox Grid.Column="2" Header="Groupes Disponibles" Margin="5,0">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="5">
            <Button x:Name="btnLoadGroups" Content="Charger Groupes" Background="#FF7C3AED" Foreground="White" Height="35" Width="180"/>
            <TextBlock x:Name="lblGroupCount" Text="0 groupes" VerticalAlignment="Center" Margin="15,0,0,0" FontWeight="Bold" Foreground="#FF1E40AF"/>
          </StackPanel>

          <Grid Grid.Row="1" Margin="5,5,5,10">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="110"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="txtFilterGroups" Grid.Column="0" Height="30" Text="Filtrer groupes..." Foreground="#FF9CA3AF"/>
            <ComboBox x:Name="cmbGroupScope" Grid.Column="1" Height="30" SelectedIndex="0" Margin="5,0,0,0">
              <ComboBoxItem Content="Tous"/>
              <ComboBoxItem Content="Global"/>
              <ComboBoxItem Content="Universal"/>
              <ComboBoxItem Content="DomainLocal"/>
            </ComboBox>
          </Grid>

          <ListView x:Name="lvGroups" Grid.Row="2" Margin="5"
                    Background="White" BorderBrush="#FFD1D5DB" BorderThickness="1">
            <ListView.View>
              <GridView>
                <GridViewColumn Header="S" Width="30">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay}" HorizontalAlignment="Center"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Nom Groupe" Width="220">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <TextBlock Text="{Binding Name}" FontWeight="Medium" Foreground="#FF1F2937"/>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Scope" Width="85">
                  <GridViewColumn.CellTemplate>
                    <DataTemplate>
                      <Border Background="{Binding ScopeColor}" CornerRadius="3" Padding="5,2">
                        <TextBlock Text="{Binding Scope}" Foreground="White" FontSize="9" FontWeight="Bold" HorizontalAlignment="Center"/>
                      </Border>
                    </DataTemplate>
                  </GridViewColumn.CellTemplate>
                </GridViewColumn>
                <GridViewColumn Header="Type" DisplayMemberBinding="{Binding Category}" Width="80"/>
                <GridViewColumn Header="Membres" DisplayMemberBinding="{Binding MemberCount}" Width="60"/>
              </GridView>
            </ListView.View>
          </ListView>
        </Grid>
      </GroupBox>

      <!-- Panel Actions et Log -->
      <GroupBox Grid.Column="3" Header="Actions et Journal">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>

          <ScrollViewer Grid.Row="0" VerticalScrollBarVisibility="Auto" Height="400">
            <StackPanel>
              <TextBlock Text="Operations Groupes" FontWeight="Bold" Margin="5,5,5,10" Foreground="#FF1E40AF"/>
              
              <Button x:Name="btnSelectAllGroups" Content="Selectionner Tous" Background="#FF6366F1" Foreground="White" Height="32"/>
              <Button x:Name="btnClearGroups" Content="Deselectionner Tous" Background="#FF8B5CF6" Foreground="White" Height="32"/>
              
              <Separator Margin="5,15,5,15" Background="#FFE5E7EB"/>
              
              <TextBlock Text="Executer Operations" FontWeight="Bold" Margin="5,5,5,10" Foreground="#FF1E40AF"/>
              
              <Button x:Name="btnAssign" Content="ATTRIBUER Groupes" Background="#FF16A34A" Foreground="White" Height="45" FontSize="14"/>
              <Button x:Name="btnRemove" Content="RETIRER Groupes" Background="#FFDC2626" Foreground="White" Height="45" FontSize="14"/>
              
              <Separator Margin="5,15,5,15" Background="#FFE5E7EB"/>
              
              <TextBlock Text="Gestion Comptes" FontWeight="Bold" Margin="5,5,5,10" Foreground="#FF1E40AF"/>
              
              <Button x:Name="btnUnlockAccounts" Content="Deverrouiller Comptes" Background="#FFEA580C" Foreground="White" Height="38"/>
              <Button x:Name="btnResetPassword" Content="Reinitialiser MDP" Background="#FFDB2777" Foreground="White" Height="38"/>
              <Button x:Name="btnEnableAccounts" Content="Activer Comptes" Background="#FF059669" Foreground="White" Height="35"/>
              <Button x:Name="btnDisableAccounts" Content="Desactiver Comptes" Background="#FFDC2626" Foreground="White" Height="35"/>
              
              <Separator Margin="5,15,5,15" Background="#FFE5E7EB"/>
              
              <TextBlock Text="Utilitaires Avances" FontWeight="Bold" Margin="5,5,5,10" Foreground="#FF1E40AF"/>
              
              <Button x:Name="btnAuditUser" Content="Audit Utilisateur Complet" Background="#FF0891B2" Foreground="White" Height="38"/>
              <Button x:Name="btnCopyPermissions" Content="Copier Permissions" Background="#FF7C3AED" Foreground="White" Height="38"/>
              <Button x:Name="btnFindLockedAccounts" Content="Trouver Comptes Verrouilles" Background="#FFEF4444" Foreground="White" Height="35"/>
              
              <Separator Margin="5,15,5,15" Background="#FFE5E7EB"/>
              
              <TextBlock Text="Exports" FontWeight="Bold" Margin="5,5,5,10" Foreground="#FF1E40AF"/>
              
              <Button x:Name="btnExportReport" Content="Export Rapport Complet" Background="#FF10B981" Foreground="White" Height="35"/>
              <Button x:Name="btnClearLog" Content="Effacer Journal" Background="#FF94A3B8" Foreground="White" Height="32"/>
            </StackPanel>
          </ScrollViewer>

          <TextBox x:Name="txtLog" Grid.Row="1" IsReadOnly="True" Margin="5,10,5,5"
                   TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" AcceptsReturn="True"
                   Background="#FFF9FAFB" Foreground="#FF1F2937" FontFamily="Consolas" FontSize="10"
                   BorderBrush="#FFD1D5DB" BorderThickness="1"/>
        </Grid>
      </GroupBox>
    </Grid>

    <!-- Barre Statut -->
    <Border Grid.Row="3" Background="White" CornerRadius="10" Padding="12" Margin="0,10,0,0">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        
        <TextBlock Grid.Column="0" x:Name="lblStatus" Text="Pret" FontWeight="SemiBold" Foreground="#FF1E40AF"/>
        <ProgressBar Grid.Column="1" x:Name="pbMain" Height="18" Margin="15,0" Visibility="Collapsed" Foreground="#FF2563EB"/>
        <TextBlock Grid.Column="2" x:Name="lblProgress" Text="" FontSize="11" Foreground="#FF6B7280"/>
      </Grid>
    </Border>
  </Grid>
</Window>
"@

# Chargement XAML
$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)

# Recuperation controles
$txtSearchNames = $window.FindName("txtSearchNames")
$txtSearchEmails = $window.FindName("txtSearchEmails")
$txtSearchDepts = $window.FindName("txtSearchDepts")
$txtSearchLogins = $window.FindName("txtSearchLogins")
$btnSearchUsers = $window.FindName("btnSearchUsers")
$btnLoadAllUsers = $window.FindName("btnLoadAllUsers")
$chkActiveOnly = $window.FindName("chkActiveOnly")
$chkLockedOnly = $window.FindName("chkLockedOnly")
$pbUsers = $window.FindName("pbUsers")
$lblUserResults = $window.FindName("lblUserResults")
$lblUserSelected = $window.FindName("lblUserSelected")
$btnSelectAllUsers = $window.FindName("btnSelectAllUsers")
$btnClearUsers = $window.FindName("btnClearUsers")
$btnExportUsers = $window.FindName("btnExportUsers")
$txtFilterUsers = $window.FindName("txtFilterUsers")
$cmbUserFilter = $window.FindName("cmbUserFilter")
$lvUsers = $window.FindName("lvUsers")
$btnLoadGroups = $window.FindName("btnLoadGroups")
$lblGroupCount = $window.FindName("lblGroupCount")
$txtFilterGroups = $window.FindName("txtFilterGroups")
$cmbGroupScope = $window.FindName("cmbGroupScope")
$lvGroups = $window.FindName("lvGroups")
$btnSelectAllGroups = $window.FindName("btnSelectAllGroups")
$btnClearGroups = $window.FindName("btnClearGroups")
$btnAssign = $window.FindName("btnAssign")
$btnRemove = $window.FindName("btnRemove")
$btnUnlockAccounts = $window.FindName("btnUnlockAccounts")
$btnResetPassword = $window.FindName("btnResetPassword")
$btnEnableAccounts = $window.FindName("btnEnableAccounts")
$btnDisableAccounts = $window.FindName("btnDisableAccounts")
$btnAuditUser = $window.FindName("btnAuditUser")
$btnCopyPermissions = $window.FindName("btnCopyPermissions")
$btnFindLockedAccounts = $window.FindName("btnFindLockedAccounts")
$btnExportReport = $window.FindName("btnExportReport")
$btnClearLog = $window.FindName("btnClearLog")
$txtLog = $window.FindName("txtLog")
$lblDomain = $window.FindName("lblDomain")
$lblUsersStat = $window.FindName("lblUsersStat")
$lblGroupsStat = $window.FindName("lblGroupsStat")
$lblOperationsStat = $window.FindName("lblOperationsStat")
$lblLockedStat = $window.FindName("lblLockedStat")
$lblTotalStat = $window.FindName("lblTotalStat")
$lblStatus = $window.FindName("lblStatus")
$pbMain = $window.FindName("pbMain")
$lblProgress = $window.FindName("lblProgress")

try {
    $domain = (Get-ADDomain).DNSRoot.ToUpper()
    $lblDomain.Text = $domain
    
    # Chargement stats en arriere-plan
    $window.Dispatcher.InvokeAsync({
        try {
            $userCount = (Get-ADUser -Filter * -ResultSetSize 1000).Count
            $groupCount = (Get-ADGroup -Filter * -ResultSetSize 1000).Count
            $lockedCount = (Search-ADAccount -LockedOut -UsersOnly).Count
            $lblTotalStat.Text = "$userCount users | $groupCount groupes"
            $lblLockedStat.Text = $lockedCount
        }
        catch {
            $lblTotalStat.Text = "Erreur stats"
            $lblLockedStat.Text = "?"
        }
    }, [System.Windows.Threading.DispatcherPriority]::Background)
}
catch {
    $lblDomain.Text = "Erreur domaine"
    $lblTotalStat.Text = "N/A"
}

$script:AllUsers = @()
$script:AllGroups = @()

function Write-Log {
    param([string]$Message, [string]$Type = "Info")
    $timestamp = Get-Date -Format "HH:mm:ss"
    $prefix = switch ($Type) {
        "Success" { "[OK]" }
        "Error"   { "[ERR]" }
        "Warning" { "[WARN]" }
        default   { "[INFO]" }
    }
    $logEntry = "[$timestamp] $prefix $Message`r`n"
    $txtLog.AppendText($logEntry)
    $txtLog.ScrollToEnd()
}

function Set-Status {
    param([string]$Message, [bool]$Busy = $false)
    $lblStatus.Text = $Message
    if ($Busy) {
        $pbMain.Visibility = "Visible"
        $pbMain.IsIndeterminate = $true
    }
    else {
        $pbMain.Visibility = "Collapsed"
        $pbMain.IsIndeterminate = $false
    }
}

function Get-ScopeColor {
    param([string]$Scope)
    switch ($Scope) {
        "Global"      { return "#FF3B82F6" }
        "Universal"   { return "#FFA855F7" }
        "DomainLocal" { return "#FF10B981" }
        default       { return "#FF6B7280" }
    }
}

function Search-MultiCriteriaUsers {
    param(
        [string]$Names,
        [string]$Emails,
        [string]$Departments,
        [string]$Logins,
        [bool]$ActiveOnly,
        [bool]$LockedOnly
    )
    
    $users = @()
    $foundDNs = @{}
    
    try {
        Write-Log "Recherche multi-criteres..." "Info"
        
        $nameList = if (![string]::IsNullOrWhiteSpace($Names)) { 
            $Names -split ";" | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        } else { @() }
        
        $emailList = if (![string]::IsNullOrWhiteSpace($Emails)) { 
            $Emails -split ";" | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        } else { @() }
        
        $deptList = if (![string]::IsNullOrWhiteSpace($Departments)) { 
            $Departments -split ";" | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        } else { @() }
        
        $loginList = if (![string]::IsNullOrWhiteSpace($Logins)) { 
            $Logins -split ";" | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        } else { @() }
        
        $allADUsers = @()
        
        foreach ($n in $nameList) {
            $filter = "Name -like '*$n*'"
            if ($ActiveOnly) { $filter += " -and Enabled -eq `$true" }
            $adUsers = Get-ADUser -Filter $filter -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut -ErrorAction SilentlyContinue
            foreach ($u in $adUsers) {
                if (-not $foundDNs.ContainsKey($u.DistinguishedName)) {
                    $allADUsers += $u
                    $foundDNs[$u.DistinguishedName] = $true
                }
            }
        }
        
        foreach ($e in $emailList) {
            $filter = "mail -like '*$e*'"
            if ($ActiveOnly) { $filter += " -and Enabled -eq `$true" }
            $adUsers = Get-ADUser -Filter $filter -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut -ErrorAction SilentlyContinue
            foreach ($u in $adUsers) {
                if (-not $foundDNs.ContainsKey($u.DistinguishedName)) {
                    $allADUsers += $u
                    $foundDNs[$u.DistinguishedName] = $true
                }
            }
        }
        
        foreach ($d in $deptList) {
            $filter = "Department -like '*$d*'"
            if ($ActiveOnly) { $filter += " -and Enabled -eq `$true" }
            $adUsers = Get-ADUser -Filter $filter -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut -ErrorAction SilentlyContinue
            foreach ($u in $adUsers) {
                if (-not $foundDNs.ContainsKey($u.DistinguishedName)) {
                    $allADUsers += $u
                    $foundDNs[$u.DistinguishedName] = $true
                }
            }
        }
        
        foreach ($l in $loginList) {
            $filter = "SamAccountName -like '*$l*'"
            if ($ActiveOnly) { $filter += " -and Enabled -eq `$true" }
            $adUsers = Get-ADUser -Filter $filter -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut -ErrorAction SilentlyContinue
            foreach ($u in $adUsers) {
                if (-not $foundDNs.ContainsKey($u.DistinguishedName)) {
                    $allADUsers += $u
                    $foundDNs[$u.DistinguishedName] = $true
                }
            }
        }
        
        # Filtrer les verrouilles si demande
        if ($LockedOnly) {
            $allADUsers = $allADUsers | Where-Object { $_.LockedOut -eq $true }
        }
        
        foreach ($adUser in $allADUsers) {
            $userItem = New-Object UserItem
            $userItem.Name = $adUser.Name
            $userItem.SamAccountName = $adUser.SamAccountName
            $userItem.Email = if ($adUser.mail) { $adUser.mail } else { "-" }
            $userItem.Department = if ($adUser.Department) { $adUser.Department } else { "-" }
            $userItem.Title = if ($adUser.Title) { $adUser.Title } else { "-" }
            $userItem.DN = $adUser.DistinguishedName
            $userItem.Enabled = $adUser.Enabled
            $userItem.LockedOut = $adUser.LockedOut
            $userItem.IsSelected = $false
            
            $users += $userItem
        }
        
        Write-Log "Trouves: $($users.Count) utilisateurs" "Success"
        return $users | Sort-Object Name
    }
    catch {
        Write-Log "Erreur: $($_.Exception.Message)" "Error"
        return @()
    }
}

function Load-AllUsers {
    param([bool]$ActiveOnly, [bool]$LockedOnly)
    
    $users = @()
    try {
        Write-Log "Chargement de tous les utilisateurs..." "Info"
        
        $filter = if ($ActiveOnly) { "Enabled -eq `$true" } else { "*" }
        $adUsers = Get-ADUser -Filter $filter -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut -ErrorAction Stop
        
        # Filtrer les verrouilles si demande
        if ($LockedOnly) {
            $adUsers = $adUsers | Where-Object { $_.LockedOut -eq $true }
        }
        
        $count = 0
        foreach ($adUser in $adUsers) {
            $count++
            if ($count % 100 -eq 0) {
                $lblProgress.Text = "$count / $($adUsers.Count)"
            }
            
            $userItem = New-Object UserItem
            $userItem.Name = $adUser.Name
            $userItem.SamAccountName = $adUser.SamAccountName
            $userItem.Email = if ($adUser.mail) { $adUser.mail } else { "-" }
            $userItem.Department = if ($adUser.Department) { $adUser.Department } else { "-" }
            $userItem.Title = if ($adUser.Title) { $adUser.Title } else { "-" }
            $userItem.DN = $adUser.DistinguishedName
            $userItem.Enabled = $adUser.Enabled
            $userItem.LockedOut = $adUser.LockedOut
            $userItem.IsSelected = $false
            
            $users += $userItem
        }
        
        Write-Log "Charges: $($users.Count) utilisateurs" "Success"
        return $users | Sort-Object Name
    }
    catch {
        Write-Log "Erreur: $($_.Exception.Message)" "Error"
        return @()
    }
}

function Load-AllGroups {
    $groups = @()
    try {
        Write-Log "Chargement des groupes..." "Info"
        
        $adGroups = Get-ADGroup -Filter * -Properties GroupScope, GroupCategory, Members, Description -ErrorAction Stop
        
        foreach ($adGroup in $adGroups) {
            $groupItem = New-Object GroupItem
            $groupItem.Name = $adGroup.Name
            $groupItem.DN = $adGroup.DistinguishedName
            $groupItem.Scope = $adGroup.GroupScope
            $groupItem.Category = $adGroup.GroupCategory
            $groupItem.MemberCount = if ($adGroup.Members) { $adGroup.Members.Count } else { 0 }
            $groupItem.ScopeColor = Get-ScopeColor -Scope $adGroup.GroupScope
            $groupItem.Description = if ($adGroup.Description) { $adGroup.Description } else { "" }
            $groupItem.IsSelected = $false
            
            $groups += $groupItem
        }
        
        Write-Log "Charges: $($groups.Count) groupes" "Success"
        return $groups | Sort-Object Name
    }
    catch {
        Write-Log "Erreur: $($_.Exception.Message)" "Error"
        return @()
    }
}

function Update-UsersListView {
    $lvUsers.Items.Clear()
    
    $filterText = $txtFilterUsers.Text.ToLower()
    if ($filterText -eq "filtrer...") { $filterText = "" }
    
    $statusFilter = $cmbUserFilter.SelectedItem.Content
    
    $filteredUsers = $script:AllUsers
    
    if ($statusFilter -eq "Actifs") {
        $filteredUsers = $filteredUsers | Where-Object { $_.Enabled -eq $true }
    }
    elseif ($statusFilter -eq "Desactives") {
        $filteredUsers = $filteredUsers | Where-Object { $_.Enabled -eq $false }
    }
    elseif ($statusFilter -eq "Verrouilles") {
        $filteredUsers = $filteredUsers | Where-Object { $_.LockedOut -eq $true }
    }
    
    if (![string]::IsNullOrWhiteSpace($filterText)) {
        $filteredUsers = $filteredUsers | Where-Object { 
            $_.Name.ToLower().Contains($filterText) -or 
            $_.SamAccountName.ToLower().Contains($filterText) -or
            $_.Email.ToLower().Contains($filterText) -or
            $_.Department.ToLower().Contains($filterText)
        }
    }
    
    foreach ($user in $filteredUsers) {
        $lvUsers.Items.Add($user)
    }
    
    $lblUserResults.Text = "Resultats: $($lvUsers.Items.Count)"
    Update-Statistics
}

function Update-GroupsListView {
    $lvGroups.Items.Clear()
    
    $filterText = $txtFilterGroups.Text.ToLower()
    if ($filterText -eq "filtrer groupes...") { $filterText = "" }
    
    $scopeFilter = $cmbGroupScope.SelectedItem.Content
    
    $filteredGroups = $script:AllGroups
    
    if ($scopeFilter -ne "Tous") {
        $filteredGroups = $filteredGroups | Where-Object { $_.Scope -eq $scopeFilter }
    }
    
    if (![string]::IsNullOrWhiteSpace($filterText)) {
        $filteredGroups = $filteredGroups | Where-Object { 
            $_.Name.ToLower().Contains($filterText)
        }
    }
    
    foreach ($group in $filteredGroups) {
        $lvGroups.Items.Add($group)
    }
    
    $lblGroupCount.Text = "$($lvGroups.Items.Count) groupes"
    Update-Statistics
}

function Update-Statistics {
    $selectedUsers = ($script:AllUsers | Where-Object { $_.IsSelected -eq $true }).Count
    $selectedGroups = ($script:AllGroups | Where-Object { $_.IsSelected -eq $true }).Count
    $lockedUsers = ($script:AllUsers | Where-Object { $_.LockedOut -eq $true }).Count
    
    $lblUsersStat.Text = $selectedUsers
    $lblGroupsStat.Text = $selectedGroups
    $lblOperationsStat.Text = $selectedUsers * $selectedGroups
    $lblLockedStat.Text = $lockedUsers
    
    $lblUserSelected.Text = "Selectionnes: $selectedUsers"
}

function Execute-MassAssignment {
    param([object[]]$Users, [object[]]$Groups)
    
    Write-Log "=== DEBUT ATTRIBUTION MASSIVE ===" "Info"
    Write-Log "$($Users.Count) utilisateurs x $($Groups.Count) groupes = $($Users.Count * $Groups.Count) operations" "Info"
    
    $successCount = 0
    $errorCount = 0
    $skipCount = 0
    
    $totalOps = $Users.Count * $Groups.Count
    $currentOp = 0
    
    foreach ($user in $Users) {
        foreach ($group in $Groups) {
            $currentOp++
            $lblProgress.Text = "$currentOp / $totalOps"
            
            try {
                Add-ADGroupMember -Identity $group.DN -Members $user.DN -ErrorAction Stop
                $successCount++
            }
            catch {
                if ($_.Exception.Message -like "*already a member*" -or $_.Exception.Message -like "*deja membre*") {
                    $skipCount++
                }
                else {
                    $errorCount++
                    Write-Log "ERR: $($user.Name) -> $($group.Name)" "Error"
                }
            }
        }
    }
    
    Write-Log "=== FIN ATTRIBUTION ===" "Success"
    Write-Log "Ajoutes: $successCount | Deja membres: $skipCount | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        Skip = $skipCount
        Errors = $errorCount
    }
}

function Execute-MassRemoval {
    param([object[]]$Users, [object[]]$Groups)
    
    Write-Log "=== DEBUT RETRAIT MASSIF ===" "Info"
    Write-Log "$($Users.Count) utilisateurs x $($Groups.Count) groupes = $($Users.Count * $Groups.Count) operations" "Info"
    
    $successCount = 0
    $errorCount = 0
    $skipCount = 0
    
    $totalOps = $Users.Count * $Groups.Count
    $currentOp = 0
    
    foreach ($user in $Users) {
        foreach ($group in $Groups) {
            $currentOp++
            $lblProgress.Text = "$currentOp / $totalOps"
            
            try {
                Remove-ADGroupMember -Identity $group.DN -Members $user.DN -Confirm:$false -ErrorAction Stop
                $successCount++
            }
            catch {
                if ($_.Exception.Message -like "*not a member*" -or $_.Exception.Message -like "*pas membre*") {
                    $skipCount++
                }
                else {
                    $errorCount++
                    Write-Log "ERR: $($user.Name) -> $($group.Name)" "Error"
                }
            }
        }
    }
    
    Write-Log "=== FIN RETRAIT ===" "Success"
    Write-Log "Retires: $successCount | Non membres: $skipCount | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        Skip = $skipCount
        Errors = $errorCount
    }
}

# NOUVELLES FONCTIONS AVANCEES

function Get-UserAudit {
    param([string]$UserDN)
    
    try {
        $user = Get-ADUser -Identity $UserDN -Properties * -ErrorAction Stop
        
        Write-Log "=== AUDIT UTILISATEUR: $($user.Name) ===" "Info"
        Write-Log "Login: $($user.SamAccountName)" "Info"
        Write-Log "Email: $($user.mail)" "Info"
        Write-Log "Departement: $($user.Department)" "Info"
        Write-Log "Titre: $($user.Title)" "Info"
        Write-Log "Etat: $(if($user.Enabled){'Actif'}else{'Desactive'})" "Info"
        Write-Log "Verrouille: $(if($user.LockedOut){'OUI'}else{'NON'})" "Info"
        Write-Log "Derniere connexion: $($user.LastLogonDate)" "Info"
        Write-Log "Creation: $($user.Created)" "Info"
        Write-Log "MDP expire: $(if($user.PasswordExpired){'OUI'}else{'NON'})" "Info"
        Write-Log "MDP jamais expire: $(if($user.PasswordNeverExpires){'OUI'}else{'NON'})" "Info"
        
        # Groupes
        $groups = Get-ADPrincipalGroupMembership -Identity $UserDN | Select-Object -ExpandProperty Name
        Write-Log "--- Groupes ($($groups.Count)) ---" "Info"
        foreach ($g in $groups) {
            Write-Log "  - $g" "Info"
        }
        
        Write-Log "=== FIN AUDIT ===" "Success"
        
        # Export vers fichier
        $saveDialog = New-Object Microsoft.Win32.SaveFileDialog
        $saveDialog.Filter = "Text files (*.txt)|*.txt"
        $saveDialog.FileName = "audit_$($user.SamAccountName)_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
        
        if ($saveDialog.ShowDialog()) {
            $auditContent = @"
=================================================================
AUDIT UTILISATEUR ACTIVE DIRECTORY
=================================================================
Date: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")
Domaine: $((Get-ADDomain).DNSRoot)

=================================================================
INFORMATIONS GENERALES
=================================================================
Nom complet: $($user.Name)
Login (SAM): $($user.SamAccountName)
UPN: $($user.UserPrincipalName)
Email: $($user.mail)
Departement: $($user.Department)
Titre: $($user.Title)
Manager: $($user.Manager)
Telephone: $($user.telephoneNumber)
Bureau: $($user.Office)

=================================================================
ETAT DU COMPTE
=================================================================
Actif: $(if($user.Enabled){'OUI'}else{'NON'})
Verrouille: $(if($user.LockedOut){'OUI'}else{'NON'})
Expiration compte: $($user.AccountExpirationDate)

=================================================================
MOT DE PASSE
=================================================================
MDP expire: $(if($user.PasswordExpired){'OUI'}else{'NON'})
MDP jamais expire: $(if($user.PasswordNeverExpires){'OUI'}else{'NON'})
MDP peut changer: $(if($user.CannotChangePassword){'NON'}else{'OUI'})
Derniere modif MDP: $($user.PasswordLastSet)

=================================================================
CONNEXIONS
=================================================================
Derniere connexion: $($user.LastLogonDate)
Dernier mauvais MDP: $($user.LastBadPasswordAttempt)
Nb mauvais MDP: $($user.BadLogonCount)

=================================================================
DATES
=================================================================
Creation: $($user.Created)
Modification: $($user.Modified)

=================================================================
APPARTENANCE AUX GROUPES ($($groups.Count))
=================================================================
$($groups | ForEach-Object { "- $_" } | Out-String)

=================================================================
DISTINGUISHED NAME
=================================================================
$($user.DistinguishedName)

=================================================================
FIN DU RAPPORT
=================================================================
"@
            
            $auditContent | Out-File -FilePath $saveDialog.FileName -Encoding UTF8
            Write-Log "Audit exporte: $($saveDialog.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Audit exporte avec succes!", "Export", "OK", "Information")
        }
        
        return $true
    }
    catch {
        Write-Log "Erreur audit: $($_.Exception.Message)" "Error"
        return $false
    }
}

function Unlock-UserAccounts {
    param([object[]]$Users)
    
    Write-Log "=== DEVERROUILLAGE COMPTES ===" "Info"
    
    $successCount = 0
    $errorCount = 0
    $notLockedCount = 0
    
    foreach ($user in $Users) {
        try {
            if ($user.LockedOut) {
                Unlock-ADAccount -Identity $user.DN -ErrorAction Stop
                $successCount++
                Write-Log "Deverrouille: $($user.Name)" "Success"
                $user.LockedOut = $false
            }
            else {
                $notLockedCount++
                Write-Log "Pas verrouille: $($user.Name)" "Warning"
            }
        }
        catch {
            $errorCount++
            Write-Log "Erreur $($user.Name): $($_.Exception.Message)" "Error"
        }
    }
    
    Write-Log "=== FIN DEVERROUILLAGE ===" "Success"
    Write-Log "Deverrouilles: $successCount | Non verrouilles: $notLockedCount | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        NotLocked = $notLockedCount
        Errors = $errorCount
    }
}

function Reset-UserPasswords {
    param([object[]]$Users)
    
    # Dialogue pour le nouveau mot de passe
    $passwordDialog = New-Object System.Windows.Window
    $passwordDialog.Title = "Reinitialisation Mot de Passe"
    $passwordDialog.Width = 500
    $passwordDialog.Height = 300
    $passwordDialog.WindowStartupLocation = "CenterScreen"
    
    $grid = New-Object System.Windows.Controls.Grid
    $passwordDialog.Content = $grid
    
    $stackPanel = New-Object System.Windows.Controls.StackPanel
    $stackPanel.Margin = "20"
    $grid.Children.Add($stackPanel)
    
    $lblInfo = New-Object System.Windows.Controls.TextBlock
    $lblInfo.Text = "Definir le nouveau mot de passe pour $($Users.Count) utilisateur(s):"
    $lblInfo.FontSize = 14
    $lblInfo.Margin = "0,0,0,20"
    $stackPanel.Children.Add($lblInfo)
    
    $lblPassword = New-Object System.Windows.Controls.TextBlock
    $lblPassword.Text = "Nouveau mot de passe:"
    $lblPassword.Margin = "0,0,0,5"
    $stackPanel.Children.Add($lblPassword)
    
    $txtPassword = New-Object System.Windows.Controls.PasswordBox
    $txtPassword.Height = 30
    $txtPassword.Margin = "0,0,0,15"
    $stackPanel.Children.Add($txtPassword)
    
    $lblConfirm = New-Object System.Windows.Controls.TextBlock
    $lblConfirm.Text = "Confirmer mot de passe:"
    $lblConfirm.Margin = "0,0,0,5"
    $stackPanel.Children.Add($lblConfirm)
    
    $txtConfirm = New-Object System.Windows.Controls.PasswordBox
    $txtConfirm.Height = 30
    $txtConfirm.Margin = "0,0,0,15"
    $stackPanel.Children.Add($txtConfirm)
    
    $chkMustChange = New-Object System.Windows.Controls.CheckBox
    $chkMustChange.Content = "Changer a la prochaine connexion"
    $chkMustChange.IsChecked = $true
    $chkMustChange.Margin = "0,0,0,20"
    $stackPanel.Children.Add($chkMustChange)
    
    $buttonPanel = New-Object System.Windows.Controls.StackPanel
    $buttonPanel.Orientation = "Horizontal"
    $buttonPanel.HorizontalAlignment = "Right"
    $stackPanel.Children.Add($buttonPanel)
    
    $btnOK = New-Object System.Windows.Controls.Button
    $btnOK.Content = "Appliquer"
    $btnOK.Width = 100
    $btnOK.Height = 35
    $btnOK.Margin = "5"
    $btnOK.Background = "#FF16A34A"
    $btnOK.Foreground = "White"
    $buttonPanel.Children.Add($btnOK)
    
    $btnCancel = New-Object System.Windows.Controls.Button
    $btnCancel.Content = "Annuler"
    $btnCancel.Width = 100
    $btnCancel.Height = 35
    $btnCancel.Margin = "5"
    $btnCancel.Background = "#FFDC2626"
    $btnCancel.Foreground = "White"
    $buttonPanel.Children.Add($btnCancel)
    
    $script:passwordResult = $null
    $script:mustChange = $false
    
    $btnOK.Add_Click({
        if ($txtPassword.Password -ne $txtConfirm.Password) {
            [System.Windows.MessageBox]::Show("Les mots de passe ne correspondent pas!", "Erreur", "OK", "Error")
            return
        }
        
        if ($txtPassword.Password.Length -lt 8) {
            [System.Windows.MessageBox]::Show("Le mot de passe doit contenir au moins 8 caracteres!", "Erreur", "OK", "Error")
            return
        }
        
        $script:passwordResult = $txtPassword.Password
        $script:mustChange = $chkMustChange.IsChecked
        $passwordDialog.DialogResult = $true
        $passwordDialog.Close()
    })
    
    $btnCancel.Add_Click({
        $passwordDialog.DialogResult = $false
        $passwordDialog.Close()
    })
    
    $result = $passwordDialog.ShowDialog()
    
    if (-not $result) {
        Write-Log "Reinitialisation annulee" "Warning"
        return $null
    }
    
    # Application du nouveau mot de passe
    Write-Log "=== REINITIALISATION MOTS DE PASSE ===" "Info"
    
    $successCount = 0
    $errorCount = 0
    
    $securePassword = ConvertTo-SecureString -String $script:passwordResult -AsPlainText -Force
    
    foreach ($user in $Users) {
        try {
            Set-ADAccountPassword -Identity $user.DN -NewPassword $securePassword -Reset -ErrorAction Stop
            
            if ($script:mustChange) {
                Set-ADUser -Identity $user.DN -ChangePasswordAtLogon $true -ErrorAction Stop
            }
            
            $successCount++
            Write-Log "MDP reinitialise: $($user.Name)" "Success"
        }
        catch {
            $errorCount++
            Write-Log "Erreur $($user.Name): $($_.Exception.Message)" "Error"
        }
    }
    
    Write-Log "=== FIN REINITIALISATION ===" "Success"
    Write-Log "Reussis: $successCount | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        Errors = $errorCount
    }
}

function Copy-UserPermissions {
    # Dialogue de selection
    $copyDialog = New-Object System.Windows.Window
    $copyDialog.Title = "Copie de Permissions"
    $copyDialog.Width = 600
    $copyDialog.Height = 400
    $copyDialog.WindowStartupLocation = "CenterScreen"
    
    $grid = New-Object System.Windows.Controls.Grid
    $copyDialog.Content = $grid
    
    $stackPanel = New-Object System.Windows.Controls.StackPanel
    $stackPanel.Margin = "20"
    $grid.Children.Add($stackPanel)
    
    $lblTitle = New-Object System.Windows.Controls.TextBlock
    $lblTitle.Text = "COPIE DE PERMISSIONS ENTRE UTILISATEURS"
    $lblTitle.FontSize = 16
    $lblTitle.FontWeight = "Bold"
    $lblTitle.Margin = "0,0,0,20"
    $stackPanel.Children.Add($lblTitle)
    
    $lblSource = New-Object System.Windows.Controls.TextBlock
    $lblSource.Text = "Utilisateur SOURCE (copier depuis):"
    $lblSource.Margin = "0,0,0,5"
    $stackPanel.Children.Add($lblSource)
    
    $txtSource = New-Object System.Windows.Controls.TextBox
    $txtSource.Height = 30
    $txtSource.Margin = "0,0,0,15"
    $stackPanel.Children.Add($txtSource)
    
    $lblTarget = New-Object System.Windows.Controls.TextBlock
    $lblTarget.Text = "Utilisateur(s) CIBLE (appliquer vers - selectionnes):"
    $lblTarget.Margin = "0,0,0,5"
    $stackPanel.Children.Add($lblTarget)
    
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    $txtTarget = New-Object System.Windows.Controls.TextBox
    $txtTarget.Height = 60
    $txtTarget.IsReadOnly = $true
    $txtTarget.TextWrapping = "Wrap"
    $txtTarget.Text = ($selectedUsers | ForEach-Object { $_.Name }) -join ", "
    $txtTarget.Margin = "0,0,0,15"
    $stackPanel.Children.Add($txtTarget)
    
    $lblWarning = New-Object System.Windows.Controls.TextBlock
    $lblWarning.Text = "ATTENTION: Cette operation copiera TOUS les groupes de l'utilisateur source vers les cibles!"
    $lblWarning.Foreground = "#FFDC2626"
    $lblWarning.FontWeight = "Bold"
    $lblWarning.TextWrapping = "Wrap"
    $lblWarning.Margin = "0,0,0,20"
    $stackPanel.Children.Add($lblWarning)
    
    $buttonPanel = New-Object System.Windows.Controls.StackPanel
    $buttonPanel.Orientation = "Horizontal"
    $buttonPanel.HorizontalAlignment = "Right"
    $stackPanel.Children.Add($buttonPanel)
    
    $btnOK = New-Object System.Windows.Controls.Button
    $btnOK.Content = "Copier"
    $btnOK.Width = 100
    $btnOK.Height = 35
    $btnOK.Margin = "5"
    $btnOK.Background = "#FF16A34A"
    $btnOK.Foreground = "White"
    $buttonPanel.Children.Add($btnOK)
    
    $btnCancel = New-Object System.Windows.Controls.Button
    $btnCancel.Content = "Annuler"
    $btnCancel.Width = 100
    $btnCancel.Height = 35
    $btnCancel.Margin = "5"
    $btnCancel.Background = "#FFDC2626"
    $btnCancel.Foreground = "White"
    $buttonPanel.Children.Add($btnCancel)
    
    $script:sourceUser = $null
    
    $btnOK.Add_Click({
        if ([string]::IsNullOrWhiteSpace($txtSource.Text)) {
            [System.Windows.MessageBox]::Show("Veuillez entrer un utilisateur source!", "Erreur", "OK", "Error")
            return
        }
        
        $script:sourceUser = $txtSource.Text
        $copyDialog.DialogResult = $true
        $copyDialog.Close()
    })
    
    $btnCancel.Add_Click({
        $copyDialog.DialogResult = $false
        $copyDialog.Close()
    })
    
    $result = $copyDialog.ShowDialog()
    
    if (-not $result) {
        Write-Log "Copie annulee" "Warning"
        return
    }
    
    # Execution de la copie
    try {
        Write-Log "=== COPIE DE PERMISSIONS ===" "Info"
        
        # Recuperation utilisateur source
        $sourceADUser = Get-ADUser -Filter "SamAccountName -eq '$($script:sourceUser)' -or Name -like '*$($script:sourceUser)*'" -ErrorAction Stop | Select-Object -First 1
        
        if (-not $sourceADUser) {
            [System.Windows.MessageBox]::Show("Utilisateur source introuvable!", "Erreur", "OK", "Error")
            Write-Log "Utilisateur source introuvable: $($script:sourceUser)" "Error"
            return
        }
        
        Write-Log "Source: $($sourceADUser.Name)" "Info"
        
        # Recuperation des groupes
        $sourceGroups = Get-ADPrincipalGroupMembership -Identity $sourceADUser.DistinguishedName
        Write-Log "Groupes source: $($sourceGroups.Count)" "Info"
        
        $successCount = 0
        $errorCount = 0
        $totalOps = $selectedUsers.Count * $sourceGroups.Count
        $currentOp = 0
        
        foreach ($targetUser in $selectedUsers) {
            Write-Log "Copie vers: $($targetUser.Name)" "Info"
            
            foreach ($group in $sourceGroups) {
                $currentOp++
                $lblProgress.Text = "$currentOp / $totalOps"
                
                try {
                    Add-ADGroupMember -Identity $group.DistinguishedName -Members $targetUser.DN -ErrorAction Stop
                    $successCount++
                }
                catch {
                    if ($_.Exception.Message -notlike "*already a member*") {
                        $errorCount++
                    }
                }
            }
        }
        
        Write-Log "=== FIN COPIE ===" "Success"
        Write-Log "Reussis: $successCount | Erreurs: $errorCount" "Success"
        
        [System.Windows.MessageBox]::Show("Copie terminee!`n`nReussis: $successCount`nErreurs: $errorCount", "Termine", "OK", "Information")
    }
    catch {
        Write-Log "Erreur copie: $($_.Exception.Message)" "Error"
        [System.Windows.MessageBox]::Show("Erreur: $($_.Exception.Message)", "Erreur", "OK", "Error")
    }
}

function Enable-UserAccounts {
    param([object[]]$Users)
    
    Write-Log "=== ACTIVATION COMPTES ===" "Info"
    
    $successCount = 0
    $errorCount = 0
    $alreadyEnabled = 0
    
    foreach ($user in $Users) {
        try {
            if (-not $user.Enabled) {
                Enable-ADAccount -Identity $user.DN -ErrorAction Stop
                $successCount++
                Write-Log "Active: $($user.Name)" "Success"
                $user.Enabled = $true
            }
            else {
                $alreadyEnabled++
                Write-Log "Deja actif: $($user.Name)" "Warning"
            }
        }
        catch {
            $errorCount++
            Write-Log "Erreur $($user.Name): $($_.Exception.Message)" "Error"
        }
    }
    
    Write-Log "=== FIN ACTIVATION ===" "Success"
    Write-Log "Actives: $successCount | Deja actifs: $alreadyEnabled | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        AlreadyEnabled = $alreadyEnabled
        Errors = $errorCount
    }
}

function Disable-UserAccounts {
    param([object[]]$Users)
    
    Write-Log "=== DESACTIVATION COMPTES ===" "Info"
    
    $successCount = 0
    $errorCount = 0
    $alreadyDisabled = 0
    
    foreach ($user in $Users) {
        try {
            if ($user.Enabled) {
                Disable-ADAccount -Identity $user.DN -ErrorAction Stop
                $successCount++
                Write-Log "Desactive: $($user.Name)" "Success"
                $user.Enabled = $false
            }
            else {
                $alreadyDisabled++
                Write-Log "Deja desactive: $($user.Name)" "Warning"
            }
        }
        catch {
            $errorCount++
            Write-Log "Erreur $($user.Name): $($_.Exception.Message)" "Error"
        }
    }
    
    Write-Log "=== FIN DESACTIVATION ===" "Success"
    Write-Log "Desactives: $successCount | Deja desactives: $alreadyDisabled | Erreurs: $errorCount" "Success"
    
    return @{
        Success = $successCount
        AlreadyDisabled = $alreadyDisabled
        Errors = $errorCount
    }
}

# EVENEMENTS

$btnSearchUsers.Add_Click({
    Set-Status "Recherche en cours..." $true
    $btnSearchUsers.IsEnabled = $false
    $script:AllUsers = @()
    $lvUsers.Items.Clear()
    
    try {
        $script:AllUsers = Search-MultiCriteriaUsers -Names $txtSearchNames.Text -Emails $txtSearchEmails.Text -Departments $txtSearchDepts.Text -Logins $txtSearchLogins.Text -ActiveOnly $chkActiveOnly.IsChecked -LockedOnly $chkLockedOnly.IsChecked
        
        if ($script:AllUsers.Count -gt 0) {
            Update-UsersListView
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnSearchUsers.IsEnabled = $true
        $lblProgress.Text = ""
    }
})

$btnLoadAllUsers.Add_Click({
    $result = [System.Windows.MessageBox]::Show("Charger TOUS les utilisateurs AD?`n`nCela peut prendre du temps.", "Confirmation", "YesNo", "Question")
    if ($result -eq "No") { return }
    
    Set-Status "Chargement de tous les utilisateurs..." $true
    $btnLoadAllUsers.IsEnabled = $false
    $script:AllUsers = @()
    $lvUsers.Items.Clear()
    
    try {
        $script:AllUsers = Load-AllUsers -ActiveOnly $chkActiveOnly.IsChecked -LockedOnly $chkLockedOnly.IsChecked
        
        if ($script:AllUsers.Count -gt 0) {
            Update-UsersListView
            [System.Windows.MessageBox]::Show("$($script:AllUsers.Count) utilisateurs charges!", "Succes", "OK", "Information")
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnLoadAllUsers.IsEnabled = $true
        $lblProgress.Text = ""
    }
})

$btnLoadGroups.Add_Click({
    Set-Status "Chargement des groupes..." $true
    $btnLoadGroups.IsEnabled = $false
    $script:AllGroups = @()
    $lvGroups.Items.Clear()
    
    try {
        $script:AllGroups = Load-AllGroups
        
        if ($script:AllGroups.Count -gt 0) {
            Update-GroupsListView
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnLoadGroups.IsEnabled = $true
    }
})

$btnSelectAllUsers.Add_Click({ 
    foreach ($user in $script:AllUsers) { $user.IsSelected = $true }
    $lvUsers.Items.Refresh()
    Update-Statistics
})

$btnClearUsers.Add_Click({ 
    foreach ($user in $script:AllUsers) { $user.IsSelected = $false }
    $lvUsers.Items.Refresh()
    Update-Statistics
})

$btnSelectAllGroups.Add_Click({ 
    foreach ($group in $script:AllGroups) { $group.IsSelected = $true }
    $lvGroups.Items.Refresh()
    Update-Statistics
})

$btnClearGroups.Add_Click({ 
    foreach ($group in $script:AllGroups) { $group.IsSelected = $false }
    $lvGroups.Items.Refresh()
    Update-Statistics
})

$btnAssign.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    $selectedGroups = $script:AllGroups | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    if ($selectedGroups.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun groupe selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    $msg = "CONFIRMATION ATTRIBUTION MASSIVE`n`n"
    $msg += "Utilisateurs: $($selectedUsers.Count)`n"
    $msg += "Groupes: $($selectedGroups.Count)`n`n"
    $msg += "TOTAL OPERATIONS: $($selectedUsers.Count * $selectedGroups.Count)`n`n"
    $msg += "Continuer?"
    
    $result = [System.Windows.MessageBox]::Show($msg, "Confirmation", "YesNo", "Question")
    if ($result -eq "No") { return }
    
    Set-Status "Attribution en cours..." $true
    $btnAssign.IsEnabled = $false
    
    try {
        $assignResult = Execute-MassAssignment -Users $selectedUsers -Groups $selectedGroups
        
        $finalMsg = "RESULTAT ATTRIBUTION MASSIVE`n`n"
        $finalMsg += "Reussis: $($assignResult.Success)`n"
        $finalMsg += "Deja membres: $($assignResult.Skip)`n"
        $finalMsg += "Erreurs: $($assignResult.Errors)`n`n"
        $finalMsg += "Total operations: $($selectedUsers.Count * $selectedGroups.Count)"
        
        if ($assignResult.Success -gt 0) {
            [System.Windows.MessageBox]::Show($finalMsg, "Attribution terminee", "OK", "Information")
        }
        else {
            [System.Windows.MessageBox]::Show($finalMsg, "Attribution avec erreurs", "OK", "Warning")
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnAssign.IsEnabled = $true
        $lblProgress.Text = ""
    }
})

$btnRemove.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    $selectedGroups = $script:AllGroups | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    if ($selectedGroups.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun groupe selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    $msg = "CONFIRMATION RETRAIT MASSIF`n`n"
    $msg += "Utilisateurs: $($selectedUsers.Count)`n"
    $msg += "Groupes: $($selectedGroups.Count)`n`n"
    $msg += "TOTAL OPERATIONS: $($selectedUsers.Count * $selectedGroups.Count)`n`n"
    $msg += "ATTENTION: Cette action va retirer les utilisateurs de ces groupes!`n`n"
    $msg += "Continuer?"
    
    $result = [System.Windows.MessageBox]::Show($msg, "Confirmation", "YesNo", "Warning")
    if ($result -eq "No") { return }
    
    Set-Status "Retrait en cours..." $true
    $btnRemove.IsEnabled = $false
    
    try {
        $removeResult = Execute-MassRemoval -Users $selectedUsers -Groups $selectedGroups
        
        $finalMsg = "RESULTAT RETRAIT MASSIF`n`n"
        $finalMsg += "Retires: $($removeResult.Success)`n"
        $finalMsg += "Non membres: $($removeResult.Skip)`n"
        $finalMsg += "Erreurs: $($removeResult.Errors)`n`n"
        $finalMsg += "Total operations: $($selectedUsers.Count * $selectedGroups.Count)"
        
        if ($removeResult.Success -gt 0) {
            [System.Windows.MessageBox]::Show($finalMsg, "Retrait termine", "OK", "Information")
        }
        else {
            [System.Windows.MessageBox]::Show($finalMsg, "Retrait avec erreurs", "OK", "Warning")
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnRemove.IsEnabled = $true
        $lblProgress.Text = ""
    }
})

# NOUVEAUX EVENEMENTS

$btnUnlockAccounts.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    $lockedUsers = $selectedUsers | Where-Object { $_.LockedOut -eq $true }
    
    if ($lockedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun compte verrouille parmi la selection", "Information", "OK", "Information")
        return
    }
    
    $result = [System.Windows.MessageBox]::Show("Deverrouiller $($lockedUsers.Count) compte(s)?", "Confirmation", "YesNo", "Question")
    if ($result -eq "No") { return }
    
    Set-Status "Deverrouillage en cours..." $true
    $btnUnlockAccounts.IsEnabled = $false
    
    try {
        $unlockResult = Unlock-UserAccounts -Users $selectedUsers
        
        $msg = "RESULTAT DEVERROUILLAGE`n`n"
        $msg += "Deverrouilles: $($unlockResult.Success)`n"
        $msg += "Non verrouilles: $($unlockResult.NotLocked)`n"
        $msg += "Erreurs: $($unlockResult.Errors)"
        
        [System.Windows.MessageBox]::Show($msg, "Termine", "OK", "Information")
        
        # Rafraichir la liste
        $lvUsers.Items.Refresh()
        Update-Statistics
    }
    finally {
        Set-Status "Pret" $false
        $btnUnlockAccounts.IsEnabled = $true
    }
})

$btnResetPassword.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    Set-Status "Reinitialisation MDP..." $true
    $btnResetPassword.IsEnabled = $false
    
    try {
        $resetResult = Reset-UserPasswords -Users $selectedUsers
        
        if ($resetResult) {
            $msg = "RESULTAT REINITIALISATION`n`n"
            $msg += "Reussis: $($resetResult.Success)`n"
            $msg += "Erreurs: $($resetResult.Errors)"
            
            [System.Windows.MessageBox]::Show($msg, "Termine", "OK", "Information")
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnResetPassword.IsEnabled = $true
    }
})

$btnEnableAccounts.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    $result = [System.Windows.MessageBox]::Show("Activer $($selectedUsers.Count) compte(s)?", "Confirmation", "YesNo", "Question")
    if ($result -eq "No") { return }
    
    Set-Status "Activation en cours..." $true
    $btnEnableAccounts.IsEnabled = $false
    
    try {
        $enableResult = Enable-UserAccounts -Users $selectedUsers
        
        $msg = "RESULTAT ACTIVATION`n`n"
        $msg += "Actives: $($enableResult.Success)`n"
        $msg += "Deja actifs: $($enableResult.AlreadyEnabled)`n"
        $msg += "Erreurs: $($enableResult.Errors)"
        
        [System.Windows.MessageBox]::Show($msg, "Termine", "OK", "Information")
        
        $lvUsers.Items.Refresh()
    }
    finally {
        Set-Status "Pret" $false
        $btnEnableAccounts.IsEnabled = $true
    }
})

$btnDisableAccounts.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Erreur", "OK", "Warning")
        return
    }
    
    $result = [System.Windows.MessageBox]::Show("ATTENTION: Desactiver $($selectedUsers.Count) compte(s)?`n`nCette action empechera la connexion!", "Confirmation", "YesNo", "Warning")
    if ($result -eq "No") { return }
    
    Set-Status "Desactivation en cours..." $true
    $btnDisableAccounts.IsEnabled = $false
    
    try {
        $disableResult = Disable-UserAccounts -Users $selectedUsers
        
        $msg = "RESULTAT DESACTIVATION`n`n"
        $msg += "Desactives: $($disableResult.Success)`n"
        $msg += "Deja desactives: $($disableResult.AlreadyDisabled)`n"
        $msg += "Erreurs: $($disableResult.Errors)"
        
        [System.Windows.MessageBox]::Show($msg, "Termine", "OK", "Information")
        
        $lvUsers.Items.Refresh()
    }
    finally {
        Set-Status "Pret" $false
        $btnDisableAccounts.IsEnabled = $true
    }
})

$btnAuditUser.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Selectionnez UN utilisateur pour l'audit", "Erreur", "OK", "Warning")
        return
    }
    
    if ($selectedUsers.Count -gt 1) {
        [System.Windows.MessageBox]::Show("Selectionnez UN SEUL utilisateur pour l'audit", "Erreur", "OK", "Warning")
        return
    }
    
    Set-Status "Audit en cours..." $true
    $btnAuditUser.IsEnabled = $false
    
    try {
        Get-UserAudit -UserDN $selectedUsers[0].DN
    }
    finally {
        Set-Status "Pret" $false
        $btnAuditUser.IsEnabled = $true
    }
})

$btnCopyPermissions.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Selectionnez les utilisateurs CIBLES", "Erreur", "OK", "Warning")
        return
    }
    
    Set-Status "Copie de permissions..." $true
    $btnCopyPermissions.IsEnabled = $false
    
    try {
        Copy-UserPermissions
    }
    finally {
        Set-Status "Pret" $false
        $btnCopyPermissions.IsEnabled = $true
        $lblProgress.Text = ""
    }
})

$btnFindLockedAccounts.Add_Click({
    Set-Status "Recherche comptes verrouilles..." $true
    $btnFindLockedAccounts.IsEnabled = $false
    
    try {
        $lockedAccounts = Search-ADAccount -LockedOut -UsersOnly
        
        if ($lockedAccounts.Count -eq 0) {
            [System.Windows.MessageBox]::Show("Aucun compte verrouille trouve!", "Information", "OK", "Information")
            Write-Log "Aucun compte verrouille" "Info"
        }
        else {
            Write-Log "=== COMPTES VERROUILLES TROUVES: $($lockedAccounts.Count) ===" "Warning"
            
            foreach ($acc in $lockedAccounts) {
                Write-Log "- $($acc.Name) ($($acc.SamAccountName))" "Warning"
            }
            
            $result = [System.Windows.MessageBox]::Show("$($lockedAccounts.Count) compte(s) verrouille(s) trouve(s)!`n`nCharger dans la liste?", "Comptes verrouilles", "YesNo", "Question")
            
            if ($result -eq "Yes") {
                $script:AllUsers = @()
                
                foreach ($acc in $lockedAccounts) {
                    $adUser = Get-ADUser -Identity $acc.DistinguishedName -Properties Name, SamAccountName, mail, Department, Title, Enabled, LockedOut
                    
                    $userItem = New-Object UserItem
                    $userItem.Name = $adUser.Name
                    $userItem.SamAccountName = $adUser.SamAccountName
                    $userItem.Email = if ($adUser.mail) { $adUser.mail } else { "-" }
                    $userItem.Department = if ($adUser.Department) { $adUser.Department } else { "-" }
                    $userItem.Title = if ($adUser.Title) { $adUser.Title } else { "-" }
                    $userItem.DN = $adUser.DistinguishedName
                    $userItem.Enabled = $adUser.Enabled
                    $userItem.LockedOut = $adUser.LockedOut
                    $userItem.IsSelected = $false
                    
                    $script:AllUsers += $userItem
                }
                
                Update-UsersListView
            }
        }
    }
    finally {
        Set-Status "Pret" $false
        $btnFindLockedAccounts.IsEnabled = $true
    }
})

$btnExportUsers.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun utilisateur selectionne", "Information", "OK", "Information")
        return
    }
    
    $saveDialog = New-Object Microsoft.Win32.SaveFileDialog
    $saveDialog.Filter = "CSV files (*.csv)|*.csv"
    $saveDialog.FileName = "users_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    
    if ($saveDialog.ShowDialog()) {
        try {
            $selectedUsers | Select-Object Name, SamAccountName, Email, Department, Title, Enabled, LockedOut | 
                Export-Csv -Path $saveDialog.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            
            Write-Log "Export: $($saveDialog.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Export reussi!`n$($selectedUsers.Count) utilisateurs exportes", "Succes", "OK", "Information")
        }
        catch {
            Write-Log "Erreur export: $($_.Exception.Message)" "Error"
        }
    }
})

$btnExportReport.Add_Click({
    $selectedUsers = $script:AllUsers | Where-Object { $_.IsSelected -eq $true }
    $selectedGroups = $script:AllGroups | Where-Object { $_.IsSelected -eq $true }
    
    if ($selectedUsers.Count -eq 0 -or $selectedGroups.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Selectionnez des utilisateurs ET des groupes", "Information", "OK", "Information")
        return
    }
    
    $saveDialog = New-Object Microsoft.Win32.SaveFileDialog
    $saveDialog.Filter = "CSV files (*.csv)|*.csv"
    $saveDialog.FileName = "rapport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    
    if ($saveDialog.ShowDialog()) {
        try {
            $report = @()
            foreach ($user in $selectedUsers) {
                foreach ($group in $selectedGroups) {
                    $report += [PSCustomObject]@{
                        Utilisateur = $user.Name
                        Login = $user.SamAccountName
                        Email = $user.Email
                        Groupe = $group.Name
                        Scope = $group.Scope
                        Type = $group.Category
                        Actif = $user.Enabled
                        Verrouille = $user.LockedOut
                    }
                }
            }
            
            $report | Export-Csv -Path $saveDialog.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            
            Write-Log "Rapport genere: $($saveDialog.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Rapport genere!`n$($report.Count) lignes exportees", "Succes", "OK", "Information")
        }
        catch {
            Write-Log "Erreur rapport: $($_.Exception.Message)" "Error"
        }
    }
})

$btnClearLog.Add_Click({
    $txtLog.Clear()
    Write-Log "Journal efface" "Info"
})

$txtFilterUsers.Add_GotFocus({
    if ($txtFilterUsers.Text -eq "Filtrer...") {
        $txtFilterUsers.Text = ""
        $txtFilterUsers.Foreground = "#FF1F2937"
    }
})

$txtFilterUsers.Add_LostFocus({
    if ([string]::IsNullOrWhiteSpace($txtFilterUsers.Text)) {
        $txtFilterUsers.Text = "Filtrer..."
        $txtFilterUsers.Foreground = "#FF9CA3AF"
    }
})

$txtFilterUsers.Add_TextChanged({ Update-UsersListView })
$cmbUserFilter.Add_SelectionChanged({ Update-UsersListView })

$txtFilterGroups.Add_GotFocus({
    if ($txtFilterGroups.Text -eq "Filtrer groupes...") {
        $txtFilterGroups.Text = ""
        $txtFilterGroups.Foreground = "#FF1F2937"
    }
})

$txtFilterGroups.Add_LostFocus({
    if ([string]::IsNullOrWhiteSpace($txtFilterGroups.Text)) {
        $txtFilterGroups.Text = "Filtrer groupes..."
        $txtFilterGroups.Foreground = "#FF9CA3AF"
    }
})

$txtFilterGroups.Add_TextChanged({ Update-GroupsListView })
$cmbGroupScope.Add_SelectionChanged({ Update-GroupsListView })

$chkActiveOnly.Add_Checked({ Update-UsersListView })
$chkActiveOnly.Add_Unchecked({ Update-UsersListView })
$chkLockedOnly.Add_Checked({ Update-UsersListView })
$chkLockedOnly.Add_Unchecked({ Update-UsersListView })

$checkboxTimer = New-Object System.Windows.Threading.DispatcherTimer
$checkboxTimer.Interval = [TimeSpan]::FromMilliseconds(300)
$checkboxTimer.Add_Tick({
    if ($script:AllUsers.Count -gt 0 -or $script:AllGroups.Count -gt 0) {
        Update-Statistics
    }
})
$checkboxTimer.Start()

Write-Log "=== AD POWER MANAGER ENHANCED v3.5 DEMARRE ===" "Success"
Write-Log "Outil Enterprise de gestion massive Active Directory" "Info"
Write-Log "Fonctionnalites:" "Info"
Write-Log "  - Operations multi-utilisateurs x multi-groupes" "Info"
Write-Log "  - Audit complet utilisateur" "Info"
Write-Log "  - Gestion comptes verrouilles" "Info"
Write-Log "  - Reinitialisation mots de passe" "Info"
Write-Log "  - Copie de permissions" "Info"
Write-Log "Pret pour utilisation!" "Success"

$window.ShowDialog() | Out-Null
