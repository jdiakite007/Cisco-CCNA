#Requires -Version 5.1
#Requires -Modules ActiveDirectory
<#
.SYNOPSIS
    Gestionnaire de Groupes Active Directory - Interface WPF Moderne
.DESCRIPTION
    Application WPF complete pour gerer les groupes AD:
    - Audit de groupes (affichage des membres)
    - Ajout de membres a un ou plusieurs groupes
    - Retrait de membres des groupes
    - Export Excel des membres (CSV UTF-8)
    - Creation de groupes (tous types: Global, DomainLocal, Universal / Security, Distribution)
    - Suppression de groupes
.NOTES
    Auteur: Lovable AI
    Version: 2.0
    Requires: ActiveDirectory PowerShell Module
#>
# ============================================
# CHARGEMENT DES ASSEMBLIES
# ============================================
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms
# Import du module AD
try {
    Import-Module ActiveDirectory -ErrorAction Stop
}
catch {
    [System.Windows.MessageBox]::Show(
        "Le module ActiveDirectory n'est pas installe.`nVeuillez installer RSAT (Remote Server Administration Tools).",
        "Erreur Module",
        "OK",
        "Error"
    )
    exit
}
# ============================================
# CLASSES PERSONNALISEES
# ============================================
Add-Type -TypeDefinition @"
using System;
using System.ComponentModel;
public class MemberItem : INotifyPropertyChanged
{
    private bool isSelected;
    
    public string Name { get; set; }
    public string SamAccountName { get; set; }
    public string Type { get; set; }
    public string Email { get; set; }
    public string DN { get; set; }
    public string TypeIcon { get; set; }
    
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
public class GroupListItem : INotifyPropertyChanged
{
    private bool isSelected;
    
    public string Name { get; set; }
    public string DN { get; set; }
    public string Scope { get; set; }
    public string Category { get; set; }
    public int MemberCount { get; set; }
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
# ============================================
# INTERFACE XAML - FENETRE PRINCIPALE
# ============================================
[xml]$MainXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Gestionnaire de Groupes Active Directory v2.0" 
        Height="900" Width="1500" 
        WindowStartupLocation="CenterScreen"
        Background="#F8FAFC"
        WindowState="Normal">
    
    <Window.Resources>
        <!-- Styles Modernes -->
        <Style x:Key="ModernButton" TargetType="Button">
            <Setter Property="Padding" Value="16,10"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}" 
                                CornerRadius="8" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="border" Property="Opacity" Value="0.9"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="border" Property="Opacity" Value="0.8"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="border" Property="Opacity" Value="0.5"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        
        <Style x:Key="ModernTextBox" TargetType="TextBox">
            <Setter Property="Padding" Value="12,10"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="BorderBrush" Value="#E2E8F0"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Background" Value="White"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border Background="{TemplateBinding Background}" 
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="8">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="2"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        
        <Style x:Key="CardPanel" TargetType="Border">
            <Setter Property="Background" Value="White"/>
            <Setter Property="CornerRadius" Value="12"/>
            <Setter Property="Padding" Value="20"/>
            <Setter Property="BorderBrush" Value="#E2E8F0"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Effect">
                <Setter.Value>
                    <DropShadowEffect BlurRadius="10" ShadowDepth="2" Opacity="0.1" Direction="270"/>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <Grid Margin="20">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
        </Grid.RowDefinitions>
        <!-- HEADER -->
        <Border Grid.Row="0" Style="{StaticResource CardPanel}" Margin="0,0,0,20">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                
                <!-- Logo et Titre -->
                <StackPanel Grid.Column="0" Orientation="Horizontal">
                    <Border Width="50" Height="50" CornerRadius="10" Background="#2563EB" Margin="0,0,15,0">
                        <TextBlock Text="&#xE8D4;" FontFamily="Segoe MDL2 Assets" FontSize="24" 
                                   Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                    </Border>
                    <StackPanel VerticalAlignment="Center">
                        <TextBlock Text="Gestionnaire de Groupes AD" FontSize="24" FontWeight="Bold" Foreground="#1E293B"/>
                        <TextBlock Text="Audit, Gestion des Membres et Creation de Groupes" FontSize="13" Foreground="#64748B"/>
                    </StackPanel>
                </StackPanel>
                
                <!-- Info Domaine -->
                <StackPanel Grid.Column="2" HorizontalAlignment="Right" VerticalAlignment="Center">
                    <TextBlock Text="Domaine Connecte" FontSize="11" Foreground="#64748B"/>
                    <TextBlock x:Name="lblDomain" Text="CONTOSO.COM" FontSize="18" FontWeight="Bold" Foreground="#2563EB"/>
                    <TextBlock x:Name="lblUser" Text="Utilisateur" FontSize="11" Foreground="#64748B"/>
                </StackPanel>
            </Grid>
        </Border>
        <!-- CONTENU PRINCIPAL -->
        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="320"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="380"/>
            </Grid.ColumnDefinitions>
            <!-- PANNEAU GAUCHE - Configuration -->
            <Border Grid.Column="0" Style="{StaticResource CardPanel}" Margin="0,0,10,0">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel>
                        <TextBlock Text="Configuration" FontSize="18" FontWeight="Bold" Foreground="#1E293B" Margin="0,0,0,20"/>
                        
                        <!-- Recherche Groupe -->
                        <TextBlock Text="Nom du Groupe" FontWeight="SemiBold" Foreground="#374151" Margin="0,0,0,8"/>
                        <TextBox x:Name="txtGroupName" Style="{StaticResource ModernTextBox}" 
                                 Text="" Height="40"/>
                        
                        <Button x:Name="btnAuditGroup" Style="{StaticResource ModernButton}"
                                Content="🔍  Auditer le Groupe" Background="#2563EB" Foreground="White" 
                                Height="45" Margin="0,15,0,0"/>
                        
                        <!-- Progress -->
                        <ProgressBar x:Name="pbProgress" Height="4" Margin="0,15,0,5" 
                                     Foreground="#2563EB" Background="#E0E7FF" Visibility="Collapsed"/>
                        <TextBlock x:Name="lblProgressText" Text="" Foreground="#2563EB" 
                                   FontSize="11" TextAlignment="Center" FontWeight="SemiBold"/>
                        
                        <!-- Info Groupe -->
                        <Border Background="#EFF6FF" CornerRadius="10" Padding="15" Margin="0,15,0,0" 
                                BorderBrush="#BFDBFE" BorderThickness="1">
                            <StackPanel>
                                <TextBlock x:Name="lblGroupName" Text="Aucun groupe selectionne" 
                                           Foreground="#1E40AF" FontWeight="Bold" FontSize="14"/>
                                <TextBlock x:Name="lblGroupInfo" Text="" Foreground="#3B82F6" 
                                           FontSize="12" Margin="0,5,0,0" TextWrapping="Wrap"/>
                                <StackPanel Orientation="Horizontal" Margin="0,10,0,0">
                                    <Border Background="#2563EB" CornerRadius="5" Padding="10,5">
                                        <TextBlock x:Name="lblMemberCount" Text="0 membres" 
                                                   Foreground="White" FontWeight="Bold" FontSize="12"/>
                                    </Border>
                                </StackPanel>
                            </StackPanel>
                        </Border>
                        
                        <!-- Separateur -->
                        <Border Height="1" Background="#E2E8F0" Margin="0,25,0,25"/>
                        
                        <!-- Ajout Utilisateurs -->
                        <TextBlock Text="Utilisateurs a Ajouter" FontWeight="SemiBold" Foreground="#374151" Margin="0,0,0,5"/>
                        <TextBlock Text="Separes par point-virgule (;)" FontSize="11" Foreground="#9CA3AF" Margin="0,0,0,8"/>
                        <TextBox x:Name="txtUsersToAdd" Style="{StaticResource ModernTextBox}"
                                 Height="100" TextWrapping="Wrap" AcceptsReturn="True" 
                                 VerticalScrollBarVisibility="Auto"/>
                        
                        <!-- Compteur Selection -->
                        <Border Background="#DCFCE7" CornerRadius="8" Padding="12,8" Margin="0,15,0,0" 
                                BorderBrush="#86EFAC" BorderThickness="1">
                            <TextBlock x:Name="lblSelectedCount" Text="0 membre(s) selectionne(s)" 
                                       Foreground="#166534" FontWeight="SemiBold" FontSize="13"/>
                        </Border>
                        
                        <!-- Boutons Actions -->
                        <Button x:Name="btnAddMembers" Style="{StaticResource ModernButton}"
                                Content="➕  Ajouter aux Groupes" Background="#16A34A" Foreground="White" 
                                Height="45" Margin="0,15,0,0"/>
                        
                        <Button x:Name="btnRemoveMembers" Style="{StaticResource ModernButton}"
                                Content="➖  Retirer des Groupes" Background="#DC2626" Foreground="White" 
                                Height="45" Margin="0,10,0,0"/>
                        
                        <!-- Separateur -->
                        <Border Height="1" Background="#E2E8F0" Margin="0,25,0,25"/>
                        
                        <!-- Gestion Groupes -->
                        <TextBlock Text="Gestion des Groupes" FontWeight="SemiBold" Foreground="#374151" Margin="0,0,0,15"/>
                        
                        <Button x:Name="btnCreateGroup" Style="{StaticResource ModernButton}"
                                Content="📁  Creer un Nouveau Groupe" Background="#7C3AED" Foreground="White" 
                                Height="45" Margin="0,0,0,10"/>
                        
                        <Button x:Name="btnDeleteGroup" Style="{StaticResource ModernButton}"
                                Content="🗑️  Supprimer le Groupe" Background="#991B1B" Foreground="White" 
                                Height="45"/>
                    </StackPanel>
                </ScrollViewer>
            </Border>
            <!-- PANNEAU CENTRAL - Tableau des Membres -->
            <Border Grid.Column="1" Style="{StaticResource CardPanel}" Margin="10,0,10,0">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>
                    
                    <!-- Titre et Actions -->
                    <Grid Grid.Row="0" Margin="0,0,0,15">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="Auto"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        
                        <StackPanel Grid.Column="0" Orientation="Horizontal">
                            <TextBlock Text="Membres du Groupe" FontSize="18" FontWeight="Bold" 
                                       Foreground="#1E293B" VerticalAlignment="Center"/>
                            <Border Background="#2563EB" CornerRadius="5" Padding="8,4" Margin="15,0,0,0">
                                <TextBlock x:Name="lblDisplayCount" Text="0" Foreground="White" 
                                           FontWeight="Bold" FontSize="12"/>
                            </Border>
                        </StackPanel>
                        
                        <StackPanel Grid.Column="2" Orientation="Horizontal">
                            <Button x:Name="btnSelectAll" Style="{StaticResource ModernButton}"
                                    Content="☑ Tout" Background="#6366F1" Foreground="White" 
                                    Padding="12,8" Margin="0,0,8,0"/>
                            <Button x:Name="btnDeselectAll" Style="{StaticResource ModernButton}"
                                    Content="☐ Aucun" Background="#8B5CF6" Foreground="White" 
                                    Padding="12,8" Margin="0,0,8,0"/>
                            <Button x:Name="btnExportExcel" Style="{StaticResource ModernButton}"
                                    Content="📊 Export Excel" Background="#10B981" Foreground="White" 
                                    Padding="12,8"/>
                        </StackPanel>
                    </Grid>
                    
                    <!-- Filtres -->
                    <Grid Grid.Row="1" Margin="0,0,0,15">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="180"/>
                        </Grid.ColumnDefinitions>
                        
                        <TextBox x:Name="txtSearchMembers" Grid.Column="0" Style="{StaticResource ModernTextBox}"
                                 Text="" Height="40" Margin="0,0,10,0"/>
                        
                        <ComboBox x:Name="cmbFilterType" Grid.Column="1" Height="40" SelectedIndex="0" 
                                  FontSize="13" Padding="10,8">
                            <ComboBoxItem Content="Tous les types"/>
                            <ComboBoxItem Content="Utilisateurs"/>
                            <ComboBoxItem Content="Groupes"/>
                            <ComboBoxItem Content="Ordinateurs"/>
                        </ComboBox>
                    </Grid>
                    
                    <!-- Liste des Membres -->
                    <ListView x:Name="lvMembers" Grid.Row="2" Background="White" 
                              BorderBrush="#E2E8F0" BorderThickness="1">
                        <ListView.Resources>
                            <Style TargetType="ListViewItem">
                                <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
                                <Setter Property="Padding" Value="0"/>
                                <Setter Property="Margin" Value="0"/>
                                <Style.Triggers>
                                    <Trigger Property="IsMouseOver" Value="True">
                                        <Setter Property="Background" Value="#F1F5F9"/>
                                    </Trigger>
                                    <Trigger Property="IsSelected" Value="True">
                                        <Setter Property="Background" Value="#EFF6FF"/>
                                    </Trigger>
                                </Style.Triggers>
                            </Style>
                        </ListView.Resources>
                        <ListView.View>
                            <GridView>
                                <GridViewColumn Header="" Width="50">
                                    <GridViewColumn.CellTemplate>
                                        <DataTemplate>
                                            <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" 
                                                      HorizontalAlignment="Center" VerticalAlignment="Center"/>
                                        </DataTemplate>
                                    </GridViewColumn.CellTemplate>
                                </GridViewColumn>
                                <GridViewColumn Header="Nom" Width="220">
                                    <GridViewColumn.CellTemplate>
                                        <DataTemplate>
                                            <TextBlock Text="{Binding Name}" FontWeight="Medium" 
                                                       Foreground="#1E293B" Padding="8,12"/>
                                        </DataTemplate>
                                    </GridViewColumn.CellTemplate>
                                </GridViewColumn>
                                <GridViewColumn Header="SamAccountName" Width="160">
                                    <GridViewColumn.CellTemplate>
                                        <DataTemplate>
                                            <TextBlock Text="{Binding SamAccountName}" Foreground="#64748B" 
                                                       FontSize="12" Padding="8,12"/>
                                        </DataTemplate>
                                    </GridViewColumn.CellTemplate>
                                </GridViewColumn>
                                <GridViewColumn Header="Type" Width="120">
                                    <GridViewColumn.CellTemplate>
                                        <DataTemplate>
                                            <Border Background="#DBEAFE" CornerRadius="5" Padding="8,4" Margin="4">
                                                <TextBlock Text="{Binding Type}" Foreground="#1E40AF" 
                                                           FontWeight="SemiBold" FontSize="11" HorizontalAlignment="Center"/>
                                            </Border>
                                        </DataTemplate>
                                    </GridViewColumn.CellTemplate>
                                </GridViewColumn>
                                <GridViewColumn Header="Email" Width="250">
                                    <GridViewColumn.CellTemplate>
                                        <DataTemplate>
                                            <TextBlock Text="{Binding Email}" Foreground="#64748B" 
                                                       FontSize="11" Padding="8,12"/>
                                        </DataTemplate>
                                    </GridViewColumn.CellTemplate>
                                </GridViewColumn>
                            </GridView>
                        </ListView.View>
                    </ListView>
                </Grid>
            </Border>
            <!-- PANNEAU DROIT - Journal d'Activite -->
            <Border Grid.Column="2" Style="{StaticResource CardPanel}" Margin="10,0,0,0">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>
                    
                    <Grid Grid.Row="0" Margin="0,0,0,15">
                        <TextBlock Text="Journal d'Activite" FontSize="18" FontWeight="Bold" 
                                   Foreground="#1E293B" VerticalAlignment="Center"/>
                        <Button x:Name="btnClearLog" Style="{StaticResource ModernButton}"
                                Content="🗑️ Effacer" Background="#EF4444" Foreground="White" 
                                HorizontalAlignment="Right" Padding="12,8"/>
                    </Grid>
                    
                    <Border Grid.Row="1" Background="#F8FAFC" CornerRadius="8" 
                            BorderBrush="#E2E8F0" BorderThickness="1">
                        <TextBox x:Name="txtLog" IsReadOnly="True" TextWrapping="Wrap"
                                 VerticalScrollBarVisibility="Auto" AcceptsReturn="True"
                                 Background="Transparent" Foreground="#374151" 
                                 FontFamily="Cascadia Code, Consolas, monospace" FontSize="11"
                                 BorderThickness="0" Padding="12"/>
                    </Border>
                </Grid>
            </Border>
        </Grid>
    </Grid>
</Window>
"@
# ============================================
# INTERFACE XAML - FENETRE CREATION GROUPE
# ============================================
[xml]$CreateGroupXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Creer un Nouveau Groupe AD" 
        Height="550" Width="500" 
        WindowStartupLocation="CenterOwner"
        Background="#F8FAFC"
        ResizeMode="NoResize">
    
    <Window.Resources>
        <Style x:Key="ModernButton" TargetType="Button">
            <Setter Property="Padding" Value="16,10"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}" 
                                CornerRadius="8" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        
        <Style x:Key="ModernTextBox" TargetType="TextBox">
            <Setter Property="Padding" Value="12,10"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="BorderBrush" Value="#E2E8F0"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Background" Value="White"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border Background="{TemplateBinding Background}" 
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="8">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="2"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <Border Background="White" CornerRadius="12" Margin="20" Padding="25"
            BorderBrush="#E2E8F0" BorderThickness="1">
        <StackPanel>
            <TextBlock Text="📁 Creer un Nouveau Groupe" FontSize="22" FontWeight="Bold" 
                       Foreground="#1E293B" Margin="0,0,0,25"/>
            
            <!-- Nom du groupe -->
            <TextBlock Text="Nom du Groupe *" FontWeight="SemiBold" Foreground="#374151" Margin="0,0,0,8"/>
            <TextBox x:Name="txtNewGroupName" Style="{StaticResource ModernTextBox}" Height="40"/>
            
            <!-- Description -->
            <TextBlock Text="Description" FontWeight="SemiBold" Foreground="#374151" Margin="0,20,0,8"/>
            <TextBox x:Name="txtDescription" Style="{StaticResource ModernTextBox}" Height="70" 
                     TextWrapping="Wrap" AcceptsReturn="True"/>
            
            <!-- Scope -->
            <TextBlock Text="Etendue (Scope) *" FontWeight="SemiBold" Foreground="#374151" Margin="0,20,0,8"/>
            <ComboBox x:Name="cmbScope" Height="40" FontSize="13" Padding="10,8" SelectedIndex="0">
                <ComboBoxItem Content="Global"/>
                <ComboBoxItem Content="DomainLocal"/>
                <ComboBoxItem Content="Universal"/>
            </ComboBox>
            
            <!-- Category -->
            <TextBlock Text="Categorie *" FontWeight="SemiBold" Foreground="#374151" Margin="0,20,0,8"/>
            <ComboBox x:Name="cmbCategory" Height="40" FontSize="13" Padding="10,8" SelectedIndex="0">
                <ComboBoxItem Content="Security"/>
                <ComboBoxItem Content="Distribution"/>
            </ComboBox>
            
            <!-- OU Path -->
            <TextBlock Text="Chemin OU (optionnel)" FontWeight="SemiBold" Foreground="#374151" Margin="0,20,0,8"/>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBox x:Name="txtOUPath" Grid.Column="0" Style="{StaticResource ModernTextBox}" Height="40"/>
                <Button x:Name="btnBrowseOU" Grid.Column="1" Style="{StaticResource ModernButton}"
                        Content="..." Background="#6366F1" Foreground="White" Width="50" Margin="10,0,0,0"/>
            </Grid>
            
            <!-- Boutons -->
            <Grid Margin="0,30,0,0">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                
                <Button x:Name="btnCancelCreate" Grid.Column="0" Style="{StaticResource ModernButton}"
                        Content="Annuler" Background="#94A3B8" Foreground="White" Height="45" Margin="0,0,10,0"/>
                <Button x:Name="btnConfirmCreate" Grid.Column="1" Style="{StaticResource ModernButton}"
                        Content="Creer le Groupe" Background="#7C3AED" Foreground="White" Height="45" Margin="10,0,0,0"/>
            </Grid>
        </StackPanel>
    </Border>
</Window>
"@
# ============================================
# INTERFACE XAML - FENETRE SELECTION GROUPES
# ============================================
[xml]$GroupSelectorXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Selectionner les Groupes" 
        Height="600" Width="700" 
        WindowStartupLocation="CenterOwner"
        Background="#F8FAFC">
    
    <Window.Resources>
        <Style x:Key="ModernButton" TargetType="Button">
            <Setter Property="Padding" Value="16,10"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="border" Background="{TemplateBinding Background}" 
                                CornerRadius="8" Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        
        <Style x:Key="ModernTextBox" TargetType="TextBox">
            <Setter Property="Padding" Value="12,10"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="BorderBrush" Value="#E2E8F0"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Background" Value="White"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border Background="{TemplateBinding Background}" 
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="8">
                            <ScrollViewer x:Name="PART_ContentHost" Margin="2"/>
                        </Border>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <Border Background="White" CornerRadius="12" Margin="20" Padding="25"
            BorderBrush="#E2E8F0" BorderThickness="1">
        <Grid>
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            
            <TextBlock x:Name="lblSelectorTitle" Grid.Row="0" Text="Selectionner les Groupes Cibles" 
                       FontSize="22" FontWeight="Bold" Foreground="#1E293B" Margin="0,0,0,10"/>
            <TextBlock x:Name="lblSelectorDesc" Grid.Row="1" Text="Choisissez les groupes auxquels ajouter les utilisateurs" 
                       FontSize="13" Foreground="#64748B" Margin="0,0,0,20"/>
            
            <!-- Recherche et boutons -->
            <Grid Grid.Row="2" Margin="0,0,0,15">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                
                <TextBox x:Name="txtSearchGroups" Grid.Column="0" Style="{StaticResource ModernTextBox}" 
                         Height="40" Margin="0,0,10,0"/>
                <Button x:Name="btnSelectAllGroups" Grid.Column="1" Style="{StaticResource ModernButton}"
                        Content="☑ Tous" Background="#6366F1" Foreground="White" Margin="0,0,8,0"/>
                <Button x:Name="btnDeselectAllGroups" Grid.Column="2" Style="{StaticResource ModernButton}"
                        Content="☐ Aucun" Background="#8B5CF6" Foreground="White"/>
            </Grid>
            
            <!-- Liste des groupes -->
            <ListView x:Name="lvGroups" Grid.Row="3" Background="White" 
                      BorderBrush="#E2E8F0" BorderThickness="1">
                <ListView.View>
                    <GridView>
                        <GridViewColumn Header="" Width="40">
                            <GridViewColumn.CellTemplate>
                                <DataTemplate>
                                    <CheckBox IsChecked="{Binding IsSelected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" 
                                              HorizontalAlignment="Center"/>
                                </DataTemplate>
                            </GridViewColumn.CellTemplate>
                        </GridViewColumn>
                        <GridViewColumn Header="Nom" Width="200">
                            <GridViewColumn.CellTemplate>
                                <DataTemplate>
                                    <TextBlock Text="{Binding Name}" FontWeight="Medium" Foreground="#1E293B"/>
                                </DataTemplate>
                            </GridViewColumn.CellTemplate>
                        </GridViewColumn>
                        <GridViewColumn Header="Scope" Width="100">
                            <GridViewColumn.CellTemplate>
                                <DataTemplate>
                                    <Border Background="#DBEAFE" CornerRadius="4" Padding="6,2">
                                        <TextBlock Text="{Binding Scope}" Foreground="#1E40AF" FontSize="11"/>
                                    </Border>
                                </DataTemplate>
                            </GridViewColumn.CellTemplate>
                        </GridViewColumn>
                        <GridViewColumn Header="Categorie" Width="100">
                            <GridViewColumn.CellTemplate>
                                <DataTemplate>
                                    <TextBlock Text="{Binding Category}" Foreground="#64748B" FontSize="11"/>
                                </DataTemplate>
                            </GridViewColumn.CellTemplate>
                        </GridViewColumn>
                        <GridViewColumn Header="Membres" Width="80">
                            <GridViewColumn.CellTemplate>
                                <DataTemplate>
                                    <TextBlock Text="{Binding MemberCount}" Foreground="#64748B" FontSize="11" HorizontalAlignment="Center"/>
                                </DataTemplate>
                            </GridViewColumn.CellTemplate>
                        </GridViewColumn>
                    </GridView>
                </ListView.View>
            </ListView>
            
            <TextBlock x:Name="lblGroupsSelected" Grid.Row="4" Text="0 groupe(s) selectionne(s)" 
                       Foreground="#64748B" FontSize="13" Margin="0,15,0,0"/>
            
            <!-- Boutons -->
            <Grid Grid.Row="5" Margin="0,20,0,0">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                
                <Button x:Name="btnCancelSelector" Grid.Column="0" Style="{StaticResource ModernButton}"
                        Content="Annuler" Background="#94A3B8" Foreground="White" Height="45" Margin="0,0,10,0"/>
                <Button x:Name="btnConfirmSelector" Grid.Column="1" Style="{StaticResource ModernButton}"
                        Content="Confirmer" Background="#2563EB" Foreground="White" Height="45" Margin="10,0,0,0"/>
            </Grid>
        </Grid>
    </Border>
</Window>
"@
# ============================================
# CHARGEMENT DE LA FENETRE PRINCIPALE
# ============================================
$reader = New-Object System.Xml.XmlNodeReader $MainXaml
$MainWindow = [Windows.Markup.XamlReader]::Load($reader)
# Recuperation des controles
$txtGroupName       = $MainWindow.FindName("txtGroupName")
$btnAuditGroup      = $MainWindow.FindName("btnAuditGroup")
$pbProgress         = $MainWindow.FindName("pbProgress")
$lblProgressText    = $MainWindow.FindName("lblProgressText")
$lblGroupName       = $MainWindow.FindName("lblGroupName")
$lblGroupInfo       = $MainWindow.FindName("lblGroupInfo")
$lblMemberCount     = $MainWindow.FindName("lblMemberCount")
$txtUsersToAdd      = $MainWindow.FindName("txtUsersToAdd")
$lblSelectedCount   = $MainWindow.FindName("lblSelectedCount")
$btnAddMembers      = $MainWindow.FindName("btnAddMembers")
$btnRemoveMembers   = $MainWindow.FindName("btnRemoveMembers")
$btnCreateGroup     = $MainWindow.FindName("btnCreateGroup")
$btnDeleteGroup     = $MainWindow.FindName("btnDeleteGroup")
$lblDisplayCount    = $MainWindow.FindName("lblDisplayCount")
$btnSelectAll       = $MainWindow.FindName("btnSelectAll")
$btnDeselectAll     = $MainWindow.FindName("btnDeselectAll")
$btnExportExcel     = $MainWindow.FindName("btnExportExcel")
$txtSearchMembers   = $MainWindow.FindName("txtSearchMembers")
$cmbFilterType      = $MainWindow.FindName("cmbFilterType")
$lvMembers          = $MainWindow.FindName("lvMembers")
$txtLog             = $MainWindow.FindName("txtLog")
$btnClearLog        = $MainWindow.FindName("btnClearLog")
$lblDomain          = $MainWindow.FindName("lblDomain")
$lblUser            = $MainWindow.FindName("lblUser")
# Variables globales
$script:AllMembers = [System.Collections.ObjectModel.ObservableCollection[MemberItem]]::new()
$script:CurrentGroup = $null
# ============================================
# FONCTIONS UTILITAIRES
# ============================================
function Write-Log {
    param(
        [string]$Message, 
        [ValidateSet("Info", "Success", "Error", "Warning")]
        [string]$Type = "Info"
    )
    
    $timestamp = Get-Date -Format "HH:mm:ss"
    $icon = switch ($Type) {
        "Success" { "✅" }
        "Error"   { "❌" }
        "Warning" { "⚠️" }
        default   { "ℹ️" }
    }
    
    $logEntry = "[$timestamp] $icon $Message`r`n"
    $txtLog.Dispatcher.Invoke([action]{
        $txtLog.AppendText($logEntry)
        $txtLog.ScrollToEnd()
    })
}
function Set-Progress {
    param([string]$Status, [bool]$Busy)
    
    $MainWindow.Dispatcher.Invoke([action]{
        if ($Busy) {
            $pbProgress.Visibility = "Visible"
            $pbProgress.IsIndeterminate = $true
            $lblProgressText.Text = $Status
        }
        else {
            $pbProgress.Visibility = "Collapsed"
            $pbProgress.IsIndeterminate = $false
            $lblProgressText.Text = ""
        }
    })
}
function Update-SelectionCount {
    $count = ($script:AllMembers | Where-Object { $_.IsSelected }).Count
    $lblSelectedCount.Text = "$count membre(s) selectionne(s)"
}
function Update-MembersListView {
    $filterType = $cmbFilterType.SelectedItem.Content
    $searchText = $txtSearchMembers.Text.ToLower().Trim()
    
    $filtered = $script:AllMembers
    
    # Filtre par type
    switch ($filterType) {
        "Utilisateurs" { $filtered = $filtered | Where-Object { $_.Type -eq "Utilisateur" } }
        "Groupes"      { $filtered = $filtered | Where-Object { $_.Type -eq "Groupe" } }
        "Ordinateurs"  { $filtered = $filtered | Where-Object { $_.Type -eq "Ordinateur" } }
    }
    
    # Filtre par recherche
    if (![string]::IsNullOrWhiteSpace($searchText)) {
        $filtered = $filtered | Where-Object { 
            $_.Name.ToLower().Contains($searchText) -or 
            $_.SamAccountName.ToLower().Contains($searchText) -or
            $_.Email.ToLower().Contains($searchText)
        }
    }
    
    $lvMembers.ItemsSource = $filtered
    $lblDisplayCount.Text = "$($filtered.Count)"
    Update-SelectionCount
}
# ============================================
# FONCTIONS AD
# ============================================
function Get-GroupMembers {
    param([string]$GroupName)
    
    $script:AllMembers.Clear()
    
    try {
        Write-Log "Recherche du groupe: $GroupName" "Info"
        Set-Progress "Recherche en cours..." $true
        
        $group = Get-ADGroup -Identity $GroupName -Properties Members, GroupScope, GroupCategory, Description -ErrorAction Stop
        $script:CurrentGroup = $group
        
        Write-Log "Groupe trouve: $($group.Name)" "Success"
        
        $lblGroupName.Text = $group.Name
        $lblGroupInfo.Text = "Scope: $($group.GroupScope) | Categorie: $($group.GroupCategory)"
        if ($group.Description) {
            $lblGroupInfo.Text += "`n$($group.Description)"
        }
        
        $memberCount = $group.Members.Count
        $lblMemberCount.Text = "$memberCount membres"
        
        if ($memberCount -eq 0) {
            Write-Log "Aucun membre dans ce groupe" "Warning"
            Set-Progress "" $false
            return
        }
        
        Write-Log "Recuperation de $memberCount membre(s)..." "Info"
        
        $count = 0
        foreach ($memberDN in $group.Members) {
            $count++
            
            if ($count % 20 -eq 0) {
                $percent = [math]::Round(($count / $memberCount) * 100)
                Set-Progress "Traitement: $count/$memberCount ($percent%)" $true
            }
            
            try {
                $member = Get-ADObject -Identity $memberDN -Properties Name, SamAccountName, mail, objectClass
                
                $memberItem = New-Object MemberItem
                $memberItem.Name = $member.Name
                $memberItem.SamAccountName = if ($member.SamAccountName) { $member.SamAccountName } else { "-" }
                $memberItem.Type = switch ($member.objectClass) {
                    "user"     { "Utilisateur" }
                    "group"    { "Groupe" }
                    "computer" { "Ordinateur" }
                    default    { $member.objectClass }
                }
                $memberItem.Email = if ($member.mail) { $member.mail } else { "-" }
                $memberItem.DN = $member.DistinguishedName
                $memberItem.IsSelected = $false
                
                $script:AllMembers.Add($memberItem)
            }
            catch {
                Write-Log "Membre ignore: $memberDN" "Warning"
            }
        }
        
        Write-Log "Audit termine: $($script:AllMembers.Count) membres recuperes" "Success"
        Update-MembersListView
    }
    catch {
        Write-Log "Erreur: $($_.Exception.Message)" "Error"
        $lblGroupName.Text = "Groupe non trouve"
        $lblGroupInfo.Text = ""
        $lblMemberCount.Text = "0 membres"
    }
    finally {
        Set-Progress "" $false
    }
}
function Get-ADGroupsList {
    param([string]$SearchFilter = "*")
    
    $groups = @()
    try {
        $adGroups = Get-ADGroup -Filter "Name -like '$SearchFilter'" -Properties GroupScope, GroupCategory, Description -ResultSetSize 100
        
        foreach ($g in $adGroups) {
            $memberCount = 0
            try {
                $memberCount = (Get-ADGroupMember -Identity $g.DistinguishedName -ErrorAction SilentlyContinue).Count
            } catch {}
            
            $item = New-Object GroupListItem
            $item.Name = $g.Name
            $item.DN = $g.DistinguishedName
            $item.Scope = $g.GroupScope.ToString()
            $item.Category = $g.GroupCategory.ToString()
            $item.MemberCount = $memberCount
            $item.Description = $g.Description
            $item.IsSelected = $false
            
            $groups += $item
        }
    }
    catch {
        Write-Log "Erreur lors de la recuperation des groupes: $($_.Exception.Message)" "Error"
    }
    
    return $groups
}
function Show-GroupSelector {
    param(
        [string]$Title,
        [string]$Description,
        [string]$ActionLabel,
        [string]$ActionColor = "#2563EB"
    )
    
    $reader = New-Object System.Xml.XmlNodeReader $GroupSelectorXaml
    $SelectorWindow = [Windows.Markup.XamlReader]::Load($reader)
    $SelectorWindow.Owner = $MainWindow
    
    $lblSelectorTitle   = $SelectorWindow.FindName("lblSelectorTitle")
    $lblSelectorDesc    = $SelectorWindow.FindName("lblSelectorDesc")
    $txtSearchGroups    = $SelectorWindow.FindName("txtSearchGroups")
    $btnSelectAllGroups = $SelectorWindow.FindName("btnSelectAllGroups")
    $btnDeselectAllGroups = $SelectorWindow.FindName("btnDeselectAllGroups")
    $lvGroups           = $SelectorWindow.FindName("lvGroups")
    $lblGroupsSelected  = $SelectorWindow.FindName("lblGroupsSelected")
    $btnCancelSelector  = $SelectorWindow.FindName("btnCancelSelector")
    $btnConfirmSelector = $SelectorWindow.FindName("btnConfirmSelector")
    
    $lblSelectorTitle.Text = $Title
    $lblSelectorDesc.Text = $Description
    $btnConfirmSelector.Content = $ActionLabel
    $btnConfirmSelector.Background = $ActionColor
    
    # Charger les groupes
    $allGroups = Get-ADGroupsList
    $lvGroups.ItemsSource = $allGroups
    
    # Mise a jour du compteur
    $updateCount = {
        $count = ($allGroups | Where-Object { $_.IsSelected }).Count
        $lblGroupsSelected.Text = "$count groupe(s) selectionne(s)"
    }
    
    $btnSelectAllGroups.Add_Click({
        foreach ($g in $allGroups) { $g.IsSelected = $true }
        $lvGroups.Items.Refresh()
        & $updateCount
    })
    
    $btnDeselectAllGroups.Add_Click({
        foreach ($g in $allGroups) { $g.IsSelected = $false }
        $lvGroups.Items.Refresh()
        & $updateCount
    })
    
    $txtSearchGroups.Add_TextChanged({
        $search = $txtSearchGroups.Text.ToLower()
        if ([string]::IsNullOrWhiteSpace($search)) {
            $lvGroups.ItemsSource = $allGroups
        }
        else {
            $lvGroups.ItemsSource = $allGroups | Where-Object { $_.Name.ToLower().Contains($search) }
        }
    })
    
    $script:SelectedGroups = $null
    
    $btnCancelSelector.Add_Click({
        $SelectorWindow.DialogResult = $false
        $SelectorWindow.Close()
    })
    
    $btnConfirmSelector.Add_Click({
        $script:SelectedGroups = $allGroups | Where-Object { $_.IsSelected }
        $SelectorWindow.DialogResult = $true
        $SelectorWindow.Close()
    })
    
    $result = $SelectorWindow.ShowDialog()
    
    if ($result) {
        return $script:SelectedGroups
    }
    return $null
}
# ============================================
# EVENEMENTS
# ============================================
# Initialisation
try {
    $domain = (Get-ADDomain).DNSRoot.ToUpper()
    $lblDomain.Text = $domain
    $lblUser.Text = "$env:USERDOMAIN\$env:USERNAME"
    Write-Log "Application demarree - Domaine: $domain" "Success"
}
catch {
    $lblDomain.Text = "Erreur connexion"
    Write-Log "Erreur connexion au domaine: $($_.Exception.Message)" "Error"
}
# Audit Groupe
$btnAuditGroup.Add_Click({
    $groupName = $txtGroupName.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($groupName)) {
        Write-Log "Veuillez entrer un nom de groupe" "Warning"
        [System.Windows.MessageBox]::Show("Veuillez entrer un nom de groupe", "Attention", "OK", "Warning")
        return
    }
    
    Get-GroupMembers -GroupName $groupName
})
# Recherche membres
$txtSearchMembers.Add_TextChanged({ Update-MembersListView })
$cmbFilterType.Add_SelectionChanged({ Update-MembersListView })
# Selection
$btnSelectAll.Add_Click({
    foreach ($member in $script:AllMembers) {
        $member.IsSelected = $true
    }
    $lvMembers.Items.Refresh()
    Update-SelectionCount
})
$btnDeselectAll.Add_Click({
    foreach ($member in $script:AllMembers) {
        $member.IsSelected = $false
    }
    $lvMembers.Items.Refresh()
    Update-SelectionCount
})
# Export Excel
$btnExportExcel.Add_Click({
    if ($script:AllMembers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Aucun membre a exporter", "Information", "OK", "Information")
        return
    }
    
    $saveDialog = New-Object Microsoft.Win32.SaveFileDialog
    $saveDialog.Filter = "Fichiers CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*"
    $saveDialog.FileName = "membres_$($txtGroupName.Text)_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    
    if ($saveDialog.ShowDialog()) {
        try {
            $script:AllMembers | Select-Object Name, SamAccountName, Type, Email | 
                Export-Csv -Path $saveDialog.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            
            Write-Log "Export reussi: $($saveDialog.FileName)" "Success"
            [System.Windows.MessageBox]::Show("Export reussi!`n`nFichier: $($saveDialog.FileName)", "Succes", "OK", "Information")
        }
        catch {
            Write-Log "Erreur export: $($_.Exception.Message)" "Error"
            [System.Windows.MessageBox]::Show("Erreur: $($_.Exception.Message)", "Erreur", "OK", "Error")
        }
    }
})
# Ajouter aux groupes
$btnAddMembers.Add_Click({
    $usersRaw = $txtUsersToAdd.Text.Trim()
    
    if ([string]::IsNullOrWhiteSpace($usersRaw)) {
        Write-Log "Veuillez entrer des utilisateurs a ajouter" "Warning"
        [System.Windows.MessageBox]::Show("Veuillez entrer des utilisateurs a ajouter", "Attention", "OK", "Warning")
        return
    }
    
    $users = $usersRaw -split ";" | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    
    $selectedGroups = Show-GroupSelector -Title "Ajouter aux Groupes" -Description "Selectionnez les groupes cibles pour l'ajout des $($users.Count) utilisateur(s)" -ActionLabel "Ajouter aux Groupes" -ActionColor "#16A34A"
    
    if ($selectedGroups -and $selectedGroups.Count -gt 0) {
        Write-Log "Debut ajout de $($users.Count) utilisateur(s) a $($selectedGroups.Count) groupe(s)" "Info"
        
        foreach ($group in $selectedGroups) {
            foreach ($user in $users) {
                try {
                    $adUser = $null
                    if ($user -notlike "*@*") {
                        $adUser = Get-ADObject -Filter "SamAccountName -eq '$user'" -ErrorAction SilentlyContinue
                    }
                    if (-not $adUser) {
                        $adUser = Get-ADUser -Filter "mail -eq '$user'" -ErrorAction SilentlyContinue
                    }
                    
                    if (-not $adUser) {
                        Write-Log "Utilisateur introuvable: $user" "Error"
                        continue
                    }
                    
                    Add-ADGroupMember -Identity $group.DN -Members $adUser.DistinguishedName -ErrorAction Stop
                    Write-Log "$user ajoute a $($group.Name)" "Success"
                }
                catch {
                    if ($_.Exception.Message -like "*already a member*" -or $_.Exception.Message -like "*deja membre*") {
                        Write-Log "$user deja membre de $($group.Name)" "Warning"
                    }
                    else {
                        Write-Log "Erreur ajout $user a $($group.Name): $($_.Exception.Message)" "Error"
                    }
                }
            }
        }
        
        Write-Log "Operation d'ajout terminee" "Success"
        $txtUsersToAdd.Text = ""
        
        # Rafraichir si le groupe actuel est dans la liste
        if ($script:CurrentGroup -and ($selectedGroups | Where-Object { $_.Name -eq $script:CurrentGroup.Name })) {
            Get-GroupMembers -GroupName $script:CurrentGroup.Name
        }
    }
})
# Retirer des groupes
$btnRemoveMembers.Add_Click({
    $selectedMembers = $script:AllMembers | Where-Object { $_.IsSelected }
    
    if ($selectedMembers.Count -eq 0) {
        Write-Log "Veuillez selectionner des membres a retirer" "Warning"
        [System.Windows.MessageBox]::Show("Veuillez selectionner des membres a retirer", "Attention", "OK", "Warning")
        return
    }
    
    $selectedGroups = Show-GroupSelector -Title "Retirer des Groupes" -Description "Selectionnez les groupes desquels retirer les $($selectedMembers.Count) membre(s)" -ActionLabel "Retirer des Groupes" -ActionColor "#DC2626"
    
    if ($selectedGroups -and $selectedGroups.Count -gt 0) {
        $confirm = [System.Windows.MessageBox]::Show(
            "Voulez-vous vraiment retirer $($selectedMembers.Count) membre(s) de $($selectedGroups.Count) groupe(s)?",
            "Confirmation",
            "YesNo",
            "Warning"
        )
        
        if ($confirm -eq "Yes") {
            Write-Log "Debut retrait de $($selectedMembers.Count) membre(s) de $($selectedGroups.Count) groupe(s)" "Info"
            
            foreach ($group in $selectedGroups) {
                foreach ($member in $selectedMembers) {
                    try {
                        Remove-ADGroupMember -Identity $group.DN -Members $member.DN -Confirm:$false -ErrorAction Stop
                        Write-Log "$($member.Name) retire de $($group.Name)" "Success"
                    }
                    catch {
                        Write-Log "Erreur retrait $($member.Name) de $($group.Name): $($_.Exception.Message)" "Error"
                    }
                }
            }
            
            Write-Log "Operation de retrait terminee" "Success"
            
            # Rafraichir
            if ($script:CurrentGroup) {
                Get-GroupMembers -GroupName $script:CurrentGroup.Name
            }
        }
    }
})
# Creer un groupe
$btnCreateGroup.Add_Click({
    $reader = New-Object System.Xml.XmlNodeReader $CreateGroupXaml
    $CreateWindow = [Windows.Markup.XamlReader]::Load($reader)
    $CreateWindow.Owner = $MainWindow
    
    $txtNewGroupName  = $CreateWindow.FindName("txtNewGroupName")
    $txtDescription   = $CreateWindow.FindName("txtDescription")
    $cmbScope         = $CreateWindow.FindName("cmbScope")
    $cmbCategory      = $CreateWindow.FindName("cmbCategory")
    $txtOUPath        = $CreateWindow.FindName("txtOUPath")
    $btnBrowseOU      = $CreateWindow.FindName("btnBrowseOU")
    $btnCancelCreate  = $CreateWindow.FindName("btnCancelCreate")
    $btnConfirmCreate = $CreateWindow.FindName("btnConfirmCreate")
    
    # OU par defaut
    try {
        $defaultOU = (Get-ADDomain).UsersContainer
        $txtOUPath.Text = $defaultOU
    } catch {}
    
    $btnBrowseOU.Add_Click({
        # Dialogue simple pour entrer l'OU
        $ouInput = [Microsoft.VisualBasic.Interaction]::InputBox(
            "Entrez le chemin de l'OU (ex: OU=Groups,DC=contoso,DC=com)",
            "Chemin OU",
            $txtOUPath.Text
        )
        if ($ouInput) {
            $txtOUPath.Text = $ouInput
        }
    })
    
    $btnCancelCreate.Add_Click({
        $CreateWindow.Close()
    })
    
    $btnConfirmCreate.Add_Click({
        $groupName = $txtNewGroupName.Text.Trim()
        
        if ([string]::IsNullOrWhiteSpace($groupName)) {
            [System.Windows.MessageBox]::Show("Le nom du groupe est obligatoire", "Erreur", "OK", "Warning")
            return
        }
        
        $scope = $cmbScope.SelectedItem.Content
        $category = $cmbCategory.SelectedItem.Content
        $description = $txtDescription.Text.Trim()
        $ouPath = $txtOUPath.Text.Trim()
        
        try {
            $params = @{
                Name = $groupName
                GroupScope = $scope
                GroupCategory = $category
                Path = $ouPath
            }
            
            if ($description) {
                $params.Description = $description
            }
            
            New-ADGroup @params -ErrorAction Stop
            
            Write-Log "Groupe cree: $groupName (Scope: $scope, Categorie: $category)" "Success"
            [System.Windows.MessageBox]::Show("Groupe '$groupName' cree avec succes!", "Succes", "OK", "Information")
            $CreateWindow.Close()
        }
        catch {
            Write-Log "Erreur creation groupe: $($_.Exception.Message)" "Error"
            [System.Windows.MessageBox]::Show("Erreur: $($_.Exception.Message)", "Erreur", "OK", "Error")
        }
    })
    
    $CreateWindow.ShowDialog()
})
# Supprimer le groupe
$btnDeleteGroup.Add_Click({
    if (-not $script:CurrentGroup) {
        Write-Log "Aucun groupe selectionne pour la suppression" "Warning"
        [System.Windows.MessageBox]::Show("Veuillez d'abord auditer un groupe", "Attention", "OK", "Warning")
        return
    }
    
    $groupName = $script:CurrentGroup.Name
    
    $confirm = [System.Windows.MessageBox]::Show(
        "ATTENTION!`n`nVoulez-vous vraiment supprimer le groupe '$groupName'?`n`nCette action est IRREVERSIBLE!",
        "Confirmation Suppression",
        "YesNo",
        "Warning"
    )
    
    if ($confirm -eq "Yes") {
        $confirmAgain = [System.Windows.MessageBox]::Show(
            "Etes-vous ABSOLUMENT sur de vouloir supprimer '$groupName'?",
            "Derniere Confirmation",
            "YesNo",
            "Error"
        )
        
        if ($confirmAgain -eq "Yes") {
            try {
                Remove-ADGroup -Identity $script:CurrentGroup.DistinguishedName -Confirm:$false -ErrorAction Stop
                Write-Log "Groupe supprime: $groupName" "Success"
                [System.Windows.MessageBox]::Show("Groupe '$groupName' supprime avec succes!", "Succes", "OK", "Information")
                
                # Reset
                $script:CurrentGroup = $null
                $script:AllMembers.Clear()
                $lvMembers.ItemsSource = $null
                $lblGroupName.Text = "Aucun groupe selectionne"
                $lblGroupInfo.Text = ""
                $lblMemberCount.Text = "0 membres"
                $txtGroupName.Text = ""
            }
            catch {
                Write-Log "Erreur suppression: $($_.Exception.Message)" "Error"
                [System.Windows.MessageBox]::Show("Erreur: $($_.Exception.Message)", "Erreur", "OK", "Error")
            }
        }
    }
})
# Effacer le journal
$btnClearLog.Add_Click({
    $txtLog.Text = ""
    Write-Log "Journal efface" "Info"
})
# Gestion de la touche Entree
$txtGroupName.Add_KeyDown({
    param($sender, $e)
    if ($e.Key -eq "Return") {
        $btnAuditGroup.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
    }
})
# ============================================
# LANCEMENT DE L'APPLICATION
# ============================================
Add-Type -AssemblyName Microsoft.VisualBasic
$MainWindow.ShowDialog() | Out-Null