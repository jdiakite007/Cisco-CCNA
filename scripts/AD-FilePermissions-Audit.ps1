#Requires -Version 5.1
<#
.SYNOPSIS
    Audit ACL NTFS avec interface graphique WPF.
.NOTES
    Requiert : Module ImportExcel, RSAT (Active Directory)
    Usage    : powershell.exe -ExecutionPolicy Bypass -File Audit_ACL_WPF.ps1
#>

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

# =============================
# XAML
# NOTE: On utilise @'...'@ (verbatim) pour eviter toute interpolation.
#       Pas de caracteres speciaux (&, <, >) dans les valeurs d attributs.
#       Pas de LetterSpacing ni de Spacing (non supportes en WPF natif).
# =============================
[xml]$XAML = @'
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="Audit ACL NTFS v7 - Hybride"
    Height="860" Width="1120"
    MinHeight="600" MinWidth="800"
    WindowStartupLocation="CenterScreen"
    Background="#0F1117">

    <Window.Resources>

        <Style x:Key="InputStyle" TargetType="TextBox">
            <Setter Property="Background"       Value="#2A2F45"/>
            <Setter Property="Foreground"       Value="#E8ECF4"/>
            <Setter Property="BorderBrush"      Value="#2E3450"/>
            <Setter Property="BorderThickness"  Value="1"/>
            <Setter Property="Padding"          Value="8,6"/>
            <Setter Property="FontSize"         Value="12"/>
            <Setter Property="FontFamily"       Value="Segoe UI"/>
            <Setter Property="CaretBrush"       Value="#4A90D9"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="5">
                            <ScrollViewer x:Name="PART_ContentHost"
                                          Margin="{TemplateBinding Padding}"
                                          VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsFocused" Value="True">
                                <Setter Property="BorderBrush" Value="#4A90D9"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="BtnBase" TargetType="Button">
            <Setter Property="Foreground"       Value="White"/>
            <Setter Property="BorderThickness"  Value="0"/>
            <Setter Property="FontSize"         Value="12"/>
            <Setter Property="FontFamily"       Value="Segoe UI"/>
            <Setter Property="FontWeight"       Value="SemiBold"/>
            <Setter Property="Cursor"           Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="bd"
                                Background="{TemplateBinding Background}"
                                CornerRadius="6"
                                Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="bd" Property="Opacity" Value="0.82"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="bd" Property="Opacity" Value="0.65"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="bd" Property="Opacity" Value="0.35"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="BtnBlue"  BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#4A90D9"/>
        </Style>
        <Style x:Key="BtnRed"   BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#C0392B"/>
        </Style>
        <Style x:Key="BtnGreen" BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#27AE60"/>
            <Setter Property="Foreground" Value="#0F1117"/>
        </Style>
        <Style x:Key="BtnGray"  BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#21253A"/>
            <Setter Property="Foreground" Value="#E8ECF4"/>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="#E8ECF4"/>
            <Setter Property="FontSize"   Value="12"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
        </Style>

        <Style TargetType="DataGrid">
            <Setter Property="Background"               Value="#1A1D27"/>
            <Setter Property="Foreground"               Value="#E8ECF4"/>
            <Setter Property="BorderBrush"              Value="#2E3450"/>
            <Setter Property="BorderThickness"          Value="0"/>
            <Setter Property="RowBackground"            Value="#1A1D27"/>
            <Setter Property="AlternatingRowBackground" Value="#21253A"/>
            <Setter Property="GridLinesVisibility"      Value="Horizontal"/>
            <Setter Property="HorizontalGridLinesBrush" Value="#2E3450"/>
            <Setter Property="FontSize"                 Value="12"/>
            <Setter Property="FontFamily"               Value="Segoe UI"/>
            <Setter Property="SelectionMode"            Value="Single"/>
            <Setter Property="CanUserAddRows"           Value="False"/>
            <Setter Property="CanUserDeleteRows"        Value="False"/>
            <Setter Property="IsReadOnly"               Value="True"/>
            <Setter Property="AutoGenerateColumns"      Value="False"/>
            <Setter Property="ColumnHeaderHeight"       Value="32"/>
            <Setter Property="RowHeight"                Value="28"/>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background"       Value="#21253A"/>
            <Setter Property="Foreground"       Value="#7A8099"/>
            <Setter Property="FontWeight"       Value="SemiBold"/>
            <Setter Property="FontSize"         Value="11"/>
            <Setter Property="Padding"          Value="10,0"/>
            <Setter Property="BorderBrush"      Value="#2E3450"/>
            <Setter Property="BorderThickness"  Value="0,0,1,1"/>
        </Style>

        <Style TargetType="DataGridRow">
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="#2E3450"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="#1E3A5F"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="DataGridCell">
            <Setter Property="Padding"         Value="10,4"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Foreground"      Value="#E8ECF4"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="Transparent"/>
                    <Setter Property="Foreground" Value="White"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="ProgressBar">
            <Setter Property="Background"      Value="#21253A"/>
            <Setter Property="Foreground"      Value="#4A90D9"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Height"          Value="6"/>
        </Style>

    </Window.Resources>

    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="52"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="32"/>
        </Grid.RowDefinitions>

        <!-- HEADER -->
        <Border Grid.Row="0" Background="#1A1D27"
                BorderBrush="#2E3450" BorderThickness="0,0,0,1">
            <Grid Margin="16,0">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>

                <StackPanel Grid.Column="0" Orientation="Horizontal" VerticalAlignment="Center">
                    <Border Width="30" Height="30" CornerRadius="6"
                            Background="#4A90D9" Margin="0,0,10,0">
                        <TextBlock Text="ACL" FontSize="9" FontWeight="Bold"
                                   Foreground="White" FontFamily="Consolas"
                                   HorizontalAlignment="Center" VerticalAlignment="Center"/>
                    </Border>
                    <StackPanel VerticalAlignment="Center">
                        <TextBlock Text="Audit ACL NTFS" Foreground="#E8ECF4"
                                   FontSize="14" FontWeight="Bold" FontFamily="Segoe UI"/>
                        <TextBlock Text="Analyseur de permissions Active Directory"
                                   Foreground="#7A8099" FontSize="10" FontFamily="Segoe UI"/>
                    </StackPanel>
                </StackPanel>

                <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
                    <Border CornerRadius="4" Padding="10,3" Background="#21253A" Margin="0,0,6,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Dossiers: " Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"/>
                            <TextBlock x:Name="BadgeFolders" Text="--" Foreground="#4A90D9"
                                       FontSize="11" FontWeight="Bold" FontFamily="Segoe UI"/>
                        </StackPanel>
                    </Border>
                    <Border CornerRadius="4" Padding="10,3" Background="#21253A" Margin="0,0,6,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Groupes: " Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"/>
                            <TextBlock x:Name="BadgeGroups" Text="--" Foreground="#F5A623"
                                       FontSize="11" FontWeight="Bold" FontFamily="Segoe UI"/>
                        </StackPanel>
                    </Border>
                    <Border CornerRadius="4" Padding="10,3" Background="#21253A" Margin="0,0,6,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Utilisateurs: " Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"/>
                            <TextBlock x:Name="BadgeUsers" Text="--" Foreground="#27AE60"
                                       FontSize="11" FontWeight="Bold" FontFamily="Segoe UI"/>
                        </StackPanel>
                    </Border>
                    <Border CornerRadius="4" Padding="10,3" Background="#21253A">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Entrees: " Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"/>
                            <TextBlock x:Name="BadgeEntries" Text="--" Foreground="#E8ECF4"
                                       FontSize="11" FontWeight="Bold" FontFamily="Segoe UI"/>
                        </StackPanel>
                    </Border>
                </StackPanel>
            </Grid>
        </Border>

        <!-- CONTENT -->
        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="290"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>

            <!-- PANEL CONFIG -->
            <Border Grid.Column="0" Background="#1A1D27"
                    BorderBrush="#2E3450" BorderThickness="0,0,1,0">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel Margin="14">

                        <TextBlock Text="CONFIGURATION" Foreground="#7A8099"
                                   FontSize="10" FontWeight="SemiBold" FontFamily="Segoe UI"
                                   Margin="0,8,0,10"/>

                        <!-- Parametres chemins -->
                        <Border Background="#21253A" CornerRadius="7" Padding="12" Margin="0,0,0,10">
                            <StackPanel>
                                <TextBlock Text="Dossier racine" Foreground="#7A8099"
                                           FontSize="11" FontWeight="SemiBold" FontFamily="Segoe UI"
                                           Margin="0,0,0,4"/>
                                <Grid>
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="38"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBox x:Name="TxtRootPath" Grid.Column="0"
                                             Style="{StaticResource InputStyle}" Margin="0,0,6,0"/>
                                    <Button x:Name="BtnBrowse" Grid.Column="1"
                                            Style="{StaticResource BtnGray}"
                                            Content="..." Padding="0,6" FontSize="14"/>
                                </Grid>

                                <TextBlock Text="Prefixe domaine" Foreground="#7A8099"
                                           FontSize="11" FontWeight="SemiBold" FontFamily="Segoe UI"
                                           Margin="0,10,0,4"/>
                                <TextBox x:Name="TxtDomainPrefix" Style="{StaticResource InputStyle}"
                                         Text="DOMAINE\"/>

                                <TextBlock Text="Fichier Excel de sortie" Foreground="#7A8099"
                                           FontSize="11" FontWeight="SemiBold" FontFamily="Segoe UI"
                                           Margin="0,10,0,4"/>
                                <Grid>
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="38"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBox x:Name="TxtOutputExcel" Grid.Column="0"
                                             Style="{StaticResource InputStyle}"
                                             Text="C:\temp\Audit_ACL.xlsx" Margin="0,0,6,0"/>
                                    <Button x:Name="BtnBrowseExcel" Grid.Column="1"
                                            Style="{StaticResource BtnGray}"
                                            Content="..." Padding="0,6" FontSize="14"/>
                                </Grid>
                            </StackPanel>
                        </Border>

                        <!-- Options -->
                        <Border Background="#21253A" CornerRadius="7" Padding="12" Margin="0,0,0,10">
                            <StackPanel>
                                <TextBlock Text="Options" Foreground="#7A8099"
                                           FontSize="11" FontWeight="SemiBold" FontFamily="Segoe UI"
                                           Margin="0,0,0,8"/>
                                <CheckBox x:Name="ChkRecursive"
                                          Content="Analyse recursive des sous-dossiers"
                                          IsChecked="True" Margin="0,0,0,6"/>
                                <CheckBox x:Name="ChkSkipBuiltin"
                                          Content="Ignorer comptes systemes (BUILTIN)"
                                          IsChecked="True" Margin="0,0,0,6"/>
                                <CheckBox x:Name="ChkInheritance"
                                          Content="Inclure les droits herites"
                                          IsChecked="True" Margin="0,0,0,6"/>

                                <TextBlock Text="Profondeur d analyse" Foreground="#7A8099"
                                           FontSize="10" Margin="0,6,0,3"/>
                                <ComboBox x:Name="CmbDepth" Height="28" Margin="0,0,0,6">
                                    <ComboBoxItem>N0 (racine seule)</ComboBoxItem>
                                    <ComboBoxItem>N1 (+1 niveau)</ComboBoxItem>
                                    <ComboBoxItem>N2 (+2 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N3 (+3 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N4 (+4 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N5 (+5 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N6 (+6 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N7 (+7 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N8 (+8 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N9 (+9 niveaux)</ComboBoxItem>
                                    <ComboBoxItem>N10 (+10 niveaux)</ComboBoxItem>
                                </ComboBox>

                                <TextBlock Text="Serveur AD / GC (optionnel)" Foreground="#7A8099"
                                           FontSize="10" Margin="0,4,0,3"/>
                                <TextBox x:Name="TxtServer" Style="{StaticResource InputStyle}"
                                         Text="" Margin="0,0,0,6"/>

                                <TextBlock Text="Comptes a conserver" Foreground="#7A8099"
                                           FontSize="10" Margin="0,4,0,3"/>
                                <ComboBox x:Name="CmbUserScope" Height="28" Margin="0,0,0,6">
                                    <ComboBoxItem>Utilisateurs ordinaires</ComboBoxItem>
                                    <ComboBoxItem>Ordinaires + techniques</ComboBoxItem>
                                    <ComboBoxItem>Tous les comptes</ComboBoxItem>
                                </ComboBox>
                                <TextBlock Text="Ordinaire = adminCount&lt;&gt;1 + conventions adm/svc/sa/gmsa"
                                           Foreground="#7A8099" FontSize="9" TextWrapping="Wrap" Margin="0,0,0,6"/>

                                <CheckBox x:Name="ChkOpenExcel"
                                          Content="Ouvrir Excel apres export"
                                          IsChecked="True"/>
                            </StackPanel>
                        </Border>

                        <!-- Boutons -->
                        <Button x:Name="BtnStart"  Style="{StaticResource BtnBlue}"
                                Content="Lancer l audit" Padding="0,11"
                                FontSize="13" Margin="0,0,0,6"/>
                        <Button x:Name="BtnStop"   Style="{StaticResource BtnRed}"
                                Content="Arreter" Padding="0,9"
                                Margin="0,0,0,6" IsEnabled="False"/>
                        <Button x:Name="BtnExport" Style="{StaticResource BtnGreen}"
                                Content="Exporter Excel" Padding="0,9"
                                Margin="0,0,0,6" IsEnabled="False"/>
                        <Button x:Name="BtnClear"  Style="{StaticResource BtnGray}"
                                Content="Effacer les resultats" Padding="0,8"
                                Margin="0,0,0,14"/>

                        <!-- Progression -->
                        <TextBlock x:Name="TxtProgressLabel" Text="En attente..."
                                   Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"
                                   Margin="0,0,0,5"/>
                        <ProgressBar x:Name="ProgressBar" Value="0" Maximum="100"/>
                        <TextBlock x:Name="TxtProgressDetail" Text=""
                                   Foreground="#7A8099" FontSize="10" FontFamily="Segoe UI"
                                   TextWrapping="Wrap" Margin="0,4,0,0"/>

                        <!-- Chrono -->
                        <Border Background="#21253A" CornerRadius="6" Padding="10,8" Margin="0,12,0,0">
                            <Grid>
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="*"/>
                                </Grid.ColumnDefinitions>
                                <StackPanel Grid.Column="0">
                                    <TextBlock Text="DUREE" Foreground="#7A8099"
                                               FontSize="9" FontWeight="SemiBold" FontFamily="Segoe UI"
                                               Margin="0,0,0,2"/>
                                    <TextBlock x:Name="TxtElapsed" Text="00:00:00"
                                               Foreground="#4A90D9" FontSize="15"
                                               FontWeight="Bold" FontFamily="Consolas"/>
                                </StackPanel>
                                <StackPanel Grid.Column="1">
                                    <TextBlock Text="VITESSE" Foreground="#7A8099"
                                               FontSize="9" FontWeight="SemiBold" FontFamily="Segoe UI"
                                               Margin="0,0,0,2"/>
                                    <TextBlock x:Name="TxtSpeed" Text="-- /s"
                                               Foreground="#F5A623" FontSize="15"
                                               FontWeight="Bold" FontFamily="Consolas"/>
                                </StackPanel>
                            </Grid>
                        </Border>

                    </StackPanel>
                </ScrollViewer>
            </Border>

            <!-- PANEL RESULTATS -->
            <Grid Grid.Column="1">
                <Grid.RowDefinitions>
                    <RowDefinition Height="52"/>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="110"/>
                </Grid.RowDefinitions>

                <!-- Filtres -->
                <Border Grid.Row="0" Background="#1A1D27"
                        BorderBrush="#2E3450" BorderThickness="0,0,0,1" Padding="10,8">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="80"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0" Margin="0,0,6,0">
                            <TextBlock Text="DOSSIER" Foreground="#7A8099"
                                       FontSize="9" FontWeight="SemiBold" FontFamily="Segoe UI"
                                       Margin="0,0,0,3"/>
                            <TextBox x:Name="FilterFolder" Style="{StaticResource InputStyle}"
                                     FontSize="11" Padding="6,5"/>
                        </StackPanel>
                        <StackPanel Grid.Column="1" Margin="0,0,6,0">
                            <TextBlock Text="GROUPE" Foreground="#7A8099"
                                       FontSize="9" FontWeight="SemiBold" FontFamily="Segoe UI"
                                       Margin="0,0,0,3"/>
                            <TextBox x:Name="FilterGroup" Style="{StaticResource InputStyle}"
                                     FontSize="11" Padding="6,5"/>
                        </StackPanel>
                        <StackPanel Grid.Column="2" Margin="0,0,6,0">
                            <TextBlock Text="UTILISATEUR" Foreground="#7A8099"
                                       FontSize="9" FontWeight="SemiBold" FontFamily="Segoe UI"
                                       Margin="0,0,0,3"/>
                            <TextBox x:Name="FilterUser" Style="{StaticResource InputStyle}"
                                     FontSize="11" Padding="6,5"/>
                        </StackPanel>
                        <Button x:Name="BtnResetFilters" Grid.Column="3"
                                Style="{StaticResource BtnGray}"
                                Content="Reset" FontSize="11"
                                VerticalAlignment="Bottom" Height="28"/>
                    </Grid>
                </Border>

                <!-- DataGrid -->
                <DataGrid x:Name="DgResults" Grid.Row="1"
                          VerticalScrollBarVisibility="Auto"
                          HorizontalScrollBarVisibility="Auto">
                    <DataGrid.Columns>
                        <DataGridTextColumn Header="Dossier"
                                            Binding="{Binding Dossier}" Width="280"/>
                        <DataGridTextColumn Header="Nom complet"
                                            Binding="{Binding NomComplet}" Width="180"/>
                        <DataGridTextColumn Header="Acces via"
                                            Binding="{Binding AccesVia}" Width="180"/>
                        <DataGridTextColumn Header="Lecture"
                                            Binding="{Binding Lecture}" Width="75"/>
                        <DataGridTextColumn Header="Ecriture"
                                            Binding="{Binding Ecriture}" Width="80"/>
                        <DataGridTextColumn Header="Modification"
                                            Binding="{Binding Modification}" Width="105"/>
                        <DataGridTextColumn Header="Suppression"
                                            Binding="{Binding Suppression}" Width="100"/>
                        <DataGridTextColumn Header="Controle total"
                                            Binding="{Binding ControleTotal}" Width="105"/>
                        <DataGridTextColumn Header="Deny"
                                            Binding="{Binding DenyDetecte}" Width="70"/>
                    </DataGrid.Columns>
                </DataGrid>

                <!-- Journal -->
                <Border Grid.Row="2" Background="#0A0D14"
                        BorderBrush="#2E3450" BorderThickness="0,1,0,0">
                    <Grid>
                        <Grid.RowDefinitions>
                            <RowDefinition Height="22"/>
                            <RowDefinition Height="*"/>
                        </Grid.RowDefinitions>
                        <Border Grid.Row="0" Background="#1A1D27" Padding="10,0">
                            <Grid>
                                <TextBlock Text="JOURNAL" VerticalAlignment="Center"
                                           Foreground="#7A8099" FontSize="10"
                                           FontWeight="SemiBold" FontFamily="Segoe UI"/>
                                <Button x:Name="BtnClearLog" HorizontalAlignment="Right"
                                        Style="{StaticResource BtnGray}"
                                        Content="Effacer" Padding="8,1" FontSize="10" Height="18"/>
                            </Grid>
                        </Border>
                        <ScrollViewer Grid.Row="1" x:Name="LogScroller"
                                      VerticalScrollBarVisibility="Auto"
                                      HorizontalScrollBarVisibility="Auto">
                            <TextBlock x:Name="TxtLog" Margin="10,4"
                                       FontFamily="Consolas" FontSize="11"
                                       Foreground="#7A8099" TextWrapping="NoWrap"/>
                        </ScrollViewer>
                    </Grid>
                </Border>

            </Grid>
        </Grid>

        <!-- STATUS BAR -->
        <Border Grid.Row="2" Background="#1A1D27"
                BorderBrush="#2E3450" BorderThickness="0,1,0,0">
            <Grid Margin="14,0">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock x:Name="TxtStatus" Grid.Column="0" VerticalAlignment="Center"
                           Foreground="#7A8099" FontSize="11" FontFamily="Segoe UI"
                           Text="Pret - Configurez le chemin racine et lancez l audit."/>
                <TextBlock Grid.Column="1" VerticalAlignment="Center"
                           Foreground="#3A3F55" FontSize="10" FontFamily="Segoe UI"
                           Text="Audit ACL NTFS v7 - Hybride"/>
            </Grid>
        </Border>

    </Grid>
</Window>
'@

# =============================
# Chargement XAML
# =============================
try {
    $reader = New-Object System.Xml.XmlNodeReader $XAML
    $Window = [Windows.Markup.XamlReader]::Load($reader)
} catch {
    [System.Windows.MessageBox]::Show(
        "Erreur chargement XAML :`n`n$($_.Exception.Message)",
        "Erreur critique", "OK", "Error")
    exit 1
}


# Recuperation des controles
$TxtRootPath       = $Window.FindName("TxtRootPath")
$TxtDomainPrefix   = $Window.FindName("TxtDomainPrefix")
$TxtOutputExcel    = $Window.FindName("TxtOutputExcel")
$ChkRecursive      = $Window.FindName("ChkRecursive")
$ChkSkipBuiltin    = $Window.FindName("ChkSkipBuiltin")
$ChkInheritance    = $Window.FindName("ChkInheritance")
$ChkOpenExcel      = $Window.FindName("ChkOpenExcel")
$CmbDepth          = $Window.FindName("CmbDepth")
$TxtServer         = $Window.FindName("TxtServer")
$CmbUserScope      = $Window.FindName("CmbUserScope")
$BtnBrowse         = $Window.FindName("BtnBrowse")
$BtnBrowseExcel    = $Window.FindName("BtnBrowseExcel")
$BtnStart          = $Window.FindName("BtnStart")
$BtnStop           = $Window.FindName("BtnStop")
$BtnExport         = $Window.FindName("BtnExport")
$BtnClear          = $Window.FindName("BtnClear")
$BtnClearLog       = $Window.FindName("BtnClearLog")
$BtnResetFilters   = $Window.FindName("BtnResetFilters")
$DgResults         = $Window.FindName("DgResults")
$FilterFolder      = $Window.FindName("FilterFolder")
$FilterGroup       = $Window.FindName("FilterGroup")
$FilterUser        = $Window.FindName("FilterUser")
$ProgressBar       = $Window.FindName("ProgressBar")
$TxtProgressLabel  = $Window.FindName("TxtProgressLabel")
$TxtProgressDetail = $Window.FindName("TxtProgressDetail")
$TxtStatus         = $Window.FindName("TxtStatus")
$TxtLog            = $Window.FindName("TxtLog")
$LogScroller       = $Window.FindName("LogScroller")
$TxtElapsed        = $Window.FindName("TxtElapsed")
$TxtSpeed          = $Window.FindName("TxtSpeed")
$BadgeFolders      = $Window.FindName("BadgeFolders")
$BadgeGroups       = $Window.FindName("BadgeGroups")
$BadgeUsers        = $Window.FindName("BadgeUsers")
$BadgeEntries      = $Window.FindName("BadgeEntries")


#region Moteur d audit NTFS v7
$AuditCode = @'
param(
    [string]$RootPath,
    [string]$OutputPath,
    [int]$Depth = 2,
    [bool]$IncludeInherited = $true,
    [string]$Server,
    [bool]$SkipBuiltin = $true,
    [int]$LargeGroupThreshold = 5000,
    [ValidateSet('Ordinaire','OrdinaireEtTechnique','Tous')]
    [string]$UserScope = 'Ordinaire'
)

$ErrorActionPreference = 'Stop'
$sw = [System.Diagnostics.Stopwatch]::StartNew()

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

function Test-Cancelled {
    if ($SharedState.CancelToken.IsCancellationRequested) {
        Write-AuditLog -Level WARN -Message 'Audit annule par l''utilisateur.'
        $SharedState.ExitCode = 99
        return $true
    }
    return $false
}

function Add-Erreur {
    param([string]$Type, [string]$Detail, [string]$Message)
    $key = "$Type|$Detail"
    if ($ErreursVues.Add($key)) {
        [void]$Erreurs.Add([pscustomobject]@{ Type=$Type; Detail=$Detail; Erreur=$Message })
    }
}

function Test-BuiltInSid {
    param([string]$Sid)
    if ($BuiltInExact.Contains($Sid)) { return $true }
    foreach ($p in $BuiltInPrefixes) {
        if ($Sid.StartsWith($p + '-')) { return $true }
    }
    return $false
}

function Convert-SidToLdapValue {
    param([string]$Sid)
    try {
        $s = New-Object System.Security.Principal.SecurityIdentifier($Sid)
        $bytes = New-Object byte[] $s.BinaryLength
        $s.GetBinaryForm($bytes, 0)
        return (($bytes | ForEach-Object { '\' + $_.ToString('X2') }) -join '')
    }
    catch { return $null }
}

function Add-SidCacheObject {
    param($Object)
    if (-not $Object) { return }
    $sid = [string]$Object.ObjectSid
    if (-not $sid) { return }
    $SidCache[$sid] = $Object
}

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
            if ($v) { [void]$parts.Add("(objectSid=$v)") }
            else { $SidCache[$sid] = $null }
        }
        if ($parts.Count -eq 0) { continue }
        $filter = '(|' + ($parts -join '') + ')'
        try {
            $objects = @(Get-ADObject -LDAPFilter $filter -Properties objectClass,sAMAccountName,name,distinguishedName,objectSid,adminCount @AD -ErrorAction Stop)
            foreach ($obj in $objects) { Add-SidCacheObject $obj }
        }
        catch {
            Add-Erreur -Type 'Resolution SID batch' -Detail (($chunk -join ', ')) -Message $_.Exception.Message
            # Fallback unitaire : on prefere quelques requetes supplementaires a des resultats perdus.
            foreach ($sid in $chunk) {
                if ($SidCache.ContainsKey($sid)) { continue }
                try {
                    $obj = Get-ADObject -Filter { ObjectSID -eq $sid } -Properties objectClass,sAMAccountName,name,distinguishedName,objectSid,adminCount @AD -ErrorAction Stop | Select-Object -First 1
                    if ($obj) { Add-SidCacheObject $obj } else { $SidCache[$sid] = $null }
                }
                catch { $SidCache[$sid] = $null; Add-Erreur -Type 'SID non resolu' -Detail $sid -Message $_.Exception.Message }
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

function Resolve-Sid {
    param([string]$Sid)
    Resolve-SidsBatch -Sids @($Sid)
    if ($SidCache.ContainsKey($Sid)) { return $SidCache[$Sid] }
    return $null
}

function Escape-LdapDnValue {
    param([string]$Value)
    if ($null -eq $Value) { return '' }
    return $Value -replace '\\','\5c' -replace '\(','\28' -replace '\)','\29' -replace '\*','\2a' -replace [char]0,'\00'
}

function Get-LdapUserScopeFilter {
    param([string]$Scope)
    if ($Scope -eq 'Tous') { return '(&(objectCategory=person)(objectClass=user))' }

    $parts = New-Object System.Collections.Generic.List[string]
    [void]$parts.Add('(objectCategory=person)')
    [void]$parts.Add('(objectClass=user)')

    # adminCount=1 est le meilleur indicateur AD generique pour les comptes
    # proteges/privilegies. On le combine avec des conventions de nommage
    # configurables ci-dessous pour les comptes adm/administration.
    if ($Scope -eq 'Ordinaire' -or $Scope -eq 'OrdinaireEtTechnique') {
        [void]$parts.Add('(!(adminCount=1))')
    }

    if ($Scope -eq 'Ordinaire') {
        # Exclusions de nommage volontairement conservatrices : on evite
        # d'exclure des comptes normaux comme "salome" ou "service-public".
        foreach ($prefix in @('adm-*','adm_*','adm.*','adm*',
                              'admin-*','admin_*','admin.*',
                              'svc-*','svc_*','svc.*',
                              'service-*','service_*','service.*',
                              'sa-*','sa_*','sa.*',
                              'gmsa-*','gmsa_*','gmsa.*')) {
            [void]$parts.Add("(!(sAMAccountName=$prefix))")
        }
    }
    return '(&' + ($parts -join '') + ')'
}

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

    $isService = $sam -match '^(?i:svc|service|gmsa)([._-]|$)' -or
                 $sam -match '^(?i:sa)([._-]|$)'
    return (-not $isService)
}

function Get-GroupUsers {
    param([string]$GroupDN)
    if ($GroupUsersCache.ContainsKey($GroupDN)) { return $GroupUsersCache[$GroupDN] }

    # IMPORTANT : le filtrage est fait cote LDAP. Pour un groupe de 5 000 ou
    # 20 000 membres, on evite de rapatrier les comptes explicitement exclus.
    $users = New-Object System.Collections.ArrayList
    try {
        $escaped = Escape-LdapDnValue $GroupDN
        $baseFilter = Get-LdapUserScopeFilter -Scope $UserScope
        # Injecte la contrainte memberOf in-chain dans le filtre utilisateur.
        $filter = $baseFilter.Substring(0, $baseFilter.Length - 1) + "(memberOf:1.2.840.113556.1.4.1941:=$escaped))"
        foreach ($u in Get-ADUser -LDAPFilter $filter -Properties name,sAMAccountName,distinguishedName,adminCount @AD -ErrorAction Stop) {
            if (Test-Cancelled) { break }
            if (Test-UserIncluded -UserObject $u -Scope $UserScope) {
                [void]$users.Add([pscustomobject]@{
                    Sam=[string]$u.SamAccountName
                    Name=[string]$u.Name
                    DN=[string]$u.DistinguishedName
                    AdminCount=[int]$(if($null -eq $u.adminCount){0}else{$u.adminCount})
                })
            }
        }
    }
    catch {
        Add-Erreur -Type 'Groupe AD non enumere' -Detail $GroupDN -Message $_.Exception.Message
    }
    $arr = $users.ToArray()
    if ($arr.Count -ge $LargeGroupThreshold) {
        $script:largeGroupCount++
        Write-AuditLog -Level INFO -Message ("Groupe volumineux : {0} utilisateur(s) retenu(s) -- {1}" -f $arr.Count,$GroupDN)
    }
    $GroupUsersCache[$GroupDN] = $arr
    return $arr
}

function Get-UserInfo {
    param([string]$Sam, [string]$Name, [string]$DN, [int]$AdminCount = 0)
    if ($UserInfoCache.ContainsKey($DN)) { return $UserInfoCache[$DN] }
    # V6 : suppression volontaire de tokenGroups/Groupes AD. Cette information
    # etait tres couteuse (une requete AD par utilisateur) et n'est pas necessaire
    # pour le rapport NTFS demande.
    $info = [pscustomobject]@{ Sam=$Sam; NomComplet=$Name; AdminCount=$AdminCount }
    $UserInfoCache[$DN] = $info
    return $info
}

function Get-Flags {
    param([int]$Rights)
    $full = ([int]$Rights -band $MaskFullControl) -eq $MaskFullControl
    $read = ([int]$Rights -band $MaskLecture) -ne 0
    $write = ([int]$Rights -band $MaskEcriture) -ne 0
    $modify = ([int]$Rights -band $MaskModify) -eq $MaskModify
    $delete = ([int]$Rights -band $MaskSuppression) -ne 0
    return @([int]$read,[int]$write,[int]$modify,[int]$delete,[int]$full)
}

function Add-Access {
    param([string]$DN, $Info, [string]$Folder, [string]$Source, [int[]]$Flags, [string]$AccessType)
    # Cle logique : un Deny n'est pas fusionne avec un Allow. Il est conserve comme source
    # d'information afin de ne pas presenter a tort un resultat "effectif".
    $key = "$DN|$Folder"
    $row = $Access[$key]
    if (-not $row) {
        $row = [pscustomobject]@{
            Info=$Info; Folder=$Folder
            Sources=New-Object System.Collections.Generic.HashSet[string]
            Denies=New-Object System.Collections.Generic.HashSet[string]
            F=@(0,0,0,0,0)
        }
        $Access[$key] = $row
    }
    if ($AccessType -eq 'Allow') {
        [void]$row.Sources.Add($Source)
        for ($i=0; $i -lt 5; $i++) { if ($Flags[$i]) { $row.F[$i]=1 } }
    }
    else {
        [void]$row.Denies.Add($Source)
    }
}

try {
    $SharedState.Progress = 0
    $SharedState.Phase = 'Initialisation'

    try { Import-Module ActiveDirectory -ErrorAction Stop }
    catch {
        Write-AuditLog -Level ERROR -Message "Module 'ActiveDirectory' requis introuvable : $($_.Exception.Message)"
        $SharedState.ExitCode=1; return 1
    }

    if (-not (Test-Path -LiteralPath $RootPath -PathType Container)) {
        Write-AuditLog -Level ERROR -Message "Chemin racine introuvable : '$RootPath'"
        $SharedState.ExitCode=1; return 1
    }
    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        Write-AuditLog -Level ERROR -Message 'Fichier Excel de sortie non defini.'
        $SharedState.ExitCode=1; return 1
    }

    $AD=@{}
    if ($Server) {
        $AD['Server']=$Server
        Write-AuditLog -Level INFO -Message "Serveur AD force : $Server"
    }
    else {
        try {
            $dc = Get-ADDomainController -Discover -Service GlobalCatalog -ErrorAction Stop | Select-Object -First 1
            if ($dc -and $dc.HostName) {
                $AD['Server'] = "$($dc.HostName):3268"
                Write-AuditLog -Level INFO -Message "Catalogue global detecte : $($AD['Server'])"
            }
        }
        catch {
            Write-AuditLog -Level WARN -Message "Catalogue global indisponible ($($_.Exception.Message)) : utilisation du serveur AD par defaut."
        }
    }

    $SidCache        = @{}
    $UserInfoCache   = @{}
    $GroupUsersCache = @{}
    $Erreurs         = New-Object System.Collections.Generic.List[object]
    $ErreursVues     = New-Object System.Collections.Generic.HashSet[string]
    $Access          = @{}

    $BuiltInPrefixes = @('S-1-0','S-1-1','S-1-2','S-1-3','S-1-5-32','S-1-15','S-1-16')
    $BuiltInExact = New-Object System.Collections.Generic.HashSet[string]
    foreach ($x in @('S-1-5-4','S-1-5-6','S-1-5-7','S-1-5-9','S-1-5-11','S-1-5-13','S-1-5-15','S-1-5-17','S-1-5-18','S-1-5-19','S-1-5-20')) { [void]$BuiltInExact.Add($x) }

    $FSR=[System.Security.AccessControl.FileSystemRights]
    $MaskFullControl=[int]$FSR::FullControl
    $MaskModify=[int]$FSR::Modify
    $MaskLecture=[int]($FSR::ReadData -bor $FSR::ReadAttributes -bor $FSR::ReadExtendedAttributes -bor $FSR::ReadPermissions -bor $FSR::ExecuteFile)
    $MaskEcriture=[int]($FSR::WriteData -bor $FSR::AppendData -bor $FSR::WriteAttributes -bor $FSR::WriteExtendedAttributes -bor $FSR::CreateDirectories)
    $MaskSuppression=[int]($FSR::Delete -bor $FSR::DeleteSubdirectoriesAndFiles)

    Write-AuditLog -Level INFO -Message "=== Audit NTFS v7 : '$RootPath' | N$Depth | Herite=$IncludeInherited | Comptes=$UserScope ==="
    $SharedState.Phase='Enumeration et lecture ACL'
    $SharedState.Progress=-1

    # Enumeration lazy : aucun tableau de tous les dossiers n'est construit.
    $root=[System.IO.DirectoryInfo](Get-Item -LiteralPath $RootPath -ErrorAction Stop)
    $stack=New-Object 'System.Collections.Generic.Stack[object]'
    $stack.Push([pscustomobject]@{ Item=$root; Level=0 })
    $analyzed=0
    $aclCount=0
    $aceCount=0
    $allowCount=0
    $denyCount=0
    $excludedAdminCount=0
    $excludedServiceCount=0
    $script:largeGroupCount=0

    while ($stack.Count -gt 0) {
        if (Test-Cancelled) { return 99 }
        $node=$stack.Pop()
        $dir=$node.Item
        $level=[int]$node.Level
        $analyzed++
        if (($analyzed % 25) -eq 0 -or $analyzed -eq 1) {
            Write-AuditLog -Level INFO -Message ("ACL : {0} dossier(s) analyses -- {1}" -f $analyzed,$dir.FullName)
        }

        $acl=$null
        try {
            $acl=$dir.GetAccessControl('Access')
            $aces=$acl.GetAccessRules($true,$IncludeInherited,[System.Security.Principal.SecurityIdentifier])
            $aclCount++
        }
        catch {
            Add-Erreur -Type 'ACL illisible' -Detail $dir.FullName -Message $_.Exception.Message
            $aces=@()
        }

        # Resolution SID en batch au niveau du dossier : nettement moins de requetes LDAP.
        $sidList=New-Object System.Collections.Generic.List[string]
        foreach ($ace in $aces) {
            $aceCount++
            $sid=[string]$ace.IdentityReference.Value
            if ($sid -and -not (Test-BuiltInSid $sid)) { [void]$sidList.Add($sid) }
        }
        Resolve-SidsBatch -Sids @($sidList | Sort-Object -Unique)
        if (Test-Cancelled) { return 99 }

        foreach ($ace in $aces) {
            if (Test-Cancelled) { return 99 }
            $sid=[string]$ace.IdentityReference.Value
            if (-not $sid) { continue }
            if ($SkipBuiltin -and (Test-BuiltInSid $sid)) { continue }
            $obj=if ($SidCache.ContainsKey($sid)){$SidCache[$sid]}else{$null}
            if (-not $obj) {
                if (-not $SkipBuiltin) {
                    $identityLabel = [string]$sid
                    $info = [pscustomobject]@{ Sam=$identityLabel; NomComplet=$identityLabel; AdminCount=0 }
                    Add-Access -DN ("SID:" + $sid) -Info $info -Folder $dir.FullName -Source 'Principal non resolu' -Flags (Get-Flags -Rights ([int]$ace.FileSystemRights)) -AccessType ([string]$ace.AccessControlType)
                }
                continue
            }
            $type=[string]$ace.AccessControlType
            $flags=Get-Flags -Rights ([int]$ace.FileSystemRights)

            try {
                if ($obj.objectClass -contains 'user') {
                    if (-not (Test-UserIncluded -UserObject $obj -Scope $UserScope)) {
                        $sam=[string]$obj.sAMAccountName
                        $ac=0; try { if($null -ne $obj.adminCount){$ac=[int]$obj.adminCount} } catch {}
                        if (($ac -eq 1) -or ($sam -match '^(?i:adm|admin)([._-]|$)')) { $excludedAdminCount++ }
                        else { $excludedServiceCount++ }
                        continue
                    }
                    $ac=0; try { if($null -ne $obj.adminCount){$ac=[int]$obj.adminCount} } catch {}
                    $info=Get-UserInfo -Sam $obj.sAMAccountName -Name $obj.Name -DN $obj.DistinguishedName -AdminCount $ac
                    Add-Access -DN $obj.DistinguishedName -Info $info -Folder $dir.FullName -Source 'Direct' -Flags $flags -AccessType $type
                    if ($type -eq 'Allow'){$allowCount++}else{$denyCount++}
                }
                elseif ($obj.objectClass -contains 'group') {
                    $members=Get-GroupUsers -GroupDN $obj.DistinguishedName
                    foreach ($u in $members) {
                        $info=Get-UserInfo -Sam $u.Sam -Name $u.Name -DN $u.DN -AdminCount ([int]$u.AdminCount)
                        Add-Access -DN $u.DN -Info $info -Folder $dir.FullName -Source $obj.Name -Flags $flags -AccessType $type
                    }
                    if ($type -eq 'Allow'){$allowCount++}else{$denyCount++}
                }
            }
            catch {
                Add-Erreur -Type 'ACE non traitee' -Detail "$($dir.FullName) :: SID=$sid" -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)"
            }
        }

        if ($level -lt $Depth) {
            try {
                foreach ($child in $dir.EnumerateDirectories()) {
                    if ($SharedState.CancelToken.IsCancellationRequested) { return 99 }
                    $stack.Push([pscustomobject]@{Item=$child;Level=($level+1)})
                }
            }
            catch {
                Add-Erreur -Type 'Dossier inaccessible' -Detail $dir.FullName -Message $_.Exception.Message
            }
        }
    }

    Write-AuditLog -Level OK -Message "Lecture terminee : $analyzed dossier(s), $aceCount ACE(s), $($Access.Count) ligne(s) utilisateur."
    Write-AuditLog -Level INFO -Message "ACE Allow=$allowCount | Deny=$denyCount | SID cache=$($SidCache.Count) | groupes=$($GroupUsersCache.Count) | utilisateurs=$($UserInfoCache.Count) | exclus admin=$excludedAdminCount | exclus services=$excludedServiceCount"

    if (Test-Cancelled) { return 99 }
    $SharedState.Phase='Construction des resultats'
    $SharedState.Progress=80

    function OuiNon([object]$v) {
        if ([bool]$v) { return 'Oui' }
        return 'Non'
    }

    # Construction des lignes en mode tolerant : aucune conversion de type .NET
    # implicite dans les appels Add(). Cela evite l'ArgumentException observee
    # sur certains environnements PowerShell 5.1.
    $RowsBuilder = New-Object System.Collections.ArrayList
    $rowIndex = 0
    foreach ($r in @($Access.Values)) {
        $rowIndex++
        try {
            $via = @($r.Sources | ForEach-Object { [string]$_ } | Sort-Object) -join ', '
            $deny = @($r.Denies  | ForEach-Object { [string]$_ } | Sort-Object) -join ', '
            $f = @($r.F | ForEach-Object { [int]$_ })
            while ($f.Count -lt 5) { $f += 0 }

            $objRow = [pscustomobject][ordered]@{
                Utilisateur      = [string]$r.Info.Sam
                NomComplet       = [string]$r.Info.NomComplet
                AccesVia         = [string]$via
                ControleTotal    = (OuiNon $f[4])
                DenyDetecte      = (OuiNon ([bool]($r.Denies.Count -gt 0)))
                'Nom complet'    = [string]$r.Info.NomComplet
                Dossier          = [string]$r.Folder
                'Acces via'      = [string]$via
                Lecture          = (OuiNon $f[0])
                'Ecriture'       = (OuiNon $f[1])
                Modification     = (OuiNon $f[2])
                Suppression      = (OuiNon $f[3])
                'Controle total' = (OuiNon $f[4])
                'Deny detecte'   = (OuiNon ([bool]($r.Denies.Count -gt 0)))
                'Deny via'       = [string]$deny
            }
            [void]$RowsBuilder.Add([object]$objRow)
        }
        catch {
            Add-Erreur -Type 'Construction ligne echouee' -Detail "index=$rowIndex" -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)"
        }
    }
    $Rows = @($RowsBuilder.ToArray())
    if ($Rows.Count -gt 1) {
        $Rows = @($Rows | Sort-Object -Property Utilisateur,Dossier)
    }

    # V5.2 : construction de la synthese sans Group-Object/ajouts .NET.
    # Certains environnements PS 5.1 peuvent lever "ArgumentException: Les types des arguments ne correspondent pas"
    # lors de manipulations de collections d'objets heterogenes. On utilise ici une table de hachage native
    # et un seul passage sur les lignes, ce qui est egalement plus rapide.
    Write-AuditLog -Level INFO -Message "Synthese : debut ($($Rows.Count) ligne(s))..."
    $SharedState.Phase='Construction de la synthese'
    $SynthMap = @{}
    foreach ($row in @($Rows)) {
        try {
            $userKey = [string]$row.Utilisateur
            if (-not $SynthMap.ContainsKey($userKey)) {
                $SynthMap[$userKey] = [ordered]@{
                    Utilisateur      = $userKey
                    'Nom complet'    = [string]$row.'Nom complet'
                    'Nb dossiers'    = 0
                    Lecture          = $false
                    'Ecriture'       = $false
                    Modification     = $false
                    Suppression      = $false
                    'Controle total' = $false
                    'Deny detecte'   = $false
                }
            }
            $syn = $SynthMap[$userKey]
            $syn['Nb dossiers'] = [int]$syn['Nb dossiers'] + 1
            if ([string]$row.Lecture -eq 'Oui')          { $syn['Lecture'] = $true }
            if ([string]$row.'Ecriture' -eq 'Oui')      { $syn['Ecriture'] = $true }
            if ([string]$row.Modification -eq 'Oui')    { $syn['Modification'] = $true }
            if ([string]$row.Suppression -eq 'Oui')     { $syn['Suppression'] = $true }
            if ([string]$row.'Controle total' -eq 'Oui'){ $syn['Controle total'] = $true }
            if ([string]$row.'Deny detecte' -eq 'Oui')  { $syn['Deny detecte'] = $true }
        }
        catch {
            Add-Erreur -Type 'Construction synthese echouee' -Detail ([string]$row.Utilisateur) -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)"
        }
    }

    $SyntheseBuilder = New-Object System.Collections.ArrayList
    foreach ($key in @($SynthMap.Keys)) {
        try {
            $syn = $SynthMap[$key]
            $objSyn = [pscustomobject][ordered]@{
                Utilisateur      = [string]$syn['Utilisateur']
                'Nom complet'    = [string]$syn['Nom complet']
                'Nb dossiers'    = [int]$syn['Nb dossiers']
                Lecture          = (OuiNon ([bool]$syn['Lecture']))
                'Ecriture'       = (OuiNon ([bool]$syn['Ecriture']))
                Modification     = (OuiNon ([bool]$syn['Modification']))
                Suppression      = (OuiNon ([bool]$syn['Suppression']))
                'Controle total' = (OuiNon ([bool]$syn['Controle total']))
                'Deny detecte'   = (OuiNon ([bool]$syn['Deny detecte']))
            }
            [void]$SyntheseBuilder.Add([object]$objSyn)
        }
        catch {
            Add-Erreur -Type 'Construction synthese echouee' -Detail ([string]$key) -Message "$($_.Exception.GetType().Name): $($_.Exception.Message)"
        }
    }
    $Synthese = @($SyntheseBuilder.ToArray())
    if ($Synthese.Count -gt 1) { $Synthese = @($Synthese | Sort-Object -Property Utilisateur) }
    Write-AuditLog -Level OK -Message "Synthese terminee : $($Synthese.Count) utilisateur(s)."

    # On ne passe a 82 % qu'une fois la synthese entierement construite.
    $SharedState.Progress=82

    # Publication dans l'etat partage : chaque affectation est isolee afin que le journal indique
    # exactement si une structure de l'etat provoque encore l'ArgumentException.
    try {
        Write-AuditLog -Level INFO -Message 'Publication des resultats dans l''etat partage...'
        # IMPORTANT PS5.1 : ne pas utiliser la notation .Key sur une Hashtable
        # synchronisee pour les cles generiques comme 'Errors'. Le PSObject adapter
        # peut resoudre la cle comme une propriete membre et provoquer :
        # 'ArgumentException : Les types des arguments ne correspondent pas.'
        # L'indexeur explicite garantit ici une vraie operation Hashtable.
        $SharedState['Rows'] = [object[]]@($Rows)
        Write-AuditLog -Level INFO -Message 'Publication Rows OK.'

        $SharedState['Synthese'] = [object[]]@($Synthese)
        Write-AuditLog -Level INFO -Message 'Publication Synthese OK.'

        $errorArray = @($Erreurs | ForEach-Object { $_ })
        $SharedState['ErrorItems'] = $errorArray
        Write-AuditLog -Level INFO -Message 'Publication ErrorItems OK.'

        $stats = [ordered]@{
            Dossiers     = [int]$analyzed
            ACE          = [int]$aceCount
            Lignes       = [int]$Rows.Count
            Utilisateurs = [int]$Synthese.Count
            SIDs         = [int]$SidCache.Count
            Groupes      = [int]$GroupUsersCache.Count
            ExclusAdmin  = [int]$excludedAdminCount
            ExclusService= [int]$excludedServiceCount
            ModeComptes  = [string]$UserScope
            Groupes1000p = [int]$script:largeGroupCount
            Erreurs      = [int]$Erreurs.Count
            Duree        = [string]$sw.Elapsed.ToString()
        }
        $SharedState['Stats'] = [pscustomobject]$stats
        Write-AuditLog -Level OK -Message 'Publication des resultats terminee.'
    }
    catch {
        Write-AuditLog -Level ERROR -Message "Publication des resultats echouee : $($_.Exception.GetType().Name): $($_.Exception.Message)"
        $SharedState.ExitCode=1
        return 1
    }

    if (Test-Cancelled) { return 99 }
    $SharedState.Phase='Export Excel'
    $SharedState.Progress=85

    $dir=Split-Path -Path $OutputPath -Parent
    if ([string]::IsNullOrWhiteSpace($dir)) { $dir=(Get-Location).Path }
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    if (Test-Path -LiteralPath $OutputPath -PathType Container) { throw "Le chemin de sortie est un dossier : $OutputPath" }

    try { Import-Module ImportExcel -ErrorAction Stop }
    catch {
        Write-AuditLog -Level ERROR -Message "Module 'ImportExcel' requis pour l'export : $($_.Exception.Message)"
        $SharedState.ExitCode=1; return 1
    }

    # Export atomique : on n'efface jamais le dernier rapport valide avant la reussite du nouvel export.
    $tmp=Join-Path $dir ('.AuditNTFS-' + [guid]::NewGuid().ToString('N') + '.xlsx')
    $pkg=$null
    try {
        # V6 : pas d'AutoSize. Sur de gros volumes, EPPlus peut rescanner chaque
        # cellule pour calculer la largeur, ce qui devient un vrai goulot d'etranglement.
        $common=@{FreezeTopRow=$true;AutoFilter=$true;BoldTopRow=$true;ClearSheet=$true}

        # L'identifiant sAMAccountName et les groupes AD ne sont volontairement
        # pas exportes. Ils restent uniquement en memoire pour les traitements.
        $exportRows = foreach ($r in @($Rows)) {
            [pscustomobject][ordered]@{
                'Nom complet'    = [string]$r.'Nom complet'
                Dossier          = [string]$r.Dossier
                'Acces via'      = [string]$r.'Acces via'
                Lecture          = [string]$r.Lecture
                'Ecriture'       = [string]$r.'Ecriture'
                Modification     = [string]$r.Modification
                Suppression      = [string]$r.Suppression
                'Controle total' = [string]$r.'Controle total'
                'Deny detecte'   = [string]$r.'Deny detecte'
                'Deny via'       = [string]$r.'Deny via'
            }
        }
        $exportSynth = foreach ($r in @($Synthese)) {
            [pscustomobject][ordered]@{
                'Nom complet'    = [string]$r.'Nom complet'
                'Nb dossiers'    = [int]$r.'Nb dossiers'
                Lecture          = [string]$r.Lecture
                'Ecriture'       = [string]$r.'Ecriture'
                Modification     = [string]$r.Modification
                Suppression      = [string]$r.Suppression
                'Controle total' = [string]$r.'Controle total'
                'Deny detecte'   = [string]$r.'Deny detecte'
            }
        }

        Write-AuditLog -Level INFO -Message "Export : Permissions ($($exportRows.Count) ligne(s))"
        $sheet=if($exportRows.Count){$exportRows}else{[pscustomobject]@{Info='Aucune permission utilisateur resolue.'}}
        $pkg=$sheet | Export-Excel -Path $tmp -WorksheetName 'Permissions' @common -PassThru
        $SharedState.Progress=90

        Write-AuditLog -Level INFO -Message "Export : Synthese ($($exportSynth.Count) ligne(s))"
        $sheet=if($exportSynth.Count){$exportSynth}else{[pscustomobject]@{Info='Aucune donnee.'}}
        $pkg=$sheet | Export-Excel -ExcelPackage $pkg -WorksheetName 'Synthese' @common -PassThru
        $SharedState.Progress=94

        Write-AuditLog -Level INFO -Message "Export : Erreurs ($($Erreurs.Count) ligne(s))"
        $sheet=if($Erreurs.Count){$Erreurs}else{[pscustomobject]@{Info='Aucune erreur rencontree.'}}
        $pkg=$sheet | Export-Excel -ExcelPackage $pkg -WorksheetName 'Erreurs' @common -PassThru

        # Largeurs fixes : cout O(nombre de colonnes), independant du nombre de lignes.
        foreach ($layout in @(
            @{Name='Permissions'; Widths=@(28,58,28,12,12,14,14,16,14,32)},
            @{Name='Synthese'; Widths=@(28,14,12,12,14,14,16,14)},
            @{Name='Erreurs'; Widths=@(24,70,80)}
        )) {
            $ws=$pkg.Workbook.Worksheets[$layout.Name]
            if ($ws) {
                for($c=1; $c -le $layout.Widths.Count; $c++) {
                    $ws.Column($c).Width=[double]$layout.Widths[$c-1]
                }
                $ws.Cells.Style.WrapText=$false
                $ws.Cells.Style.VerticalAlignment=[OfficeOpenXml.Style.ExcelVerticalAlignment]::Top
            }
        }
        Close-ExcelPackage $pkg
        $pkg=$null

        if (Test-Path -LiteralPath $OutputPath) { Remove-Item -LiteralPath $OutputPath -Force -ErrorAction Stop }
        Move-Item -LiteralPath $tmp -Destination $OutputPath -Force -ErrorAction Stop
        Write-AuditLog -Level OK -Message "Rapport Excel enregistre : $OutputPath"
    }
    catch {
        if($pkg){try{Close-ExcelPackage $pkg -NoSave}catch{}}
        if(Test-Path -LiteralPath $tmp){Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue}
        Write-AuditLog -Level ERROR -Message "Erreur export Excel : $($_.Exception.Message)"
        $SharedState.ExitCode=1; return 1
    }

    $sw.Stop()
    $SharedState.Progress=100
    $SharedState.Phase='Termine'
    Write-AuditLog -Level OK -Message ("=== Termine : {0} dossier(s), {1} utilisateur(s), {2} ligne(s), {3} erreur(s), duree {4} ===" -f $analyzed,$Synthese.Count,$Rows.Count,$Erreurs.Count,$sw.Elapsed.ToString())
    $SharedState.ExitCode=0
    return 0
}
catch {
    $sw.Stop()
    Write-AuditLog -Level ERROR -Message "Erreur fatale moteur : $($_.Exception.GetType().Name): $($_.Exception.Message)"
    $SharedState.ExitCode=1
    $SharedState['ErrorItems']=@($Erreurs | ForEach-Object { $_ })
    return 1
}
'@
#endregion

# =============================
# Variables globales + moteur hybride V7
# =============================
$script:AllReport       = [System.Collections.Generic.List[PSCustomObject]]::new()
$script:CancelRequested = $false
$script:StartTime       = $null
$script:AsyncHandle     = $null
$script:PsCmd           = $null
$script:Runspace        = $null
$script:SharedState     = $null
$script:LastOutput      = $null
$script:RequestedOutput = $null
$script:DisplayReport = [System.Collections.Generic.List[PSCustomObject]]::new()

$script:Timer = New-Object System.Windows.Threading.DispatcherTimer
$script:Timer.Interval = [TimeSpan]::FromMilliseconds(300)

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $ts = Get-Date -Format 'HH:mm:ss'
    $prefix = switch ($Level) { 'OK' {'[OK]  '} 'WARN' {'[WARN]'} 'ERR' {'[ERR] '} default {'[INFO]'} }
    $line = "[$ts] $prefix $Message`r`n"
    $Window.Dispatcher.Invoke([Action]{
        $TxtLog.Text += $line
        $LogScroller.ScrollToBottom()
    })
}

function Get-RealTextWpf {
    param($TextBox)
    if ($null -eq $TextBox) { return '' }
    $v = $TextBox.Text
    if ($null -eq $v) { return '' }
    return $v.Trim()
}

function Apply-Filters {
    $ff = $FilterFolder.Text.Trim()
    $fg = $FilterGroup.Text.Trim()
    $fu = $FilterUser.Text.Trim()
    $filtered = $script:DisplayReport | Where-Object {
        ($ff -eq '' -or $_.Dossier -like "*$ff*") -and
        ($fg -eq '' -or $_.AccesVia -like "*$fg*") -and
        ($fu -eq '' -or $_.NomComplet -like "*$fu*" -or $_.Utilisateur -like "*$fu*")
    }
    $coll = [System.Collections.ObjectModel.ObservableCollection[PSCustomObject]]::new()
    foreach ($r in $filtered) { [void]$coll.Add($r) }
    $DgResults.ItemsSource = $coll
    $TxtStatus.Text = "$($coll.Count) entree(s) affichee(s) sur $($script:AllReport.Count) au total."
}

function Set-UiRunning {
    param([bool]$Running)
    $BtnStart.IsEnabled = -not $Running
    $BtnStop.IsEnabled = $Running
    $TxtRootPath.IsEnabled = -not $Running
    $TxtDomainPrefix.IsEnabled = -not $Running
    $TxtOutputExcel.IsEnabled = -not $Running
    $CmbDepth.IsEnabled = -not $Running
    $TxtServer.IsEnabled = -not $Running
    $CmbUserScope.IsEnabled = -not $Running
    $ChkRecursive.IsEnabled = -not $Running
    $ChkSkipBuiltin.IsEnabled = -not $Running
    $ChkInheritance.IsEnabled = -not $Running
    $ChkOpenExcel.IsEnabled = -not $Running
}

function Start-Audit {
    if ($script:SharedState -and $script:SharedState.IsRunning) { return }

    $rootPath = $TxtRootPath.Text.Trim()
    $outputPath = $TxtOutputExcel.Text.Trim()
    $recursive = [bool]$ChkRecursive.IsChecked
    $skipBuiltin = [bool]$ChkSkipBuiltin.IsChecked
    $includeInherited = [bool]$ChkInheritance.IsChecked
    $server = Get-RealTextWpf $TxtServer
    $depth = if ($CmbDepth.SelectedIndex -ge 0) { [int]$CmbDepth.SelectedIndex } else { 2 }
    $scope = switch ($CmbUserScope.SelectedIndex) { 0 {'Ordinaire'} 1 {'OrdinaireEtTechnique'} default {'Tous'} }

    if ([string]::IsNullOrWhiteSpace($rootPath)) {
        [System.Windows.MessageBox]::Show('Veuillez saisir un chemin de dossier racine.','Parametre manquant','OK','Warning') | Out-Null
        return
    }
    if (-not (Test-Path -LiteralPath $rootPath -PathType Container)) {
        [System.Windows.MessageBox]::Show("Dossier introuvable : $rootPath",'Erreur','OK','Error') | Out-Null
        return
    }
    if ([string]::IsNullOrWhiteSpace($outputPath)) {
        [System.Windows.MessageBox]::Show('Veuillez definir le fichier Excel de sortie.','Parametre manquant','OK','Warning') | Out-Null
        return
    }

    $script:AllReport.Clear()
    $script:LastOutput = $null
    $script:RequestedOutput = $outputPath
    $script:StartTime = Get-Date

    $script:SharedState = [hashtable]::Synchronized(@{
        Output = New-Object System.Text.StringBuilder
        OutputLock = New-Object Object
        CancelToken = New-Object System.Threading.CancellationTokenSource
        IsRunning = $true
        ExitCode = $null
        Progress = 0
        Phase = 'Initialisation'
        Stats = $null
        Rows = $null
        Synthese = $null
        ErrorItems = $null
        UserScope = $scope
    })
    $script:ConsoleReadLen = 0

    $TxtLog.Text = ''
    $DgResults.ItemsSource = $null
    $ProgressBar.Value = 0
    $ProgressBar.IsIndeterminate = $false
    $TxtProgressLabel.Text = 'Initialisation...'
    $TxtProgressDetail.Text = ''
    $BadgeFolders.Text = '--'; $BadgeGroups.Text = '--'; $BadgeUsers.Text = '--'; $BadgeEntries.Text = '--'
    $TxtSpeed.Text = '-- /s'
    $TxtStatus.Text = 'Initialisation du moteur...'
    Set-UiRunning $true

    Write-Log "=== Audit NTFS v7 hybride ===" 'INFO'
    Write-Log "Racine : $rootPath" 'INFO'
    Write-Log "Profondeur : N$depth | Herite=$includeInherited | Comptes=$scope | Builtin ignore=$skipBuiltin" 'INFO'
    if ($server) { Write-Log "Serveur AD : $server" 'INFO' }
    else { Write-Log 'Serveur AD : auto-detection Global Catalog' 'INFO' }

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('SharedState',$script:SharedState)

    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($AuditCode)
    [void]$ps.AddParameter('RootPath',$rootPath)
    [void]$ps.AddParameter('OutputPath',$outputPath)
    [void]$ps.AddParameter('Depth',$depth)
    [void]$ps.AddParameter('IncludeInherited',$includeInherited)
    [void]$ps.AddParameter('Server',$server)
    [void]$ps.AddParameter('SkipBuiltin',$skipBuiltin)
    [void]$ps.AddParameter('LargeGroupThreshold',5000)
    [void]$ps.AddParameter('UserScope',$scope)

    $script:Runspace = $rs
    $script:PsCmd = $ps
    $script:AsyncHandle = $ps.BeginInvoke()
    $script:Timer.Start()
}

function Complete-AuditUi {
    if (-not $script:SharedState) { return }
    $exitCode = if ($null -ne $script:SharedState.ExitCode) { [int]$script:SharedState.ExitCode } else { 1 }

    $rows = @($script:SharedState.Rows)
    $script:AllReport.Clear()
    $script:DisplayReport.Clear()
    foreach ($r in $rows) { [void]$script:AllReport.Add($r) }
    foreach ($r in ($script:AllReport | Select-Object -First 50000)) { [void]$script:DisplayReport.Add($r) }

    $syn = @($script:SharedState.Synthese)
    $errs = @($script:SharedState.ErrorItems)
    $stats = $script:SharedState.Stats

    if ($stats) {
        $BadgeFolders.Text = [string]$stats.Dossiers
        $BadgeGroups.Text = [string]$stats.Groupes
        $BadgeUsers.Text = [string]$stats.Utilisateurs
        $BadgeEntries.Text = [string]$stats.Lignes
        $TxtProgressDetail.Text = "ACE : $($stats.ACE) | SIDs : $($stats.SIDs) | Groupes volumineux : $($stats.Groupes1000p) | Erreurs : $($stats.Erreurs)"
    }

    $coll = [System.Collections.ObjectModel.ObservableCollection[PSCustomObject]]::new()
    foreach ($r in $script:DisplayReport) { [void]$coll.Add($r) }
    $DgResults.ItemsSource = $coll
    if ($script:AllReport.Count -gt 50000) {
        Write-Log "Affichage limite aux 50 000 premieres lignes pour proteger l'interface. L'Excel contient l'integralite." 'WARN'
    }

    Apply-Filters
    $BtnExport.IsEnabled = ($exitCode -eq 0 -and $script:LastOutput -and (Test-Path -LiteralPath $script:LastOutput -PathType Leaf))
    $BtnStop.IsEnabled = $false
    $BtnStart.IsEnabled = $true

    if ($exitCode -eq 0) {
        $TxtProgressLabel.Text = 'Audit termine'
        $ProgressBar.Value = 100
        $TxtStatus.Text = "Termine : $($script:AllReport.Count) ligne(s) utilisateur."
        Write-Log "Rapport disponible : $script:LastOutput" 'OK'
        if ($ChkOpenExcel.IsChecked -and $script:LastOutput) { try { Start-Process -FilePath $script:LastOutput } catch { Write-Log "Ouverture automatique du rapport impossible : $($_.Exception.Message)" 'WARN' } }
    } elseif ($exitCode -eq 99) {
        $TxtProgressLabel.Text = 'Audit annule'
        $TxtStatus.Text = 'Audit annule par l utilisateur.'
        Write-Log 'Audit annule.' 'WARN'
    } else {
        $TxtProgressLabel.Text = 'Termine avec erreur'
        $TxtStatus.Text = "Erreur moteur (code $exitCode). Consultez le journal."
        Write-Log "Moteur termine avec le code $exitCode." 'ERR'
    }

    Set-UiRunning $false
    $script:Timer.Stop()
    if ($script:PsCmd) { try { $script:PsCmd.Dispose() } catch {} ; $script:PsCmd=$null }
    if ($script:Runspace) { try { $script:Runspace.Close() } catch {} ; try { $script:Runspace.Dispose() } catch {} ; $script:Runspace=$null }
    $script:AsyncHandle = $null
}

$script:Timer.Add_Tick({
    if (-not $script:SharedState) { return }

    [System.Threading.Monitor]::Enter($script:SharedState.OutputLock)
    try {
        $sb = $script:SharedState.Output
        if ($sb.Length -gt $script:ConsoleReadLen) {
            $newText = $sb.ToString($script:ConsoleReadLen,$sb.Length-$script:ConsoleReadLen)
            $script:ConsoleReadLen = $sb.Length
        } else { $newText = $null }
    } finally { [System.Threading.Monitor]::Exit($script:SharedState.OutputLock) }
    if ($newText) { $TxtLog.Text += $newText; $LogScroller.ScrollToBottom() }

    $p = [int]$script:SharedState.Progress
    if ($p -lt 0) {
        $ProgressBar.IsIndeterminate = $true
        $TxtProgressLabel.Text = if ($script:SharedState.Phase) { "$($script:SharedState.Phase)..." } else { 'Analyse...' }
    } else {
        $ProgressBar.IsIndeterminate = $false
        $ProgressBar.Value = [Math]::Min([Math]::Max($p,0),100)
        $TxtProgressLabel.Text = if ($script:SharedState.Phase) { "$($script:SharedState.Phase) — $p%" } else { "$p%" }
    }

    if ($script:StartTime) {
        $elapsed = (Get-Date) - $script:StartTime
        $TxtElapsed.Text = $elapsed.ToString('hh\:mm\:ss')
        $s = if ($elapsed.TotalSeconds -gt 0 -and $script:SharedState.Stats) { [math]::Round(([double]$script:SharedState.Stats.Dossiers)/$elapsed.TotalSeconds,1) } else { 0 }
        if ($s -gt 0) { $TxtSpeed.Text = "$s dossiers/s" }
    }

    if ($script:SharedState.Stats) {
        $st=$script:SharedState.Stats
        $BadgeFolders.Text=[string]$st.Dossiers
        $BadgeGroups.Text=[string]$st.Groupes
        $BadgeUsers.Text=[string]$st.Utilisateurs
        $BadgeEntries.Text=[string]$st.Lignes
    }

    if ($script:AsyncHandle -and $script:AsyncHandle.IsCompleted) {
        try { $script:PsCmd.EndInvoke([System.IAsyncResult]$script:AsyncHandle) | Out-Null } catch {}
        if ($script:PsCmd -and $script:PsCmd.Streams.Error.Count -gt 0) {
            foreach ($e in $script:PsCmd.Streams.Error) { $TxtLog.Text += "[PIPELINE] $($e.ToString())`r`n" }
        }
        if ($script:SharedState.ExitCode -eq 0) { $script:LastOutput=$script:RequestedOutput }
        $script:SharedState.IsRunning=$false
        Complete-AuditUi
    }
})

$BtnBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Selectionner le dossier racine a auditer'
    $dlg.ShowNewFolderButton = $false
    if ($TxtRootPath.Text -and (Test-Path -LiteralPath $TxtRootPath.Text -PathType Container)) { $dlg.SelectedPath=$TxtRootPath.Text }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $TxtRootPath.Text=$dlg.SelectedPath }
})

$BtnBrowseExcel.Add_Click({
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Title='Enregistrer le rapport Excel'
    $dlg.Filter='Classeur Excel (*.xlsx)|*.xlsx'
    $dlg.FileName='Audit-NTFS-v7.xlsx'
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $TxtOutputExcel.Text=$dlg.FileName }
})

$BtnStart.Add_Click({ Start-Audit })
$BtnStop.Add_Click({
    if ($script:SharedState -and $script:SharedState.IsRunning) {
        $script:SharedState.CancelToken.Cancel()
        Write-Log 'Demande d annulation envoyee au moteur.' 'WARN'
        $BtnStop.IsEnabled=$false
    }
})
$BtnExport.Add_Click({
    if ($script:LastOutput -and (Test-Path -LiteralPath $script:LastOutput -PathType Leaf)) {
        try { Start-Process -FilePath $script:LastOutput } catch { [System.Windows.MessageBox]::Show("Impossible d ouvrir le rapport :`n$($_.Exception.Message)",'Erreur','OK','Error') | Out-Null }
    }
})
$BtnClear.Add_Click({
    if ($script:SharedState -and $script:SharedState.IsRunning) { return }
    $script:AllReport.Clear(); $script:DisplayReport.Clear(); $DgResults.ItemsSource=$null; $BtnExport.IsEnabled=$false
    $BadgeFolders.Text='--'; $BadgeGroups.Text='--'; $BadgeUsers.Text='--'; $BadgeEntries.Text='--'
    $ProgressBar.Value=0; $ProgressBar.IsIndeterminate=$false; $TxtProgressLabel.Text='En attente...'; $TxtProgressDetail.Text=''
    $TxtStatus.Text='Resultats effaces.'; Write-Log 'Resultats effaces.' 'INFO'
})
$BtnClearLog.Add_Click({ $TxtLog.Text='' })
$BtnResetFilters.Add_Click({ $FilterFolder.Text=''; $FilterGroup.Text=''; $FilterUser.Text=''; Apply-Filters })
$FilterFolder.Add_TextChanged({ Apply-Filters })
$FilterGroup.Add_TextChanged({ Apply-Filters })
$FilterUser.Add_TextChanged({ Apply-Filters })
$Window.Add_KeyDown({ if ($_.Key -eq 'Return' -and $BtnStart.IsEnabled) { Start-Audit } })
$Window.Add_Closing({
    if ($script:SharedState -and $script:SharedState.IsRunning) {
        $r=[System.Windows.MessageBox]::Show('Un audit est en cours. Annuler et quitter ?','Audit en cours','YesNo','Warning')
        if ($r -eq 'No') { $_.Cancel=$true; return }
        try { $script:SharedState.CancelToken.Cancel() } catch {}
        if ($script:PsCmd) { try { $script:PsCmd.Stop() } catch {} }
    }
    $script:Timer.Stop()
    if ($script:PsCmd) { try {$script:PsCmd.Dispose()}catch{} }
    if ($script:Runspace) { try {$script:Runspace.Close()}catch{}; try {$script:Runspace.Dispose()}catch{} }
})

# Initialisation UI
$CmbDepth.SelectedIndex = 2
$CmbUserScope.SelectedIndex = 0
$ChkRecursive.IsChecked = $true
$ChkSkipBuiltin.IsChecked = $true
$ChkInheritance.IsChecked = $true
$ChkOpenExcel.IsChecked = $true
$TxtOutputExcel.Text = 'C:\Reports\Audit-NTFS-v7.xlsx'
$TxtStatus.Text = 'Pret - Configurez le chemin racine et lancez l audit.'

[void]$Window.ShowDialog()
