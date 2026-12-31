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
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Audit NTFS v7 - Hybride"
        Height="900" Width="1240"
        MinHeight="680" MinWidth="980"
        WindowStartupLocation="CenterScreen"
        Background="#F5F7FB"
        FontFamily="Segoe UI"
        FontSize="13">

    <Window.Resources>
        <!-- Windows 11 / Fluent Light : uniquement visuel -->
        <SolidColorBrush x:Key="BgBrush" Color="#F5F7FB"/>
        <SolidColorBrush x:Key="CardBrush" Color="#FFFFFF"/>
        <SolidColorBrush x:Key="BorderBrushSoft" Color="#E2E7F0"/>
        <SolidColorBrush x:Key="TextBrush" Color="#1F2937"/>
        <SolidColorBrush x:Key="MutedBrush" Color="#667085"/>
        <SolidColorBrush x:Key="BlueBrush" Color="#1677E8"/>
        <SolidColorBrush x:Key="BlueHoverBrush" Color="#0F6BD5"/>
        <SolidColorBrush x:Key="BlueSoftBrush" Color="#EAF3FF"/>
        <SolidColorBrush x:Key="DangerBrush" Color="#D92D20"/>
        <SolidColorBrush x:Key="SuccessBrush" Color="#107C41"/>
        <SolidColorBrush x:Key="WarningBrush" Color="#B54708"/>

        <Style x:Key="InputStyle" TargetType="TextBox">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#1F2937"/>
            <Setter Property="BorderBrush" Value="#D5DCE8"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="11,8"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TextBox">
                        <Border x:Name="InputBorder"
                                Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="7">
                            <ScrollViewer x:Name="PART_ContentHost"
                                          Margin="0"
                                          VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsFocused" Value="True">
                                <Setter TargetName="InputBorder" Property="BorderBrush" Value="#1677E8"/>
                                <Setter TargetName="InputBorder" Property="BorderThickness" Value="2"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="InputBorder" Property="Opacity" Value="0.55"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="ComboStyle" TargetType="ComboBox">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#1F2937"/>
            <Setter Property="BorderBrush" Value="#D5DCE8"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="10,4"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
        </Style>

        <Style x:Key="BtnBase" TargetType="Button">
            <Setter Property="Foreground" Value="#1F2937"/>
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#D5DCE8"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Padding" Value="14,8"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="ButtonBorder"
                                Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="7"
                                Padding="{TemplateBinding Padding}">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"
                                              RecognizesAccessKey="True"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ButtonBorder" Property="Opacity" Value="0.88"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="ButtonBorder" Property="Opacity" Value="0.72"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="ButtonBorder" Property="Opacity" Value="0.45"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="BtnBlue" BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#1677E8"/>
            <Setter Property="BorderBrush" Value="#1677E8"/>
            <Setter Property="Foreground" Value="#FFFFFF"/>
        </Style>
        <Style x:Key="BtnRed" BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#FFF1F0"/>
            <Setter Property="BorderBrush" Value="#F2B8B5"/>
            <Setter Property="Foreground" Value="#B42318"/>
        </Style>
        <Style x:Key="BtnGreen" BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#ECFDF3"/>
            <Setter Property="BorderBrush" Value="#ABEFC6"/>
            <Setter Property="Foreground" Value="#087443"/>
        </Style>
        <Style x:Key="BtnGray" BasedOn="{StaticResource BtnBase}" TargetType="Button">
            <Setter Property="Background" Value="#F8FAFC"/>
            <Setter Property="BorderBrush" Value="#D5DCE8"/>
            <Setter Property="Foreground" Value="#344054"/>
        </Style>

        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="#344054"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>

        <Style TargetType="DataGrid">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#344054"/>
            <Setter Property="BorderBrush" Value="#E2E7F0"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="RowBackground" Value="#FFFFFF"/>
            <Setter Property="AlternatingRowBackground" Value="#F8FAFC"/>
            <Setter Property="GridLinesVisibility" Value="Horizontal"/>
            <Setter Property="HorizontalGridLinesBrush" Value="#EDF0F5"/>
            <Setter Property="VerticalGridLinesBrush" Value="#EDF0F5"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="SelectionMode" Value="Single"/>
            <Setter Property="CanUserAddRows" Value="False"/>
            <Setter Property="CanUserDeleteRows" Value="False"/>
            <Setter Property="IsReadOnly" Value="True"/>
            <Setter Property="AutoGenerateColumns" Value="False"/>
            <Setter Property="ColumnHeaderHeight" Value="38"/>
            <Setter Property="RowHeight" Value="31"/>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="#F3F6FA"/>
            <Setter Property="Foreground" Value="#475467"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="11"/>
            <Setter Property="Padding" Value="10,0"/>
            <Setter Property="BorderBrush" Value="#E2E7F0"/>
            <Setter Property="BorderThickness" Value="0,0,1,1"/>
        </Style>

        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="#F0F6FF"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="#DDEEFF"/>
                    <Setter Property="Foreground" Value="#163A63"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="DataGridCell">
            <Setter Property="Padding" Value="10,5"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Foreground" Value="#344054"/>
        </Style>

        <Style TargetType="ProgressBar">
            <Setter Property="Background" Value="#E7EDF5"/>
            <Setter Property="Foreground" Value="#1677E8"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Height" Value="8"/>
        </Style>
    </Window.Resources>

    <Grid Background="{StaticResource BgBrush}">
        <Grid.RowDefinitions>
            <RowDefinition Height="72"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="34"/>
        </Grid.RowDefinitions>

        <!-- APP BAR -->
        <Border Grid.Row="0" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="0,0,0,1">
            <Grid Margin="24,0">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
                    <Border Width="40" Height="40" CornerRadius="10" Background="#EAF3FF" Margin="0,0,14,0">
                        <TextBlock Text="✓" Foreground="#1677E8" FontSize="22" FontWeight="Bold"
                                   HorizontalAlignment="Center" VerticalAlignment="Center"/>
                    </Border>
                    <StackPanel VerticalAlignment="Center">
                        <TextBlock Text="Audit NTFS" Foreground="#101828" FontSize="20" FontWeight="SemiBold"/>
                        <TextBlock Text="Analyse des permissions NTFS et Active Directory" Foreground="#667085" FontSize="11" Margin="0,2,0,0"/>
                    </StackPanel>
                </StackPanel>

                <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
                    <Border Background="#F5F9FF" BorderBrush="#D7E8FF" BorderThickness="1" CornerRadius="8" Padding="11,6" Margin="0,0,8,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Dossiers  " Foreground="#667085" FontSize="11"/>
                            <TextBlock x:Name="BadgeFolders" Text="--" Foreground="#1677E8" FontWeight="Bold" FontSize="11"/>
                        </StackPanel>
                    </Border>
                    <Border Background="#FFFAF3" BorderBrush="#FDE7C2" BorderThickness="1" CornerRadius="8" Padding="11,6" Margin="0,0,8,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Groupes  " Foreground="#667085" FontSize="11"/>
                            <TextBlock x:Name="BadgeGroups" Text="--" Foreground="#B54708" FontWeight="Bold" FontSize="11"/>
                        </StackPanel>
                    </Border>
                    <Border Background="#F0FDF4" BorderBrush="#C7EED5" BorderThickness="1" CornerRadius="8" Padding="11,6" Margin="0,0,8,0">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Utilisateurs  " Foreground="#667085" FontSize="11"/>
                            <TextBlock x:Name="BadgeUsers" Text="--" Foreground="#107C41" FontWeight="Bold" FontSize="11"/>
                        </StackPanel>
                    </Border>
                    <Border Background="#F8FAFC" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="8" Padding="11,6">
                        <StackPanel Orientation="Horizontal">
                            <TextBlock Text="Entrées  " Foreground="#667085" FontSize="11"/>
                            <TextBlock x:Name="BadgeEntries" Text="--" Foreground="#344054" FontWeight="Bold" FontSize="11"/>
                        </StackPanel>
                    </Border>
                </StackPanel>
            </Grid>
        </Border>

        <!-- MAIN -->
        <TabControl Grid.Row="1" Margin="18,16,18,14">
        <TabItem Header="Audit NTFS">
            <Grid Margin="0,0,0,0">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="320"/>
                <ColumnDefinition Width="16"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>

            <!-- CONFIGURATION CARD -->
            <Border Grid.Column="0" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12" Padding="18">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel>
                        <StackPanel Orientation="Horizontal" Margin="0,0,0,16">
                            <Border Width="30" Height="30" Background="#EAF3FF" CornerRadius="8" Margin="0,0,10,0">
                                <TextBlock Text="⚙" Foreground="#1677E8" FontSize="16" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                            </Border>
                            <StackPanel>
                                <TextBlock Text="Paramètres de l'audit" Foreground="#101828" FontSize="16" FontWeight="SemiBold"/>
                                <TextBlock Text="Configurez la source et les options" Foreground="#667085" FontSize="11" Margin="0,2,0,0"/>
                            </StackPanel>
                        </StackPanel>

                        <TextBlock Text="DOSSIER RACINE" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                        <Grid Margin="0,0,0,12">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="42"/>
                            </Grid.ColumnDefinitions>
                            <TextBox x:Name="TxtRootPath" Grid.Column="0" Style="{StaticResource InputStyle}" Margin="0,0,7,0"/>
                            <Button x:Name="BtnBrowse" Grid.Column="1" Style="{StaticResource BtnGray}" Content="..." FontSize="17" Padding="0"/>
                        </Grid>

                        <TextBlock Text="PRÉFIXE DOMAINE" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                        <TextBox x:Name="TxtDomainPrefix" Style="{StaticResource InputStyle}" Text="DOMAINE\" Margin="0,0,0,12"/>

                        <TextBlock Text="FICHIER EXCEL DE SORTIE" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                        <Grid Margin="0,0,0,16">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="42"/>
                            </Grid.ColumnDefinitions>
                            <TextBox x:Name="TxtOutputExcel" Grid.Column="0" Style="{StaticResource InputStyle}" Text="C:\temp\Audit_ACL.xlsx" Margin="0,0,7,0"/>
                            <Button x:Name="BtnBrowseExcel" Grid.Column="1" Style="{StaticResource BtnGray}" Content="..." FontSize="17" Padding="0"/>
                        </Grid>

                        <Border Background="#F8FAFC" BorderBrush="#E8ECF2" BorderThickness="1" CornerRadius="9" Padding="13" Margin="0,0,0,12">
                            <StackPanel>
                                <TextBlock Text="OPTIONS" Foreground="#475467" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,10"/>
                                <CheckBox x:Name="ChkRecursive" Content="Analyse récursive des sous-dossiers" IsChecked="True"/>
                                <CheckBox x:Name="ChkSkipBuiltin" Content="Ignorer les comptes système (BUILTIN)" IsChecked="True"/>
                                <CheckBox x:Name="ChkInheritance" Content="Inclure les droits hérités" IsChecked="True"/>

                                <TextBlock Text="Profondeur d'analyse" Foreground="#667085" FontSize="10" Margin="0,4,0,5"/>
                                <ComboBox x:Name="CmbDepth" Style="{StaticResource ComboStyle}" Height="32" Margin="0,0,0,10">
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

                                <TextBlock Text="Serveur AD / GC (optionnel)" Foreground="#667085" FontSize="10" Margin="0,0,0,5"/>
                                <TextBox x:Name="TxtServer" Style="{StaticResource InputStyle}" Text="" Margin="0,0,0,10"/>

                                <TextBlock Text="Comptes à conserver" Foreground="#667085" FontSize="10" Margin="0,0,0,5"/>
                                <ComboBox x:Name="CmbUserScope" Style="{StaticResource ComboStyle}" Height="32" Margin="0,0,0,5">
                                    <ComboBoxItem>Utilisateurs ordinaires</ComboBoxItem>
                                    <ComboBoxItem>Ordinaires + techniques</ComboBoxItem>
                                    <ComboBoxItem>Tous les comptes</ComboBoxItem>
                                </ComboBox>
                                <TextBlock Text="Ordinaire = adminCount&lt;&gt;1 + conventions adm/svc/sa/gmsa"
                                           Foreground="#98A2B3" FontSize="9" TextWrapping="Wrap" Margin="0,2,0,9"/>

                                <CheckBox x:Name="ChkOpenExcel" Content="Ouvrir Excel après export" IsChecked="True" Margin="0"/>
                            </StackPanel>
                        </Border>

                        <Button x:Name="BtnStart" Style="{StaticResource BtnBlue}" Content="▶  Lancer l'audit"
                                Height="40" Margin="0,0,0,7" FontSize="13"/>
                        <Grid Margin="0,0,0,7">
                            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="7"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                            <Button x:Name="BtnStop" Grid.Column="0" Style="{StaticResource BtnRed}" Content="■  Arrêter" Height="34" IsEnabled="False"/>
                            <Button x:Name="BtnExport" Grid.Column="2" Style="{StaticResource BtnGreen}" Content="↓  Exporter Excel" Height="34" IsEnabled="False"/>
                        </Grid>
                        <Button x:Name="BtnClear" Style="{StaticResource BtnGray}" Content="Effacer les résultats" Height="32" Margin="0,0,0,16"/>

                        <Border Background="#F8FAFC" BorderBrush="#E8ECF2" BorderThickness="1" CornerRadius="9" Padding="13">
                            <StackPanel>
                                <Grid Margin="0,0,0,7">
                                    <TextBlock x:Name="TxtProgressLabel" Text="En attente..." Foreground="#475467" FontSize="11" FontWeight="SemiBold"/>
                                    <TextBlock x:Name="TxtProgressDetail" Text="" Foreground="#98A2B3" FontSize="9" HorizontalAlignment="Right" TextWrapping="Wrap"/>
                                </Grid>
                                <ProgressBar x:Name="ProgressBar" Value="0" Maximum="100"/>
                                <Grid Margin="0,12,0,0">
                                    <StackPanel>
                                        <TextBlock Text="DURÉE" Foreground="#98A2B3" FontSize="9" FontWeight="SemiBold"/>
                                        <TextBlock x:Name="TxtElapsed" Text="00:00:00" Foreground="#1677E8" FontSize="15" FontWeight="Bold" FontFamily="Consolas"/>
                                    </StackPanel>
                                    <StackPanel HorizontalAlignment="Right">
                                        <TextBlock Text="VITESSE" Foreground="#98A2B3" FontSize="9" FontWeight="SemiBold" HorizontalAlignment="Right"/>
                                        <TextBlock x:Name="TxtSpeed" Text="-- /s" Foreground="#B54708" FontSize="15" FontWeight="Bold" FontFamily="Consolas" HorizontalAlignment="Right"/>
                                    </StackPanel>
                                </Grid>
                            </StackPanel>
                        </Border>
                    </StackPanel>
                </ScrollViewer>
            </Border>

            <!-- RESULTS -->
            <Grid Grid.Column="2">
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="10"/>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="10"/>
                    <RowDefinition Height="150"/>
                </Grid.RowDefinitions>

                <!-- FILTER CARD -->
                <Border Grid.Row="0" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12" Padding="14">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="90"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0" Margin="0,0,8,0">
                            <TextBlock Text="DOSSIER" Foreground="#667085" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,4"/>
                            <TextBox x:Name="FilterFolder" Style="{StaticResource InputStyle}" FontSize="12" Height="32"/>
                        </StackPanel>
                        <StackPanel Grid.Column="1" Margin="0,0,8,0">
                            <TextBlock Text="GROUPE" Foreground="#667085" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,4"/>
                            <TextBox x:Name="FilterGroup" Style="{StaticResource InputStyle}" FontSize="12" Height="32"/>
                        </StackPanel>
                        <StackPanel Grid.Column="2" Margin="0,0,8,0">
                            <TextBlock Text="UTILISATEUR" Foreground="#667085" FontSize="9" FontWeight="SemiBold" Margin="0,0,0,4"/>
                            <TextBox x:Name="FilterUser" Style="{StaticResource InputStyle}" FontSize="12" Height="32"/>
                        </StackPanel>
                        <Button x:Name="BtnResetFilters" Grid.Column="3" Style="{StaticResource BtnGray}" Content="Réinitialiser"
                                Height="32" VerticalAlignment="Bottom" FontSize="11"/>
                    </Grid>
                </Border>

                <Border Grid.Row="2" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12" Padding="1">
                    <DataGrid x:Name="DgResults" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Dossier" Binding="{Binding Dossier}" Width="2.3*"/>
                            <DataGridTextColumn Header="Nom complet" Binding="{Binding NomComplet}" Width="1.5*"/>
                            <DataGridTextColumn Header="Accès via" Binding="{Binding AccesVia}" Width="1.5*"/>
                            <DataGridTextColumn Header="Lecture" Binding="{Binding Lecture}" Width="80"/>
                            <DataGridTextColumn Header="Écriture" Binding="{Binding Ecriture}" Width="85"/>
                            <DataGridTextColumn Header="Modification" Binding="{Binding Modification}" Width="105"/>
                            <DataGridTextColumn Header="Suppression" Binding="{Binding Suppression}" Width="105"/>
                            <DataGridTextColumn Header="Contrôle total" Binding="{Binding ControleTotal}" Width="110"/>
                            <DataGridTextColumn Header="Deny" Binding="{Binding DenyDetecte}" Width="70"/>
                        </DataGrid.Columns>
                    </DataGrid>
                </Border>

                <!-- JOURNAL CARD -->
                <Border Grid.Row="4" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12">
                    <Grid>
                        <Grid.RowDefinitions><RowDefinition Height="34"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                        <Border Grid.Row="0" Background="#F8FAFC" CornerRadius="11,11,0,0" BorderBrush="#E8ECF2" BorderThickness="0,0,0,1" Padding="13,0">
                            <Grid>
                                <TextBlock Text="JOURNAL D'EXÉCUTION" VerticalAlignment="Center" Foreground="#475467" FontSize="10" FontWeight="SemiBold"/>
                                <Button x:Name="BtnClearLog" HorizontalAlignment="Right" Style="{StaticResource BtnGray}" Content="Effacer" Padding="9,2" Height="23" FontSize="10"/>
                            </Grid>
                        </Border>
                        <ScrollViewer Grid.Row="1" x:Name="LogScroller" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
                            <TextBlock x:Name="TxtLog" Margin="13,7" FontFamily="Consolas" FontSize="10.5" Foreground="#667085" TextWrapping="NoWrap"/>
                        </ScrollViewer>
                    </Grid>
                </Border>
            </Grid>
        </Grid>

        </TabItem>

        <!-- MEMBRES GROUPE AD : nouvel onglet, logique NTFS inchangée -->
        <TabItem Header="Membres d'un groupe AD">
            <Grid Margin="0,0,0,0">
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="10"/>
                    <RowDefinition Height="*"/>
                    <RowDefinition Height="10"/>
                    <RowDefinition Height="145"/>
                </Grid.RowDefinitions>

                <Border Grid.Row="0" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12" Padding="16">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="2.1*"/>
                            <ColumnDefinition Width="12"/>
                            <ColumnDefinition Width="1.2*"/>
                            <ColumnDefinition Width="12"/>
                            <ColumnDefinition Width="1.2*"/>
                            <ColumnDefinition Width="12"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="GROUPE ACTIVE DIRECTORY" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                            <TextBox x:Name="TxtGroupSearch" Style="{StaticResource InputStyle}" Height="34"/>
                            <TextBlock Text="Nom, sAMAccountName ou DN du groupe" Foreground="#98A2B3" FontSize="9" Margin="2,4,0,0"/>
                        </StackPanel>
                        <StackPanel Grid.Column="2">
                            <TextBlock Text="SERVEUR AD / GC" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                            <TextBox x:Name="TxtGroupServer" Style="{StaticResource InputStyle}" Height="34"/>
                            <TextBlock Text="Vide = détection automatique" Foreground="#98A2B3" FontSize="9" Margin="2,4,0,0"/>
                        </StackPanel>
                        <StackPanel Grid.Column="4">
                            <TextBlock Text="MEMBRES" Foreground="#667085" FontSize="10" FontWeight="SemiBold" Margin="0,0,0,5"/>
                            <ComboBox x:Name="CmbGroupMode" Style="{StaticResource ComboStyle}" Height="34">
                                <ComboBoxItem>Chaîne complète (imbriqués)</ComboBoxItem>
                                <ComboBoxItem>Membres directs uniquement</ComboBoxItem>
                            </ComboBox>
                            <CheckBox x:Name="ChkGroupEnabledOnly" Content="Comptes actifs uniquement" Margin="0,8,0,0"/>
                        </StackPanel>
                        <StackPanel Grid.Column="6" VerticalAlignment="Bottom">
                            <Button x:Name="BtnGroupSearch" Style="{StaticResource BtnBlue}" Content="Rechercher" Height="36" Width="130" Margin="0,0,0,4"/>
                            <StackPanel Orientation="Horizontal">
                                <Button x:Name="BtnGroupExportExcel" Style="{StaticResource BtnGreen}" Content="Exporter Excel" Height="32" Width="130" Margin="0,0,6,0" IsEnabled="False"/>
                                <Button x:Name="BtnGroupExport" Style="{StaticResource BtnGray}" Content="Exporter CSV" Height="32" Width="110" IsEnabled="False"/>
                            </StackPanel>
                        </StackPanel>
                    </Grid>
                </Border>

                <Border Grid.Row="2" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12" Padding="1">
                    <DataGrid x:Name="DgGroupMembers" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Nom complet" Binding="{Binding Nom}" Width="2*"/>
                            <DataGridTextColumn Header="Compte" Binding="{Binding Compte}" Width="1.3*"/>
                            <DataGridTextColumn Header="E-mail" Binding="{Binding Mail}" Width="1.8*"/>
                            <DataGridTextColumn Header="Titre" Binding="{Binding Titre}" Width="1.5*"/>
                            <DataGridTextColumn Header="Actif" Binding="{Binding Actif}" Width="75"/>
                            <DataGridTextColumn Header="DN" Binding="{Binding DistinguishedName}" Width="2.5*"/>
                        </DataGrid.Columns>
                    </DataGrid>
                </Border>

                <Border Grid.Row="4" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="1" CornerRadius="12">
                    <Grid Margin="14">
                        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="8"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                        <Grid>
                            <StackPanel Orientation="Horizontal">
                                <TextBlock Text="RÉSULTAT" Foreground="#667085" FontSize="9" FontWeight="SemiBold"/>
                                <TextBlock x:Name="TxtGroupCount" Text="--" Foreground="#1677E8" FontSize="10" FontWeight="Bold" Margin="8,0,0,0"/>
                            </StackPanel>
                            <TextBlock x:Name="TxtGroupStatus" Text="Prêt - saisissez un groupe et lancez la recherche." Foreground="#667085" FontSize="10" HorizontalAlignment="Right"/>
                        </Grid>
                        <ProgressBar x:Name="GroupProgress" Grid.Row="2" Height="6" Value="0" Maximum="100"/>
                    </Grid>
                </Border>
            </Grid>
        </TabItem>

        </TabControl>
        <!-- STATUS -->
        <Border Grid.Row="2" Background="#FFFFFF" BorderBrush="#E2E7F0" BorderThickness="0,1,0,0">
            <Grid Margin="20,0">
                <TextBlock x:Name="TxtStatus" VerticalAlignment="Center" Foreground="#667085" FontSize="10.5"
                           Text="Prêt - Configurez le chemin racine et lancez l'audit."/>
                <TextBlock HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="#98A2B3" FontSize="9.5"
                           Text="Audit NTFS v7 - Hybride"/>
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

# Contrôles onglet Membres AD
$TxtGroupSearch     = $Window.FindName("TxtGroupSearch")
$TxtGroupServer     = $Window.FindName("TxtGroupServer")
$CmbGroupMode       = $Window.FindName("CmbGroupMode")
$ChkGroupEnabledOnly= $Window.FindName("ChkGroupEnabledOnly")
$BtnGroupSearch     = $Window.FindName("BtnGroupSearch")
$BtnGroupExport     = $Window.FindName("BtnGroupExport")
$BtnGroupExportExcel = $Window.FindName("BtnGroupExportExcel")
$DgGroupMembers     = $Window.FindName("DgGroupMembers")
$TxtGroupCount      = $Window.FindName("TxtGroupCount")
$TxtGroupStatus     = $Window.FindName("TxtGroupStatus")
$GroupProgress      = $Window.FindName("GroupProgress")

$script:GroupResults = New-Object System.Collections.Generic.List[PSCustomObject]
$script:GroupOutputPath = $null
$script:GroupRunspace = $null
$script:GroupPsCmd = $null
$script:GroupAsync = $null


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
    if($script:GroupTimer){$script:GroupTimer.Stop()}
    if($script:GroupAsync){try{$script:SharedState.CancelToken.Cancel()}catch{};try{$script:GroupPsCmd.Stop()}catch{}}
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
        $TxtProgressLabel.Text = if ($script:SharedState.Phase) { "$($script:SharedState.Phase) - $p%" } else { "$p%" }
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

# =============================
# Recherche membres de groupe AD
# =============================
$GroupCode = @'
param(
    [string]$GroupName,
    [string]$Server,
    [bool]$EnabledOnly = $false,
    [bool]$DirectOnly = $false
)

Import-Module ActiveDirectory -ErrorAction Stop
$adParams=@{}
if($Server){$adParams.Server=$Server}

function Escape-LdapFilterValue {
    param([string]$Value)
    if($null -eq $Value){return ''}
    return $Value.Replace('\','\5c').Replace('*','\2a').Replace('(','\28').Replace(')','\29').Replace([char]0,'\00')
}

$group=Get-ADGroup -Identity $GroupName @adParams -ErrorAction Stop
$dn=$group.DistinguishedName
$escaped=Escape-LdapFilterValue $dn

# 1) Recherche LDAP rapide. Le mode imbrique utilise la regle AD "in-chain".
if($DirectOnly){
    $ldap="(&(objectCategory=person)(objectClass=user)(memberOf=$escaped))"
} else {
    $ldap="(&(objectCategory=person)(objectClass=user)(memberOf:1.2.840.113556.1.4.1941:=$escaped))"
}
if($EnabledOnly){$ldap="(&$ldap(!(userAccountControl:1.2.840.113556.1.4.803:=2)))"}

$users=@()
try {
    $users=@(Get-ADUser -LDAPFilter $ldap -Properties DisplayName,Mail,EmailAddress,Title,Enabled,SamAccountName,DistinguishedName @adParams -ErrorAction Stop)
} catch {
    $users=@()
}

# 2) Filet de securite : si LDAP ne retourne rien, Get-ADGroupMember est
#    utilise. Cela couvre notamment les environnements/GC ou la regle in-chain
#    n'est pas disponible ou se comporte differemment.
if($users.Count -eq 0 -and -not $SharedState.CancelToken.IsCancellationRequested){
    try {
        if($DirectOnly){
            $members=@(Get-ADGroupMember -Identity $group @adParams -ErrorAction Stop)
        } else {
            $members=@(Get-ADGroupMember -Identity $group -Recursive @adParams -ErrorAction Stop)
        }

        $userDns=New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach($m in $members){
            if($SharedState.CancelToken.IsCancellationRequested){break}
            if($m.objectClass -eq 'user' -and $m.DistinguishedName){[void]$userDns.Add([string]$m.DistinguishedName)}
        }

        foreach($udn in $userDns){
            if($SharedState.CancelToken.IsCancellationRequested){break}
            try {
                $u=Get-ADUser -Identity $udn -Properties DisplayName,Mail,EmailAddress,Title,Enabled,SamAccountName,DistinguishedName @adParams -ErrorAction Stop
                if(-not $EnabledOnly -or $u.Enabled){$users += $u}
            } catch {}
        }
    } catch {
        $SharedState.ErrorMessage=$_.Exception.Message
    }
}

$out=foreach($u in @($users)){
    if($SharedState.CancelToken.IsCancellationRequested){break}
    [PSCustomObject]@{
        Nom=if($u.DisplayName){$u.DisplayName}else{$u.Name}
        Compte=$u.SamAccountName
        Mail=if($u.Mail){$u.Mail}else{$u.EmailAddress}
        Titre=$u.Title
        Actif=$u.Enabled
        DistinguishedName=$u.DistinguishedName
    }
}

$SharedState.GroupName=$group.Name
$SharedState.GroupResults=@($out | Sort-Object Nom,Compte)
$SharedState.ExitCode=if($SharedState.CancelToken.IsCancellationRequested){99}else{0}
'@

function Complete-GroupUi {
    if(-not $script:GroupAsync){return}
    try{$script:GroupPsCmd.EndInvoke([System.IAsyncResult]$script:GroupAsync)|Out-Null}catch{}
    $results=@($script:GroupState.GroupResults)
    $script:GroupResults.Clear()
    foreach($r in $results){[void]$script:GroupResults.Add($r)}
    $DgGroupMembers.ItemsSource=$null
    $coll=New-Object System.Collections.ObjectModel.ObservableCollection[PSCustomObject]
    foreach($r in ($script:GroupResults|Select-Object -First 50000)){[void]$coll.Add($r)}
    $DgGroupMembers.ItemsSource=$coll
    $TxtGroupCount.Text="$($script:GroupResults.Count) utilisateur(s)"
    $GroupProgress.Value=100
    if($script:GroupState.ExitCode -eq 0){
        if($script:GroupResults.Count -gt 0){$TxtGroupStatus.Text="Groupe : $($script:GroupState.GroupName) - recherche terminée."}
        elseif($script:GroupState.ErrorMessage){$TxtGroupStatus.Text="Aucun membre. Erreur AD : $($script:GroupState.ErrorMessage)"}
        else{$TxtGroupStatus.Text="Aucun utilisateur membre trouvé dans '$($script:GroupState.GroupName)'."}
        $BtnGroupExport.IsEnabled=($script:GroupResults.Count -gt 0); $BtnGroupExportExcel.IsEnabled=($script:GroupResults.Count -gt 0)
    }
    else{$TxtGroupStatus.Text='Recherche annulée.'; $BtnGroupExport.IsEnabled=$false; $BtnGroupExportExcel.IsEnabled=$false}
    try{$script:GroupPsCmd.Dispose()}catch{}; try{$script:GroupRunspace.Close()}catch{}; try{$script:GroupRunspace.Dispose()}catch{}
    $script:GroupPsCmd=$null;$script:GroupRunspace=$null;$script:GroupAsync=$null
}

function Start-GroupSearch {
    if($script:SharedState -and $script:SharedState.IsRunning){[System.Windows.MessageBox]::Show("Un audit NTFS est deja en cours. Terminez-le avant de lancer une recherche AD.",'Audit en cours','OK','Warning')|Out-Null;return}
    $name=$TxtGroupSearch.Text.Trim()
    if(-not $name){[System.Windows.MessageBox]::Show("Saisissez le nom ou le DN d'un groupe AD.",'Groupe manquant','OK','Warning')|Out-Null;return}
    if($script:GroupAsync){return}
    $script:GroupState=[hashtable]::Synchronized(@{CancelToken=(New-Object System.Threading.CancellationTokenSource);ExitCode=$null;GroupResults=$null;GroupName=$null;ErrorMessage=$null})
    $rs=[System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace();$rs.ApartmentState='MTA';$rs.ThreadOptions='ReuseThread';$rs.Open();$rs.SessionStateProxy.SetVariable('SharedState',$script:GroupState)
    $ps=[System.Management.Automation.PowerShell]::Create();$ps.Runspace=$rs;[void]$ps.AddScript($GroupCode);[void]$ps.AddParameter('GroupName',$name);[void]$ps.AddParameter('Server',$TxtGroupServer.Text.Trim());[void]$ps.AddParameter('EnabledOnly',[bool]$ChkGroupEnabledOnly.IsChecked);[void]$ps.AddParameter('DirectOnly',([int]$CmbGroupMode.SelectedIndex -eq 1))
    $script:GroupRunspace=$rs;$script:GroupPsCmd=$ps;$script:GroupAsync=$ps.BeginInvoke()
    $BtnGroupSearch.IsEnabled=$false;$BtnGroupExport.IsEnabled=$false; $BtnGroupExportExcel.IsEnabled=$false;$GroupProgress.IsIndeterminate=$true;$TxtGroupStatus.Text='Recherche AD en cours...'
    $script:GroupTimer.Start()
}

$script:GroupTimer=New-Object System.Windows.Threading.DispatcherTimer
$script:GroupTimer.Interval=[TimeSpan]::FromMilliseconds(250)
$script:GroupTimer.Add_Tick({if($script:GroupAsync -and $script:GroupAsync.IsCompleted){$script:GroupTimer.Stop();$GroupProgress.IsIndeterminate=$false;Complete-GroupUi;$BtnGroupSearch.IsEnabled=$true}})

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

$BtnGroupSearch.Add_Click({ Start-GroupSearch })
function Export-GroupMembers {
    param([ValidateSet('Excel','CSV')][string]$Format)
    $groupRows=@($script:GroupResults)
    if($groupRows.Count -eq 0){[System.Windows.MessageBox]::Show("Aucun membre à exporter.",'Export','OK','Information')|Out-Null;return}
    $dlg=New-Object System.Windows.Forms.SaveFileDialog
    $safe=(($TxtGroupSearch.Text.Trim()) -replace '[^a-zA-Z0-9._-]','_');if(!$safe){$safe='Groupe'}
    if($Format -eq 'Excel'){$dlg.Title='Exporter les membres vers Excel';$dlg.Filter='Classeur Excel (*.xlsx)|*.xlsx';$dlg.FileName="Membres_${safe}.xlsx"}
    else{$dlg.Title='Exporter les membres en CSV';$dlg.Filter='CSV UTF-8 (*.csv)|*.csv';$dlg.FileName="Membres_${safe}.csv"}
    if($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK){return}
    try{
        $rows=@($groupRows|Select-Object @{N='Nom complet';E={[string]$_.Nom}},@{N='Compte';E={[string]$_.Compte}},@{N='E-mail';E={[string]$_.Mail}},@{N='Fonction';E={[string]$_.Titre}},@{N='Actif';E={[string]$_.Actif}},@{N='DN';E={[string]$_.DistinguishedName}})
        if($Format -eq 'CSV'){
            $rows|Export-Csv -LiteralPath $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ';' -Force -ErrorAction Stop
        }else{
            if(-not(Get-Module -ListAvailable -Name ImportExcel)){throw "Le module ImportExcel n'est pas installé. Installez-le avec : Install-Module ImportExcel -Scope CurrentUser"}
            Import-Module ImportExcel -ErrorAction Stop
            $out=$dlg.FileName
            if(Test-Path -LiteralPath $out){Remove-Item -LiteralPath $out -Force -ErrorAction Stop}
            # InputObject explicite : compatible avec les versions courantes d'ImportExcel.
            Export-Excel -InputObject $rows -Path $out -WorksheetName 'Membres' -TableName 'MembresGroupe' -AutoFilter -FreezeTopRow -BoldTopRow -ClearSheet -ErrorAction Stop
            if(-not(Test-Path -LiteralPath $out)){throw 'Le fichier Excel n''a pas été créé.'}
            $fi=Get-Item -LiteralPath $out -ErrorAction Stop
            if($fi.Length -lt 2000){throw "Le fichier Excel généré semble vide ($($fi.Length) octets)."}
        }
        $TxtGroupStatus.Text="Export $Format terminé : $($dlg.FileName)"
        [System.Windows.MessageBox]::Show("Export $Format terminé.`n`n$($groupRows.Count) membre(s) exporté(s).`n`n$($dlg.FileName)",'Export terminé','OK','Information')|Out-Null
    }catch{
        $TxtGroupStatus.Text="Erreur export $Format : $($_.Exception.Message)"
        [System.Windows.MessageBox]::Show("Erreur lors de l'export $Format :`n$($_.Exception.Message)",'Erreur export','OK','Error')|Out-Null
    }
}

$BtnGroupExport.Add_Click({ Export-GroupMembers -Format 'CSV' })
$BtnGroupExportExcel.Add_Click({ Export-GroupMembers -Format 'Excel' })

$BtnStart.Add_Click({ Start-Audit })
$BtnStop.Add_Click({
    if ($script:SharedState -and $script:SharedState.IsRunning) {
        $script:SharedState.CancelToken.Cancel()
        Write-Log "Demande d'annulation envoyee au moteur." 'WARN'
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
$CmbGroupMode.SelectedIndex = 0
$ChkGroupEnabledOnly.IsChecked = $false
$GroupProgress.IsIndeterminate = $false
$CmbUserScope.SelectedIndex = 0
$ChkRecursive.IsChecked = $true
$ChkSkipBuiltin.IsChecked = $true
$ChkInheritance.IsChecked = $true
$ChkOpenExcel.IsChecked = $true
$TxtOutputExcel.Text = 'C:\Reports\Audit-NTFS-v7.xlsx'
$TxtStatus.Text = "Pret - Configurez le chemin racine et lancez l'audit."

[void]$Window.ShowDialog()
