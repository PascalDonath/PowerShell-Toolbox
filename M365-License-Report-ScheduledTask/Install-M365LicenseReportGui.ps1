<#
.SYNOPSIS
    Graphical setup wizard (WPF) for Invoke-M365LicenseReport.ps1.

.DESCRIPTION
    Same result as the console installer Install-M365LicenseReport.ps1, as a wizard:

      Start            install / reconfigure / uninstall, prerequisite check, module install
      Sign in          Microsoft Graph (admin), loads the tenant's licenses
      Licenses         pick licenses, names, thresholds, priority (move up/down)
      Schedule         shortage alerts, report days and hour, check interval
      Account/Webhook  existing service account or create a local one, Teams webhook URL
      Summary          review before anything is changed
      Setup            live progress, DryRun, test report

    All work runs in a background runspace, so the window stays responsive.
    Logic lives in M365LicenseReport.Setup.psm1 (shared with the console installer).

.NOTES
    Run as   : local administrator (the wizard restarts itself elevated and in STA mode if needed)
    Modules  : Microsoft.Graph.Authentication (2.x); the wizard offers to install missing modules
    Graph    : delegated Application.ReadWrite.All, AppRoleAssignment.ReadWrite.All, Organization.Read.All
    Entra    : Privileged Role Administrator + Application Administrator, or Global Administrator
    PS       : Windows PowerShell 5.1 or PowerShell 7+ on Windows

.EXAMPLE
    .\Install-M365LicenseReportGui.ps1

.EXAMPLE
    .\Install-M365LicenseReportGui.ps1 -TenantId 'contoso.onmicrosoft.com'
#>
[CmdletBinding()]
param(
    # --- Defaults shown in the wizard ---
    [string]$InstallPath    = 'C:\Scripts\M365LicenseReport',
    [string]$DataPath       = 'C:\ProgramData\M365LicenseReport',
    [string]$TenantId       = '',
    [string]$AppDisplayName = 'M365 License Report',
    [string]$CertSubject    = 'CN=M365LicenseReport',
    [ValidateRange(1, 5)]
    [int]$CertValidYears    = 2,
    [string]$TaskName       = 'M365 License Report',
    [string]$VaultName      = 'LicReportVault',
    [string]$SecretName     = 'M365LicenseReport-Webhook',
    [string]$DefaultAccount = 'svc-licreport'
)

# --- Constants ---
$InstallScopes     = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'Organization.Read.All')
$ReconfigureScopes = @('Organization.Read.All')
$UninstallScopes   = @('Application.ReadWrite.All')
$ModulePath        = Join-Path $PSScriptRoot 'M365LicenseReport.Setup.psm1'

$ErrorActionPreference = 'Stop'

#region Bootstrap: Windows, elevation, STA

# Files extracted from a downloaded ZIP carry the "from the internet" mark; unblock the siblings once
Get-ChildItem -Path $PSScriptRoot -File -Include *.ps1, *.psm1 -Recurse -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'This wizard requires Windows.' }

$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
$isAdmin   = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$isSta     = [Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'

if (-not $isAdmin -or -not $isSta) {
    # Restart with the same engine, elevated and in STA (required by WPF)
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', "`"$PSCommandPath`"")
    foreach ($kv in $PSBoundParameters.GetEnumerator()) { $argList += "-$($kv.Key)"; $argList += "`"$($kv.Value)`"" }
    $start = @{ FilePath = (Get-Process -Id $PID).Path; ArgumentList = $argList }
    if (-not $isAdmin) { $start.Verb = 'RunAs' }
    Start-Process @start
    return
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Import-Module $ModulePath -Force

# Row type for the license grid (C# 5 syntax for Windows PowerShell 5.1)
if (-not ('M365Lr.Dwm' -as [type])) {
    Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
namespace M365Lr {
    public static class Dwm {
        [DllImport("dwmapi.dll")]
        public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);
    }
    public class SkuRow2 : INotifyPropertyChanged {
        public event PropertyChangedEventHandler PropertyChanged;
        private void Changed(string name) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(name)); }
        private bool _monitor; private string _name; private int _threshold;
        public bool Monitor   { get { return _monitor; }   set { _monitor = value;   Changed("Monitor"); } }
        public string Name    { get { return _name; }      set { _name = value;      Changed("Name"); } }
        public int Threshold  { get { return _threshold; } set { _threshold = value; Changed("Threshold"); } }
        public string Sku     { get; set; }
        public int Available  { get; set; }
        public int Total      { get; set; }
    }
}
'@
}

#endregion


#region Theme (tokens from pascal-donath.de)

function ConvertTo-Hex {
    param([Windows.Media.Color]$Color)
    '#{0:X2}{1:X2}{2:X2}{3:X2}' -f $Color.A, $Color.R, $Color.G, $Color.B
}

function Get-ThemeToken {
    <#
        Default      : dark design of pascal-donath.de
        HighContrast : Windows high contrast colors if that mode is on (respects the user's theme),
                       otherwise a built-in black/white/yellow palette
    #>
    param([ValidateSet('Default', 'HighContrast')][string]$Name)
    if ($Name -eq 'HighContrast') {
        if ([Windows.SystemParameters]::HighContrast) {
            $sc = [Windows.SystemColors]
            $win = ConvertTo-Hex $sc::WindowColor; $txt = ConvertTo-Hex $sc::WindowTextColor
            $hi = ConvertTo-Hex $sc::HighlightColor; $hiTxt = ConvertTo-Hex $sc::HighlightTextColor
            $link = ConvertTo-Hex $sc::HotTrackColor
        }
        else {
            $win = '#FF000000'; $txt = '#FFFFFFFF'; $hi = '#FF1AEBFF'; $hiTxt = '#FF000000'; $link = '#FFFFFF00'
        }
        return @{
            Bg = $win; Tint = $win; Surface = $win; InputBg = $win
            Border = $txt; BorderStrong = $txt; InputBorder = $txt
            Text = $txt; Muted = $txt; Link = $link
            Accent = $hi; AccentHover = $hi; AccentContrast = $hiTxt; AccentSoft = $win; Focus = $link
            SelBg = $hi; SelText = $hiTxt; StepActiveBg = $hi; StepActiveText = $hiTxt
            Error = $txt; ErrorSoft = $win; Success = $txt; SuccessSoft = $win; Warn = $txt; WarnSoft = $win
            LogBg = $win; LogText = $txt; Thumb = $txt
        }
    }
    return @{
        Bg = '#0D1017'; Tint = '#121722'; Surface = '#1A1F2B'; InputBg = '#121722'
        Border = '#14FFFFFF'; BorderStrong = '#29FFFFFF'; InputBorder = '#8A93A6'
        Text = '#EEF1F7'; Muted = '#AEB6C6'; Link = '#7FB0FF'
        Accent = '#7FB0FF'; AccentHover = '#A3C7FF'; AccentContrast = '#0B1426'; AccentSoft = '#247FB0FF'; Focus = '#A3C7FF'
        SelBg = '#337FB0FF'; SelText = '#EEF1F7'; StepActiveBg = '#247FB0FF'; StepActiveText = '#A3C7FF'
        Error = '#FF9EAC'; ErrorSoft = '#26FF9EAC'; Success = '#7DDC9A'; SuccessSoft = '#267DDC9A'; Warn = '#F2C27A'; WarnSoft = '#26F2C27A'
        LogBg = '#0B0E14'; LogText = '#EEF1F7'; Thumb = '#40FFFFFF'
    }
}

$ThemeName = if ([Windows.SystemParameters]::HighContrast) { 'HighContrast' } else { 'Default' }
$T = Get-ThemeToken -Name $ThemeName
# Every color is a window resource, used via DynamicResource, so the theme can switch at runtime
$BrushXaml = ($T.GetEnumerator() | Sort-Object Key | ForEach-Object { "    <SolidColorBrush x:Key=`"$($_.Key)`" Color=`"$($_.Value)`"/>" }) -join "`n"
function New-ThemeBrush {
    <# Frozen SolidColorBrush from a hex token (explicit types, no implicit conversion). #>
    param([Parameter(Mandatory)][string]$Hex)
    $color = [Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($Hex)
    $brush = [Windows.Media.SolidColorBrush]::new($color)
    $brush.Freeze()
    return , $brush
}

function Get-Brush {
    param([string]$Key)
    $value = $window.Resources[$Key]
    if ($value -is [Windows.Media.Brush]) { return , $value }
    return , (New-ThemeBrush -Hex $script:T[$Key])
}

#endregion

#region XAML

[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="M365 License Report - Setup" Width="1000" Height="700" MinWidth="880" MinHeight="620"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13.5"
        Background="{DynamicResource Bg}" Foreground="{DynamicResource Text}" UseLayoutRounding="True" TextOptions.TextFormattingMode="Display">
  <Window.Resources>
$BrushXaml

    <!-- Keyboard focus: 2px outline like :focus-visible on pascal-donath.de -->
    <Style x:Key="FocusRing">
      <Setter Property="Control.Template">
        <Setter.Value>
          <ControlTemplate>
            <Rectangle Margin="-3" Stroke="{DynamicResource Focus}" StrokeThickness="2" RadiusX="9" RadiusY="9" SnapsToDevicePixels="True"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <ControlTemplate x:Key="BtnTemplate" TargetType="Button">
      <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
              BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" SnapsToDevicePixels="True">
        <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True"/>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter TargetName="Bd" Property="Background" Value="{DynamicResource AccentSoft}"/>
          <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Accent}"/>
        </Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.85"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>

    <ControlTemplate x:Key="PrimaryTemplate" TargetType="Button">
      <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
              BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" SnapsToDevicePixels="True">
        <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="True"/>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
          <Setter TargetName="Bd" Property="Background" Value="{DynamicResource AccentHover}"/>
          <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource AccentHover}"/>
        </Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Opacity" Value="0.85"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>

    <Style TargetType="Button">
      <Setter Property="Template" Value="{StaticResource BtnTemplate}"/>
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinWidth" Value="88"/>
      <Setter Property="MinHeight" Value="38"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
    </Style>
    <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Template" Value="{StaticResource PrimaryTemplate}"/>
      <Setter Property="Background" Value="{DynamicResource Accent}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="Foreground" Value="{DynamicResource AccentContrast}"/>
    </Style>

    <!-- Text inputs: input borders meet 3:1 non-text contrast (WCAG 1.4.11) -->
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="{DynamicResource InputBg}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="CaretBrush" Value="{DynamicResource Text}"/>
      <Setter Property="SelectionBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="Padding" Value="8,6"/>
      <Setter Property="Margin" Value="0,2,0,10"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Focus}"/>
                <Setter TargetName="Bd" Property="BorderThickness" Value="2"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="PasswordBox">
      <Setter Property="Background" Value="{DynamicResource InputBg}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="CaretBrush" Value="{DynamicResource Text}"/>
      <Setter Property="SelectionBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="Padding" Value="8,6"/>
      <Setter Property="Margin" Value="0,2,0,10"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="PasswordBox">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Focus}"/>
                <Setter TargetName="Bd" Property="BorderThickness" Value="2"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- ComboBox: own template, the system one ignores dark colors -->
    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Padding" Value="10,6"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBoxItem">
            <Border x:Name="Bd" Background="Transparent" Padding="{TemplateBinding Padding}" CornerRadius="4">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsHighlighted" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SelBg}"/>
                <Setter Property="Foreground" Value="{DynamicResource SelText}"/>
              </Trigger>
              <Trigger Property="IsSelected" Value="True"><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Margin" Value="0,2,0,10"/>
      <Setter Property="MinHeight" Value="36"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ComboBox">
            <Grid>
              <ToggleButton Focusable="False" ClickMode="Press" Cursor="Hand"
                            IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <Border x:Name="Bd" Background="{DynamicResource InputBg}" BorderBrush="{DynamicResource InputBorder}" BorderThickness="1" CornerRadius="6">
                      <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0" Data="M0,0 L5,5 L10,0"
                            Stroke="{DynamicResource Text}" StrokeThickness="1.6"/>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter IsHitTestVisible="False" Margin="10,6,32,6" VerticalAlignment="Center"
                                Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"
                                ContentStringFormat="{TemplateBinding SelectionBoxItemStringFormat}"/>
              <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="None">
                <Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource InputBorder}" BorderThickness="1" CornerRadius="6" Padding="4" Margin="0,2,0,0"
                        MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="280">
                  <ScrollViewer><ItemsPresenter/></ScrollViewer>
                </Border>
              </Popup>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Margin" Value="0,5,18,5"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" BorderThickness="1.5" BorderBrush="{DynamicResource InputBorder}" Background="{DynamicResource InputBg}" VerticalAlignment="Center">
                <Path x:Name="Mark" Data="M3,8 L6.5,11.5 L12,4" Stroke="{DynamicResource AccentContrast}" StrokeThickness="2"
                      StrokeStartLineCap="Round" StrokeEndLineCap="Round" Visibility="Collapsed"/>
              </Border>
              <ContentPresenter x:Name="Content" Margin="8,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="True"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Box" Property="Background" Value="{DynamicResource Accent}"/>
                <Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/>
                <Setter TargetName="Mark" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource Accent}"/></Trigger>
              <Trigger Property="Content" Value="{x:Null}"><Setter TargetName="Content" Property="Margin" Value="0"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Margin" Value="0,5,0,5"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <Grid Width="18" Height="18" VerticalAlignment="Center">
                <Ellipse x:Name="Ring" Stroke="{DynamicResource InputBorder}" StrokeThickness="1.5" Fill="{DynamicResource InputBg}"/>
                <Ellipse x:Name="Dot" Width="8" Height="8" Fill="{DynamicResource Accent}" Visibility="Collapsed"/>
              </Grid>
              <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="True"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Ring" Property="Stroke" Value="{DynamicResource Accent}"/>
                <Setter TargetName="Dot" Property="Visibility" Value="Visible"/>
              </Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ring" Property="Stroke" Value="{DynamicResource Accent}"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="Expander">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Expander">
            <StackPanel>
              <ToggleButton x:Name="Hdr" Cursor="Hand" FocusVisualStyle="{StaticResource FocusRing}" HorizontalAlignment="Left"
                            IsChecked="{Binding IsExpanded, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"
                            Content="{TemplateBinding Header}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="ToggleButton">
                    <StackPanel Orientation="Horizontal" Background="Transparent" Margin="0,4">
                      <Path x:Name="Chev" Data="M0,0 L4.5,4.5 L0,9" Stroke="{DynamicResource Link}" StrokeThickness="1.8" VerticalAlignment="Center"
                            Margin="2,0,10,0" RenderTransformOrigin="0.5,0.5">
                        <Path.RenderTransform><RotateTransform Angle="0"/></Path.RenderTransform>
                      </Path>
                      <ContentPresenter VerticalAlignment="Center" TextElement.Foreground="{DynamicResource Link}" TextElement.FontWeight="SemiBold"/>
                    </StackPanel>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsChecked" Value="True">
                        <Setter TargetName="Chev" Property="RenderTransform"><Setter.Value><RotateTransform Angle="90"/></Setter.Value></Setter>
                      </Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter x:Name="Body" Visibility="Collapsed"/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsExpanded" Value="True"><Setter TargetName="Body" Property="Visibility" Value="Visible"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Slim scrollbars -->
    <ControlTemplate x:Key="ThumbTemplate" TargetType="Thumb">
      <Border CornerRadius="4" Background="{DynamicResource Thumb}" Margin="2"/>
    </ControlTemplate>
    <Style TargetType="ScrollBar">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="Width" Value="12"/>
      <Setter Property="MinWidth" Value="12"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Track x:Name="PART_Track" IsDirectionReversed="True">
              <Track.Thumb><Thumb Template="{StaticResource ThumbTemplate}"/></Track.Thumb>
            </Track>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Width" Value="Auto"/>
          <Setter Property="MinWidth" Value="0"/>
          <Setter Property="Height" Value="12"/>
          <Setter Property="MinHeight" Value="12"/>
          <Setter Property="Template">
            <Setter.Value>
              <ControlTemplate TargetType="ScrollBar">
                <Track x:Name="PART_Track" IsDirectionReversed="False">
                  <Track.Thumb><Thumb Template="{StaticResource ThumbTemplate}"/></Track.Thumb>
                </Track>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Trigger>
      </Style.Triggers>
    </Style>

    <Style TargetType="ToolTip">
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource InputBorder}"/>
      <Setter Property="Padding" Value="8,4"/>
    </Style>
    <Style TargetType="Hyperlink">
      <Setter Property="Foreground" Value="{DynamicResource Link}"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Foreground" Value="{DynamicResource Accent}"/>
      <Setter Property="Background" Value="{DynamicResource Tint}"/>
      <Setter Property="BorderThickness" Value="0"/>
    </Style>

    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background" Value="{DynamicResource Tint}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Border}"/>
      <Setter Property="BorderThickness" Value="0,0,0,1"/>
      <Setter Property="Padding" Value="8,8"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="DataGridColumnHeader">
            <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}">
              <ContentPresenter VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="DataGridRow">
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderThickness" Value="0"/>
    </Style>

    <Style x:Key="H1" TargetType="TextBlock">
      <Setter Property="FontFamily" Value="Segoe UI Variable Display, Segoe UI"/>
      <Setter Property="FontSize" Value="24"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,0,0,6"/>
    </Style>
    <Style x:Key="Lead" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="Margin" Value="0,0,0,18"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,6,0,0"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="Margin" Value="0,0,0,8"/>
    </Style>
    <Style x:Key="Step" TargetType="TextBlock">
      <Setter Property="FontSize" Value="14"/>
    </Style>
    <Style x:Key="StepPill" TargetType="Border">
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="12,8"/>
      <Setter Property="Margin" Value="0,1"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Border}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="12"/>
      <Setter Property="Padding" Value="18"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.ColumnDefinitions>
      <ColumnDefinition Width="220"/>
      <ColumnDefinition Width="*"/>
    </Grid.ColumnDefinitions>

    <!-- Sidebar -->
    <Border Grid.Column="0" Background="{DynamicResource Tint}" BorderBrush="{DynamicResource Border}" BorderThickness="0,0,1,0">
      <DockPanel Margin="18,24,16,20">
        <StackPanel DockPanel.Dock="Top">
          <StackPanel Margin="12,0,0,28">
            <TextBlock Text="M365 License Report" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="17" FontWeight="SemiBold" TextWrapping="Wrap"/>
            <TextBlock Text="Setup" Foreground="{DynamicResource Muted}" FontSize="12.5"/>
          </StackPanel>
          <Border x:Name="StepBg0" Style="{StaticResource StepPill}"><TextBlock x:Name="Step0" Text="1   Start" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg1" Style="{StaticResource StepPill}"><TextBlock x:Name="Step1" Text="2   Sign in" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg2" Style="{StaticResource StepPill}"><TextBlock x:Name="Step2" Text="3   Licenses" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg3" Style="{StaticResource StepPill}"><TextBlock x:Name="Step3" Text="4   Schedule" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg4" Style="{StaticResource StepPill}"><TextBlock x:Name="Step4" Text="5   App and account" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg5" Style="{StaticResource StepPill}"><TextBlock x:Name="Step5" Text="6   Summary" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg6" Style="{StaticResource StepPill}"><TextBlock x:Name="Step6" Text="7   Setup" Style="{StaticResource Step}"/></Border>
        </StackPanel>
        <StackPanel DockPanel.Dock="Bottom" VerticalAlignment="Bottom" Margin="4,0,0,0">
          <CheckBox x:Name="ChkContrast" Content="High contrast" FontWeight="SemiBold" Margin="0,0,0,18"
                    ToolTip="Switch to a high contrast color scheme (follows Windows if high contrast is turned on there)"/>
          <TextBlock Foreground="{DynamicResource Muted}" FontSize="12" TextWrapping="Wrap" Margin="0,0,0,14"
                     Text="App-only Graph access with certificate. Webhook URL stored in the service account's SecretStore."/>
          <TextBlock FontSize="12.5" Margin="0,0,0,4">
            <Hyperlink x:Name="LnkDocs" NavigateUri="https://github.com/PascalDonath/PowerShell-Toolbox/tree/main/M365-License-Report-ScheduledTask" FontWeight="SemiBold">Documentation</Hyperlink>
          </TextBlock>
          <TextBlock FontSize="12" Foreground="{DynamicResource Muted}" TextWrapping="Wrap">
            <Run Text="by Pascal Donath &#xB7; "/><Hyperlink x:Name="LnkSite" NavigateUri="https://tools.pascal-donath.de/">tools.pascal-donath.de</Hyperlink>
          </TextBlock>
        </StackPanel>
      </DockPanel>
    </Border>

    <!-- Content -->
    <Grid Grid.Column="1" Margin="32,26,32,20">
      <Grid.RowDefinitions>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <!-- Page 0: Start -->
      <ScrollViewer x:Name="Page0" VerticalScrollBarVisibility="Auto">
        <StackPanel>
          <TextBlock Text="Welcome" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="This wizard sets up license monitoring for Microsoft 365: Teams alerts when a license runs low and a scheduled report. Nothing is changed before the summary page."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="What do you want to do?" Style="{StaticResource Label}" Margin="0,0,0,6"/>
              <RadioButton x:Name="RbInstall" Content="Install - certificate, app registration, scheduled task" IsChecked="True" GroupName="Mode"/>
              <RadioButton x:Name="RbReconfigure" Content="Change licenses, thresholds, priority or schedule" GroupName="Mode"/>
              <RadioButton x:Name="RbRenew" Content="Renew certificate - new certificate for the existing app registration" GroupName="Mode"/>
              <RadioButton x:Name="RbUninstall" Content="Uninstall - remove task, app registration, certificate and files" GroupName="Mode"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Prerequisites" Style="{StaticResource Label}" Margin="0,0,0,6"/>
              <TextBlock x:Name="PreAdmin" Margin="0,2"/>
              <TextBlock x:Name="PreGraph" Margin="0,2"/>
              <TextBlock x:Name="PreEngine" Margin="0,2,0,8" TextWrapping="Wrap"/>
              <TextBlock Text="PowerShell for the scheduled task" Style="{StaticResource Label}"/>
              <ComboBox x:Name="CmbEngine" AutomationProperties.Name="PowerShell for the scheduled task" Width="280" HorizontalAlignment="Left">
                <ComboBoxItem Content="Windows PowerShell 5.1 (powershell.exe)" Tag="powershell" IsSelected="True"/>
                <ComboBoxItem Content="PowerShell 7 (pwsh.exe)" Tag="pwsh"/>
              </ComboBox>
              <Button x:Name="BtnModules" Content="Install missing modules" HorizontalAlignment="Left" Visibility="Collapsed"/>
              <StackPanel x:Name="PnlPwshHint" Visibility="Collapsed" Margin="0,4,0,0">
                <TextBlock Style="{StaticResource Hint}"
                           Text="The scheduled task needs PowerShell 7 installed for all users. The Microsoft Store version is not enough, and since 7.7 Microsoft ships PowerShell only in that per-user format (MSIX). This command installs the latest 7.6 LTS for all users next to it. Run it in an elevated console, then click Check again."/>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBox x:Name="TxtPwshCmd" Grid.Column="0" IsReadOnly="True" FontFamily="Consolas" FontSize="12.5" Padding="8,6" VerticalContentAlignment="Center"
                           ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"
                           AutomationProperties.Name="Install command for PowerShell 7"/>
                  <Button x:Name="BtnCopyPwshCmd" Grid.Column="1" Content="Copy" Margin="8,0,0,0"/>
                  <Button x:Name="BtnRecheckPwsh" Grid.Column="2" Content="Check again" Margin="8,0,0,0"/>
                </Grid>
              </StackPanel>
            </StackPanel>
          </Border>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 1: Sign in -->
      <ScrollViewer x:Name="Page1" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
        <StackPanel>
          <TextBlock Text="Sign in to Microsoft 365" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="Sign in with an administrator of the tenant you want to monitor. A browser window opens for the sign-in."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <Button x:Name="BtnSignIn" Content="Sign in with Microsoft" Style="{StaticResource Primary}" HorizontalAlignment="Left"
                      FontSize="14" Padding="22,10" MinWidth="240"/>
              <TextBlock x:Name="TxtScopes" Style="{StaticResource Hint}" Margin="0,10,0,0"/>
            </StackPanel>
          </Border>
          <Border x:Name="BrdSignInStatus" CornerRadius="8" Padding="14,10" Background="{DynamicResource Tint}" BorderBrush="{DynamicResource Border}" BorderThickness="1" Margin="0,0,0,12">
            <TextBlock x:Name="TxtSignInStatus" TextWrapping="Wrap" Text="Not signed in yet."/>
          </Border>
          <TextBlock x:Name="TxtSignInNote" Visibility="Collapsed" Style="{StaticResource Hint}" FontSize="13" Margin="2,-4,0,14"/>
          <Expander x:Name="ExpSignInOptions" Header="Other tenant or sign-in method">
            <StackPanel Margin="0,8,0,0">
              <TextBlock Text="Tenant" Style="{StaticResource Label}" Margin="0"/>
              <TextBlock Style="{StaticResource Hint}" Text="Only needed if your admin account belongs to another tenant (e.g. guest admin at a customer). Domain, tenant ID or admin e-mail address. Empty = home tenant of the account."/>
              <TextBox x:Name="TxtTenant" AutomationProperties.Name="Tenant" Width="420" HorizontalAlignment="Left" Margin="0,0,0,12"/>
              <CheckBox x:Name="ChkDeviceCode" Content="Use device code sign-in (if no browser window opens)"/>
              <TextBlock Style="{StaticResource Hint}" Text="The code is shown in the console window behind this wizard. Enter it at microsoft.com/devicelogin. Conditional Access may block this method."/>
            </StackPanel>
          </Expander>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 2: Licenses -->
      <Grid x:Name="Page2" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
          <TextBlock Text="Licenses" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Margin="0,0,0,10" TextWrapping="Wrap">
            <Run Text="Tick the licenses to monitor. Display name and threshold are editable. An alert is sent when available units drop to the threshold or below (-1 = report only, 0 = alert when none left)."/>
            <LineBreak/>
            <Run Text="Drag rows at "/><Run Text="&#x2630;" FontWeight="Bold"/><Run Text=" or use Up/Down: the report lists the licenses in this order."/>
          </TextBlock>
          <TextBlock x:Name="TxtLicCount" HorizontalAlignment="Right" Foreground="{DynamicResource Muted}" Margin="0,0,0,6"/>
        </StackPanel>
        <DataGrid x:Name="GridSkus" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False"
                  CanUserSortColumns="False" CanUserReorderColumns="False" IsReadOnly="True" SelectionMode="Single" SelectionUnit="FullRow"
                  HeadersVisibility="Column" GridLinesVisibility="Horizontal" AllowDrop="True"
                  HorizontalGridLinesBrush="{DynamicResource Border}" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Border}" Foreground="{DynamicResource Text}" RowHeight="40"
                  AutomationProperties.Name="Licenses">
          <DataGrid.Resources>
            <Style TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}">
              <Setter Property="Margin" Value="0,4,8,4"/>
              <Setter Property="Padding" Value="6,2"/>
            </Style>
            <Style TargetType="DataGridCell">
              <Setter Property="BorderThickness" Value="0"/>
              <Setter Property="VerticalContentAlignment" Value="Center"/>
              <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                  <Setter Property="Background" Value="{DynamicResource SelBg}"/>
                  <Setter Property="Foreground" Value="{DynamicResource SelText}"/>
                </Trigger>
              </Style.Triggers>
            </Style>
          </DataGrid.Resources>
          <DataGrid.Columns>
            <DataGridTemplateColumn Width="34">
              <DataGridTemplateColumn.CellTemplate>
                <DataTemplate>
                  <Border Tag="grip" Background="Transparent" Cursor="SizeNS" ToolTip="Drag to reorder (keyboard: Alt+Up / Alt+Down)">
                    <TextBlock Tag="grip" Text="&#x2630;" Foreground="{DynamicResource Muted}" FontSize="15" HorizontalAlignment="Center" VerticalAlignment="Center"/>
                  </Border>
                </DataTemplate>
              </DataGridTemplateColumn.CellTemplate>
            </DataGridTemplateColumn>
            <DataGridTemplateColumn Header="Monitor" Width="66">
              <DataGridTemplateColumn.CellTemplate>
                <DataTemplate>
                  <CheckBox IsChecked="{Binding Monitor, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding Name, StringFormat='Monitor {0}'}" HorizontalAlignment="Center" VerticalAlignment="Center" Margin="0"/>
                </DataTemplate>
              </DataGridTemplateColumn.CellTemplate>
            </DataGridTemplateColumn>
            <DataGridTemplateColumn Header="Display name (editable)" Width="*">
              <DataGridTemplateColumn.CellTemplate>
                <DataTemplate>
                  <TextBox Text="{Binding Name, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding Sku, StringFormat='Display name for {0}'}"/>
                </DataTemplate>
              </DataGridTemplateColumn.CellTemplate>
            </DataGridTemplateColumn>
            <DataGridTextColumn Header="SKU" Binding="{Binding Sku}" Width="170">
              <DataGridTextColumn.ElementStyle>
                <!-- Color on the cell text: columns are not in the element tree, so DynamicResource on the column itself would not resolve -->
                <Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Foreground" Value="{DynamicResource Muted}"/></Style>
              </DataGridTextColumn.ElementStyle>
            </DataGridTextColumn>
            <DataGridTextColumn Header="Available" Binding="{Binding Available}" Width="72">
              <DataGridTextColumn.ElementStyle>
                <Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
              </DataGridTextColumn.ElementStyle>
            </DataGridTextColumn>
            <DataGridTextColumn Header="Total" Binding="{Binding Total}" Width="62">
              <DataGridTextColumn.ElementStyle>
                <Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
              </DataGridTextColumn.ElementStyle>
            </DataGridTextColumn>
            <DataGridTemplateColumn Header="Threshold" Width="84">
              <DataGridTemplateColumn.CellTemplate>
                <DataTemplate>
                  <TextBox Text="{Binding Threshold, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" TextAlignment="Right" AutomationProperties.Name="{Binding Name, StringFormat='Threshold for {0}'}"
                           ToolTip="Alert when available is at or below this value. -1 = report only"/>
                </DataTemplate>
              </DataGridTemplateColumn.CellTemplate>
            </DataGridTemplateColumn>
          </DataGrid.Columns>
        </DataGrid>
        <StackPanel Grid.Row="2" Orientation="Horizontal" Margin="0,10,0,0">
          <Button x:Name="BtnAll" Content="Select all" MinWidth="0"/>
          <Button x:Name="BtnPaid" Content="Paid only" MinWidth="0" ToolTip="Select all licenses except free/viral ones (10,000 units and more)"/>
          <Button x:Name="BtnNone" Content="None" MinWidth="0" Margin="0,0,20,0"/>
          <Button x:Name="BtnUp" Content="&#x25B2;  Up" ToolTip="Move selected row up"/>
          <Button x:Name="BtnDown" Content="&#x25BC;  Down" ToolTip="Move selected row down"/>
          <Button x:Name="BtnSuggest" Content="Suggest thresholds" ToolTip="5 % of purchased units, free licenses report only" Margin="12,0,0,0"/>
        </StackPanel>
      </Grid>

      <!-- Page 3: Schedule -->
      <ScrollViewer x:Name="Page3" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
        <StackPanel>
          <TextBlock Text="Alerts and report" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="Alerts are sent once per license when it reaches its threshold and re-armed when it recovers. The report lists all monitored licenses."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <CheckBox x:Name="ChkAlerts" Content="Send shortage alerts" IsChecked="True" FontWeight="SemiBold"/>
              <CheckBox x:Name="ChkReport" Content="Send a scheduled full report" IsChecked="True" FontWeight="SemiBold" Margin="0,12,0,4"/>
              <StackPanel x:Name="PnlReport" Margin="24,4,0,0">
                <TextBlock Text="Days" Style="{StaticResource Label}"/>
                <WrapPanel Margin="0,4,0,8">
                  <CheckBox x:Name="DayMonday" Content="Mon" IsChecked="True"/>
                  <CheckBox x:Name="DayTuesday" Content="Tue"/>
                  <CheckBox x:Name="DayWednesday" Content="Wed"/>
                  <CheckBox x:Name="DayThursday" Content="Thu"/>
                  <CheckBox x:Name="DayFriday" Content="Fri"/>
                  <CheckBox x:Name="DaySaturday" Content="Sat"/>
                  <CheckBox x:Name="DaySunday" Content="Sun"/>
                </WrapPanel>
                <TextBlock Text="From (local time of this computer)" Style="{StaticResource Label}"/>
                <ComboBox x:Name="CmbHour" AutomationProperties.Name="Report hour" Width="120" HorizontalAlignment="Left"/>
              </StackPanel>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Check interval" Style="{StaticResource Label}"/>
              <TextBlock x:Name="TxtIntervalHint" Style="{StaticResource Hint}" Text="How often the task checks for shortages. Determines how fast an alert arrives."/>
              <StackPanel Orientation="Horizontal">
                <ComboBox x:Name="CmbInterval" Width="170" AutomationProperties.Name="Check interval"/>
                <TextBox x:Name="TxtIntervalCustom" Width="90" MaxLength="5" Margin="8,0,0,0" Visibility="Collapsed" VerticalContentAlignment="Center"
                         Height="{Binding ActualHeight, ElementName=CmbInterval}" AutomationProperties.Name="Custom check interval in minutes"/>
                <TextBlock x:Name="LblIntervalUnit" Text="minutes (5 to 44640)" Margin="8,0,0,0" VerticalAlignment="Center" Visibility="Collapsed"
                           Foreground="{DynamicResource Muted}"/>
              </StackPanel>
            </StackPanel>
          </Border>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 4: Account and webhook -->
      <ScrollViewer x:Name="Page4" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
        <StackPanel>
          <TextBlock Text="App, service account and webhook" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="Names follow your conventions. The scheduled task runs as a dedicated account that gets read access to the certificate key and the scripts, nothing else."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="App registration name in Entra ID" Style="{StaticResource Label}" Margin="0"/>
              <TextBlock Style="{StaticResource Hint}" Text="Shown in Enterprise apps, sign-in logs and audit logs. Adjust it to your naming convention, e.g. APP-M365-LicenseReport-PRD."/>
              <TextBox x:Name="TxtAppName" AutomationProperties.Name="App registration name" Width="420" HorizontalAlignment="Left" Margin="0"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <RadioButton x:Name="RbAccNew" Content="Create a new local account" IsChecked="True" GroupName="Acc"/>
              <RadioButton x:Name="RbAccExisting" Content="Use an existing account (local or domain)" GroupName="Acc"/>
              <TextBlock x:Name="LblAccount" Text="Account name" Style="{StaticResource Label}" Margin="0,12,0,0"/>
              <TextBox x:Name="TxtAccount" AutomationProperties.Name="Service account name" Width="320" HorizontalAlignment="Left"/>
              <TextBlock Text="Password" Style="{StaticResource Label}"/>
              <PasswordBox x:Name="PwdAccount" AutomationProperties.Name="Service account password" Width="320" HorizontalAlignment="Left"/>
              <StackPanel x:Name="PnlPwd2">
                <TextBlock Text="Repeat password" Style="{StaticResource Label}"/>
                <PasswordBox x:Name="PwdAccount2" AutomationProperties.Name="Repeat service account password" Width="320" HorizontalAlignment="Left"/>
              </StackPanel>
              <TextBlock x:Name="TxtAccHint" Style="{StaticResource Hint}"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Teams webhook URL" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="Teams channel > ... > Workflows > 'Send webhook alerts to a channel' > copy the URL. Anyone with the URL can post to the channel, so it is hidden here and stored encrypted."/>
              <PasswordBox x:Name="PwdWebhook" AutomationProperties.Name="Teams webhook URL" HorizontalAlignment="Stretch"/>
            </StackPanel>
          </Border>
          <Border x:Name="CardCert" Style="{StaticResource Card}" Visibility="Collapsed">
            <StackPanel>
              <TextBlock Text="Certificate" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="A valid certificate from an earlier installation exists on this computer. Reusing it keeps the app registration unchanged. A new one replaces it in the app registration."/>
              <RadioButton x:Name="RbCertReuse" GroupName="Cert" IsChecked="True"/>
              <RadioButton x:Name="RbCertNew" GroupName="Cert" Content="Create a new certificate (lifetime under Advanced)"/>
            </StackPanel>
          </Border>
          <Expander Header="Advanced" Margin="0,0,0,12">
            <Border Style="{StaticResource Card}" Margin="0,8,0,0">
              <StackPanel>
                <TextBlock Text="Install path" Style="{StaticResource Label}"/>
                <TextBox x:Name="TxtInstallPath" AutomationProperties.Name="Install path"/>
                <TextBlock Text="Data path (state, logs)" Style="{StaticResource Label}"/>
                <TextBox x:Name="TxtDataPath" AutomationProperties.Name="Data path"/>
                <TextBlock Text="Certificate lifetime (years)" Style="{StaticResource Label}"/>
                <ComboBox x:Name="CmbCertYears" ItemStringFormat="{}{0} years" AutomationProperties.Name="Certificate lifetime in years" Width="120" HorizontalAlignment="Left"/>
              </StackPanel>
            </Border>
          </Expander>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 5: Summary -->
      <Grid x:Name="Page5" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
          <TextBlock Text="Summary" Style="{StaticResource H1}"/>
          <TextBlock x:Name="TxtSummaryLead" Style="{StaticResource Lead}" Margin="0,0,0,10"/>
        </StackPanel>
        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Focusable="False">
          <StackPanel x:Name="PnlSummary" Margin="0,0,6,0" AutomationProperties.Name="Summary"/>
        </ScrollViewer>
        <StackPanel Grid.Row="2" Margin="0,10,0,0">
          <CheckBox x:Name="ChkDryRun" Content="Run a test as the service account afterwards (DryRun, nothing posted to Teams)" IsChecked="True"/>
        </StackPanel>
      </Grid>

      <!-- Page 6: Progress -->
      <Grid x:Name="Page6" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
          <TextBlock x:Name="TxtProgressTitle" Text="Setting up..." Style="{StaticResource H1}"/>
          <ProgressBar x:Name="PrgMain" Height="6" IsIndeterminate="True" Margin="0,4,0,12" AutomationProperties.Name="Setup progress"/>
        </StackPanel>
        <TextBox x:Name="TxtLog" Grid.Row="1" VerticalContentAlignment="Top" IsReadOnly="True" FontFamily="Cascadia Mono, Consolas" FontSize="12" Margin="0"
                 VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" TextWrapping="Wrap"
                 Background="{DynamicResource LogBg}" Foreground="{DynamicResource LogText}" BorderBrush="{DynamicResource Border}" Padding="12,10" AutomationProperties.Name="Setup log"/>
        <StackPanel Grid.Row="2" Orientation="Horizontal" Margin="0,10,0,0">
          <Button x:Name="BtnTestReport" Content="Send test report to Teams" Visibility="Collapsed"/>
          <Button x:Name="BtnOpenFolder" Content="Open data folder" Visibility="Collapsed"/>
          <Button x:Name="BtnCopyLog" Content="Copy log"/>
        </StackPanel>
      </Grid>

      <!-- Footer -->
      <DockPanel Grid.Row="1" Margin="0,16,0,0" LastChildFill="False">
        <TextBlock x:Name="TxtError" DockPanel.Dock="Left" Foreground="{DynamicResource Error}" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap" MaxWidth="420"/>
        <Button x:Name="BtnCancel" DockPanel.Dock="Right" Content="Cancel" Margin="0" IsCancel="True"/>
        <Button x:Name="BtnNext" DockPanel.Dock="Right" Content="Next" Style="{StaticResource Primary}"/>
        <Button x:Name="BtnBack" DockPanel.Dock="Right" Content="Back"/>
      </DockPanel>
    </Grid>
  </Grid>
</Window>
"@

$window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xaml))
$ui = @{}
$xaml.SelectNodes('//*[@*[local-name()="Name"]]') | ForEach-Object {
    $name = $_.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
    if ($name) { $ui[$name] = $window.FindName($name) }
}

#endregion

#region State and background runspace

$state = @{
    Flow        = @(0, 1, 2, 3, 4, 5, 6)
    Index       = 0
    Mode        = 'Install'
    SignedIn    = $false
    TenantId    = ''
    Account     = ''
    Current     = $null       # existing config (reconfigure/uninstall)
    MissingMods = @()
    Job         = $null
    Done        = $false
    Credential  = $null
    Installed   = $false
    Status      = $null
    EngineError = $null
    ReusableCert = $null
    ExistingApp = @()
    CheckedAppName = $null
}
$rows = New-Object 'System.Collections.ObjectModel.ObservableCollection[M365Lr.SkuRow2]'
$ui.GridSkus.ItemsSource = $rows

# Background runspace shares the Graph sign-in across steps; logs come back through a queue
$sync = [hashtable]::Synchronized(@{ Queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]' })
$runspace = [runspacefactory]::CreateRunspace($Host)
$runspace.Open()
$runspace.SessionStateProxy.SetVariable('sync', $sync)
$init = [powershell]::Create()
$init.Runspace = $runspace
$null = $init.AddScript({
    param($ModulePath)
    $ErrorActionPreference = 'Stop'
    Import-Module $ModulePath -Force
    Set-SetupLogHandler -Handler { param($Message, $Level) $sync.Queue.Enqueue(@($Level, $Message)) }
}).AddArgument($ModulePath)
$null = $init.Invoke()
$init.Dispose()

function Start-Job2 {
    <# Runs a scriptblock in the background runspace; OnDone receives ($Result, $ErrorMessage) on the UI thread. #>
    param([scriptblock]$Script, [hashtable]$Arguments = @{}, [scriptblock]$OnDone)
    if ($script:state.Job) { return }   # one background step at a time
    $ps = [powershell]::Create()
    $ps.Runspace = $runspace
    $null = $ps.AddScript($Script.ToString())
    if ($Arguments.Count) { $null = $ps.AddParameters($Arguments) }
    $script:state.Job = @{ PS = $ps; Handle = $ps.BeginInvoke(); OnDone = $OnDone }
    Set-Busy $true
}

function Set-Busy {
    param([bool]$Busy)
    $ui.BtnNext.IsEnabled = -not $Busy
    $ui.BtnBack.IsEnabled = -not $Busy -and $state.Index -gt 0 -and $state.Flow[$state.Index] -ne 6
    foreach ($b in 'BtnSignIn', 'BtnModules', 'BtnRecheckPwsh', 'BtnTestReport') { $ui[$b].IsEnabled = -not $Busy }
    $window.Cursor = if ($Busy) { [Windows.Input.Cursors]::AppStarting } else { $null }
}

function Write-UiLog {
    param([string]$Message, [string]$Level = 'Info')
    $prefix = switch ($Level) { 'Step' { "`r`n== " } 'Success' { '   OK  ' } 'Warn' { '   !   ' } 'Error' { '   ERR ' } 'Detail' { '       ' } default { '   ' } }
    $ui.TxtLog.AppendText("$prefix$Message`r`n")
    $ui.TxtLog.ScrollToEnd()
    if ($state.Flow[$state.Index] -eq 1 -and $state.Job -and $Level -in 'Info', 'Success') { $ui.TxtSignInStatus.Text = $Message }
}

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(150)
$timer.Add_Tick({
    $item = $null
    while ($sync.Queue.TryDequeue([ref]$item)) { Write-UiLog -Message $item[1] -Level $item[0] }

    $job = $script:state.Job
    if ($job -and $job.Handle.IsCompleted) {
        $script:state.Job = $null
        $result = $null; $err = $null
        try {
            $out = $job.PS.EndInvoke($job.Handle)
            if ($out.Count) { $result = $out[$out.Count - 1] }
        }
        catch {
            $e = $_.Exception
            while ($e.InnerException) { $e = $e.InnerException }
            $err = $e.Message
        }
        finally { $job.PS.Dispose() }
        Set-Busy $false
        if ($job.OnDone) { & $job.OnDone $result $err }
    }
})
$timer.Start()

#endregion

#region Page logic

function Get-Engine { $ui.CmbEngine.SelectedItem.Tag }

function Get-CertToReuse { if ($state.ReusableCert -and $ui.RbCertReuse.IsChecked) { $state.ReusableCert } }

function Update-CertChoice {
    # Local check only: valid certificate with private key from an earlier installation
    $prefer = if ($state.Current) { $state.Current.CertificateThumbprint } else { '' }
    $script:state.ReusableCert = Find-ReusableAuthCertificate -Subject $CertSubject -PreferThumbprint $prefer
    if ($state.ReusableCert) {
        $ui.RbCertReuse.Content = "Reuse the existing certificate (valid until $($state.ReusableCert.NotAfter.ToString('yyyy-MM-dd')))"
        $ui.RbCertReuse.ToolTip = "Thumbprint $($state.ReusableCert.Thumbprint)"
        $ui.CardCert.Visibility = 'Visible'
    }
    else { $ui.CardCert.Visibility = 'Collapsed' }
}

function Get-SelectedRow { @($rows | Where-Object { $_.Monitor }) }

function Update-Prerequisite {
    $ui.PreAdmin.Text = [char]0x2714 + '  Running as administrator'
    $graphOk = [bool](Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)
    $ui.PreGraph.Text = if ($graphOk) { [char]0x2714 + '  Microsoft.Graph.Authentication available' } else { [char]0x2716 + '  Microsoft.Graph.Authentication missing' }
    $ui.PreEngine.Text = 'Checking modules for the scheduled task...'
    $engine = Get-Engine
    Start-Job2 -Script {
        param($Engine)
        # Throws with a clear message if the engine cannot be used (e.g. Store version of PowerShell 7)
        $null = Get-EngineExe -Engine $Engine
        [PSCustomObject]@{ Missing = @(Get-MissingEngineModule -Engine $Engine) }
    } -Arguments @{ Engine = $engine } -OnDone {
        param($result, $err)
        $script:state.EngineError = $err
        $ui.PnlPwshHint.Visibility = if ($err -and (Get-Engine) -eq 'pwsh') { 'Visible' } else { 'Collapsed' }
        if ($err) {
            # Short status line when the hint panel below explains the fix
            $msg = if ((Get-Engine) -eq 'pwsh') { 'PowerShell 7 is not installed for all users' } else { "$err" }
            $ui.PreEngine.Text = [char]0x2716 + "  $msg"; $ui.BtnModules.Visibility = 'Collapsed'; return
        }
        $script:state.MissingMods = @($result.Missing | Where-Object { $_ })
        if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication) -and $script:state.MissingMods -notcontains 'Microsoft.Graph.Authentication') {
            $script:state.MissingMods += 'Microsoft.Graph.Authentication'
        }
        if ($script:state.MissingMods.Count) {
            $ui.PreEngine.Text = [char]0x2716 + "  Missing: $($script:state.MissingMods -join ', ')"
            $ui.BtnModules.Visibility = 'Visible'
        }
        else {
            $ui.PreEngine.Text = [char]0x2714 + "  Modules for $(Get-Engine) available"
            $ui.BtnModules.Visibility = 'Collapsed'
        }
    }
}

function Show-Page {
    $page = $state.Flow[$state.Index]
    for ($i = 0; $i -le 6; $i++) {
        $ui["Page$i"].Visibility = if ($i -eq $page) { 'Visible' } else { 'Collapsed' }
        $step   = $ui["Step$i"]
        $pill   = $ui["StepBg$i"]
        $inFlow = $state.Flow -contains $i
        $active = $i -eq $page
        $pill.Background = if ($active) { Get-Brush StepActiveBg } else { [Windows.Media.Brushes]::Transparent }
        $step.Foreground = if ($active) { Get-Brush StepActiveText } elseif ($inFlow) { Get-Brush Text } else { Get-Brush Muted }
        $step.FontWeight = if ($active) { 'SemiBold' } else { 'Normal' }
        # Skipped steps: dimmed, except in high contrast where opacity would reduce contrast
        $step.Opacity = if ($inFlow -or $ThemeName -eq 'HighContrast') { 1 } else { 0.5 }
        $step.TextDecorations = if (-not $inFlow -and $ThemeName -eq 'HighContrast') { [Windows.TextDecorations]::Strikethrough } else { $null }
        [Windows.Automation.AutomationProperties]::SetName($step, "Step $($i + 1): $($step.Text.Substring(1).Trim())$(if ($active) { ', current' } elseif (-not $inFlow) { ', skipped' })")
    }
    $ui.TxtError.Text = ''
    $ui.BtnBack.IsEnabled = $state.Index -gt 0 -and $page -ne 6
    $ui.BtnNext.Visibility = if ($page -eq 6) { 'Collapsed' } else { 'Visible' }
    $ui.BtnNext.Content = if ($page -eq 5) {
        switch ($state.Mode) { 'Install' { 'Install' } 'Reconfigure' { 'Save' } 'Renew' { 'Renew' } 'Uninstall' { 'Remove' } }
    } elseif ($page -eq 1 -and -not $state.SignedIn) { 'Sign in' } else { 'Next' }

    switch ($page) {
        1 {
            $scopes = switch ($state.Mode) { 'Install' { $InstallScopes } 'Reconfigure' { $ReconfigureScopes } default { $UninstallScopes } }
            $ui.TxtScopes.Text = "Requested permissions (delegated): $($scopes -join ', ')"
        }
        2 { Update-LicenseCount }
        5 { Update-Summary }
    }
}

function Update-LicenseCount {
    $sel = Get-SelectedRow
    $ui.TxtLicCount.Text = "$($sel.Count) of $($rows.Count) monitored"
    if ($sel.Count -and $state.Flow[$state.Index] -eq 2) { $ui.TxtError.Text = '' }
}

function Get-UiInterval {
    if (-not $ui.ChkAlerts.IsChecked) { return 15 }
    if ($ui.CmbInterval.SelectedItem -eq $IntervalCustom) { return ConvertTo-IntervalMinute -Text $ui.TxtIntervalCustom.Text }
    return $IntervalPresets[[string]$ui.CmbInterval.SelectedItem]
}

function Get-UiTaskPlan {
    Get-ReportTaskPlan -AlertEnabled ([bool]$ui.ChkAlerts.IsChecked) -ReportEnabled ([bool]$ui.ChkReport.IsChecked) `
        -IntervalMinutes (Get-UiInterval) -ReportDays @(Get-ReportDay) -ReportHour ([int]$ui.CmbHour.SelectedIndex)
}

function Get-ReportDay {
    @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday') | Where-Object { $ui["Day$_"].IsChecked }
}

function Get-AccountName {
    $n = $ui.TxtAccount.Text.Trim()
    if ($n -and (Test-ServiceAccountName -Name $n)) { return Resolve-ServiceAccountName -Name $n }
    return $n
}

function Update-AccountMode {
    $new = [bool]$ui.RbAccNew.IsChecked
    $ui.PnlPwd2.Visibility = if ($new) { 'Visible' } else { 'Collapsed' }
    $ui.LblAccount.Text = if ($new) { 'Name of the new local account' } else { 'Account (DOMAIN\user or COMPUTER\user)' }
    $ui.TxtAccHint.Text = if ($new) {
        'Created on this computer: password never expires, user cannot change it, right "Log on as a batch job". Domain accounts must be created in Active Directory first.'
    } else { 'The wizard grants the account the right "Log on as a batch job", nothing else.' }
}

#region Summary cards

function New-UiText {
    <# TextBlock whose color follows the theme (resource reference, so the contrast switch updates it). #>
    param([string]$Text, [string]$Color = 'Text', [double]$Size = 13.5, [string]$Weight = 'Normal', [switch]$NoWrap)
    $tb = New-Object Windows.Controls.TextBlock
    $tb.Text = $Text
    $tb.FontSize = $Size
    $tb.FontWeight = $Weight
    $tb.TextWrapping = if ($NoWrap) { 'NoWrap' } else { 'Wrap' }
    $tb.VerticalAlignment = 'Center'
    $tb.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Color)
    return , $tb
}

function New-UiChip {
    <# Small pill like .status on pascal-donath.de. Kind: Accent, Muted, Warn. #>
    param([string]$Text, [ValidateSet('Accent', 'Muted', 'Warn')][string]$Kind = 'Accent')
    $bd = New-Object Windows.Controls.Border
    $bd.CornerRadius = 999
    $bd.Padding = '10,3,10,4'
    $bd.Margin = '8,2,0,2'
    $bd.BorderThickness = 1
    $bd.VerticalAlignment = 'Center'
    $bd.HorizontalAlignment = 'Left'
    $bg = @{ Accent = 'AccentSoft'; Muted = 'Tint'; Warn = 'WarnSoft' }[$Kind]
    $fg = @{ Accent = 'Link'; Muted = 'Muted'; Warn = 'Warn' }[$Kind]
    $bd.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, $bg)
    $bd.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, $(if ($Kind -eq 'Muted') { 'Border' } else { $fg }))
    $bd.Child = New-UiText -Text $Text -Color $fg -Size 12 -Weight 'SemiBold' -NoWrap
    return , $bd
}

function New-UiValue {
    <# Value cell: text plus optional chips in a wrap panel. #>
    param([string]$Text, [object[]]$Chips = @(), [string]$Color = 'Text')
    $wp = New-Object Windows.Controls.WrapPanel
    $wp.Children.Add((New-UiText -Text $Text -Color $Color)) | Out-Null
    foreach ($c in $Chips) { if ($c) { $wp.Children.Add($c) | Out-Null } }
    return , $wp
}

function New-SummaryCard {
    <# Card with a title and label/value rows. $Rows: list of @(label, value element or string). #>
    param([string]$Title, [object[]]$Rows, [Windows.UIElement]$Body)
    $card = New-Object Windows.Controls.Border
    $card.Style = $window.FindResource('Card')
    $stack = New-Object Windows.Controls.StackPanel
    $head = New-UiText -Text $Title -Size 15 -Weight 'SemiBold'
    $head.Margin = '0,0,0,10'
    $stack.Children.Add($head) | Out-Null

    if ($Rows) {
        $grid = New-Object Windows.Controls.Grid
        $c0 = New-Object Windows.Controls.ColumnDefinition; $c0.Width = '170'
        $c1 = New-Object Windows.Controls.ColumnDefinition; $c1.Width = '*'
        $grid.ColumnDefinitions.Add($c0); $grid.ColumnDefinitions.Add($c1)
        $r = 0
        foreach ($row in $Rows) {
            $rd = New-Object Windows.Controls.RowDefinition; $rd.Height = 'Auto'
            $grid.RowDefinitions.Add($rd)
            $label = New-UiText -Text $row[0] -Color 'Muted'
            $label.Margin = '0,5,12,5'
            $label.VerticalAlignment = 'Top'
            $value = if ($row[1] -is [Windows.UIElement]) { $row[1] } else { New-UiValue -Text ([string]$row[1]) }
            $value.Margin = '0,3,0,3'
            [Windows.Controls.Grid]::SetRow($label, $r); [Windows.Controls.Grid]::SetRow($value, $r)
            [Windows.Controls.Grid]::SetColumn($value, 1)
            $grid.Children.Add($label) | Out-Null
            $grid.Children.Add($value) | Out-Null
            [Windows.Automation.AutomationProperties]::SetName($value, $row[0])
            $r++
        }
        $stack.Children.Add($grid) | Out-Null
    }
    if ($Body) { $stack.Children.Add($Body) | Out-Null }
    $card.Child = $stack
    [Windows.Automation.AutomationProperties]::SetName($card, $Title)
    return , $card
}

function New-LicenseSummary {
    <# License list in report order: number, name, available/total, chip. #>
    param($Rows)
    $grid = New-Object Windows.Controls.Grid
    foreach ($w in '30', '*', '120', 'Auto') { $cd = New-Object Windows.Controls.ColumnDefinition; $cd.Width = $w; $grid.ColumnDefinitions.Add($cd) }
    $i = 0
    foreach ($r in $Rows) {
        $rd = New-Object Windows.Controls.RowDefinition; $rd.Height = 'Auto'
        $grid.RowDefinitions.Add($rd)
        $line = New-Object Windows.Controls.Border
        $line.BorderThickness = $(if ($i -gt 0) { '0,1,0,0' } else { '0' })
        $line.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, 'Border')
        [Windows.Controls.Grid]::SetRow($line, $i); [Windows.Controls.Grid]::SetColumnSpan($line, 4)
        $grid.Children.Add($line) | Out-Null

        $cells = @(
            (New-UiText -Text "$($i + 1)." -Color 'Muted'),
            (New-UiText -Text $r.Name -Weight 'SemiBold'),
            (New-UiText -Text ('{0:N0} / {1:N0}' -f $r.Available, $r.Total) -Color 'Muted' -NoWrap),
            $(if ($r.Threshold -lt 0) { New-UiChip -Text 'report only' -Kind Muted } else { New-UiChip -Text ("alert at {0} {1}" -f [char]0x2264, $r.Threshold) })
        )
        for ($c = 0; $c -lt 4; $c++) {
            $cell = $cells[$c]
            $cell.Margin = if ($c -eq 3) { '8,7,0,7' } else { '0,8,8,8' }
            if ($c -eq 2) { $cell.HorizontalAlignment = 'Right'; $cell.Margin = '0,8,12,8' }
            [Windows.Controls.Grid]::SetRow($cell, $i); [Windows.Controls.Grid]::SetColumn($cell, $c)
            $grid.Children.Add($cell) | Out-Null
        }
        $i++
    }
    return , $grid
}

function Update-Summary {
    $panel = $ui.PnlSummary
    $panel.Children.Clear()
    $yes = [string][char]0x2714 + '  '
    switch ($state.Mode) {
        'Renew' {
            $ui.TxtSummaryLead.Text = 'Nothing has been changed yet. You will be asked to sign in to update the app registration.'
            $ui.ChkDryRun.Visibility = 'Collapsed'
            $oldCert = if ($state.Current) { Get-Item -Path "Cert:\LocalMachine\My\$($state.Current.CertificateThumbprint)" -ErrorAction SilentlyContinue }
            $rows = @(
                , @('App registration', $(if ($state.Current) { $state.Current.ClientId } else { '-' }))
                , @('Current certificate', (New-UiValue -Text $(if ($oldCert) { "valid until $($oldCert.NotAfter.ToString('yyyy-MM-dd'))" } else { 'not found on this computer' }) -Chips @(New-UiChip -Text 'replaced' -Kind Muted)))
                , @('New certificate', (New-UiValue -Text $CertSubject -Chips @(
                    (New-UiChip -Text "$($ui.CmbCertYears.SelectedItem) years" -Kind Muted),
                    (New-UiChip -Text 'non-exportable key' -Kind Muted))))
                , @('Check', 'Test run of the scheduled task with the new certificate')
            )
            $panel.Children.Add((New-SummaryCard -Title 'Renew certificate' -Rows $rows)) | Out-Null
            return
        }
        'Uninstall' {
            $ui.TxtSummaryLead.Text = 'Nothing has been removed yet. You will be asked to sign in to delete the app registration.'
            $ui.ChkDryRun.Visibility = 'Collapsed'
            $rows = @(, @('Scheduled task', $TaskName))
            if ($state.Current) {
                $rows += , @('App registration', (New-UiValue -Text $state.Current.ClientId -Chips @(New-UiChip -Text 'recycle bin, 30 days' -Kind Muted)))
                $rows += , @('Certificate', $state.Current.CertificateThumbprint)
                $rows += , @('Tenant', $state.Current.TenantId)
            }
            $rows += , @('Install path', $ui.TxtInstallPath.Text)
            $rows += , @('Data path', $ui.TxtDataPath.Text)
            $rows += , @('Service account', (New-UiValue -Text 'Deleted with its profile and vault' -Chips @(New-UiChip -Text 'if created by this setup' -Kind Muted)))
            $rows += , @('Batch logon right', 'Revoked for any other account (the account itself is kept)')
            $panel.Children.Add((New-SummaryCard -Title 'Will be removed' -Rows $rows)) | Out-Null
            $panel.Children.Add((New-SummaryCard -Title 'Not removed' -Rows @(
                , @('Teams workflow', 'Delete it, otherwise the webhook URL stays valid')
            ))) | Out-Null
            return
        }
    }

    $install = $state.Mode -eq 'Install'
    $ui.TxtSummaryLead.Text = if ($install) { 'Nothing has been changed yet. Check the settings and click Install.' } else { 'Only config.json changes (a backup is kept). Check the settings and click Save.' }
    $ui.ChkDryRun.Visibility = if ($install) { 'Visible' } else { 'Collapsed' }

    $appPlan = Resolve-LicenseReportApp -Existing @($state.ExistingApp)

    # Microsoft 365
    $m365 = @(
        , @('Tenant', $state.TenantId)
        , @('Signed in as', $state.Account)
    )
    if ($install) {
        $appChips = @(New-UiChip -Text 'Organization.Read.All' -Kind Accent)
        if ($appPlan.Reuse) {
            # Same client ID, new certificate; app ID in the tooltip
            $chip = New-UiChip -Text 'reuses existing app' -Kind Muted
            $chip.ToolTip = "App registration $($appPlan.Reuse.appId) keeps its client ID; only the certificate is set."
            $appChips += $chip
        }
        $m365 += , @('App registration', (New-UiValue -Text $ui.TxtAppName.Text.Trim() -Chips $appChips))
        $reuse = Get-CertToReuse
        if ($reuse) {
            $m365 += , @('Certificate', (New-UiValue -Text $CertSubject -Chips @(
                (New-UiChip -Text 'reused' -Kind Accent),
                (New-UiChip -Text "valid until $($reuse.NotAfter.ToString('yyyy-MM-dd'))" -Kind Muted))))
        }
        else {
            $m365 += , @('Certificate', (New-UiValue -Text $CertSubject -Chips @(
                (New-UiChip -Text "$($ui.CmbCertYears.SelectedItem) years" -Kind Muted),
                (New-UiChip -Text 'non-exportable key' -Kind Muted))))
        }
    }
    $panel.Children.Add((New-SummaryCard -Title 'Microsoft 365' -Rows $m365)) | Out-Null

    # This computer
    if ($install) {
        $accChip = if ($ui.RbAccNew.IsChecked) { 'new local account' } else { 'existing' }
        $panel.Children.Add((New-SummaryCard -Title 'This computer' -Rows @(
            , @('Service account', (New-UiValue -Text (Get-AccountName) -Chips @((New-UiChip -Text $accChip -Kind Muted), (New-UiChip -Text 'batch logon right' -Kind Muted))))
            , @('Scheduled task', (New-UiValue -Text $TaskName -Chips @((New-UiChip -Text (Format-ReportTaskPlan -Plan (Get-UiTaskPlan)) -Kind Accent), (New-UiChip -Text (Get-Engine) -Kind Muted))))
            , @('Install path', $ui.TxtInstallPath.Text.Trim())
            , @('Data path', $ui.TxtDataPath.Text.Trim())
        ))) | Out-Null
    }

    # Licenses
    $sel = @(Get-SelectedRow)
    $panel.Children.Add((New-SummaryCard -Title "Licenses ($($sel.Count), in report order)" -Body (New-LicenseSummary -Rows $sel))) | Out-Null

    # Alerts and report
    $alerts = if ($ui.ChkAlerts.IsChecked) { New-UiValue -Text "${yes}On" -Chips @(New-UiChip -Text 'once per shortage' -Kind Muted) } else { 'Off' }
    $report = if ($ui.ChkReport.IsChecked) { "${yes}$((Get-ReportDay) -join ', ') from $($ui.CmbHour.SelectedItem)" } else { 'Off' }
    $ar = @(, @('Shortage alerts', $alerts)); $ar += , @('Scheduled report', $report)
    if ($install) { $ar += , @('Webhook URL', (New-UiValue -Text "Vault '$VaultName' of the service account" -Chips @(New-UiChip -Text 'encrypted' -Kind Accent))) }
    $panel.Children.Add((New-SummaryCard -Title 'Alerts and report' -Rows $ar)) | Out-Null
}

#endregion

function Import-SkuRow {
    <# Fills the grid from Graph SKUs; uses current config for defaults and order when reconfiguring. #>
    param($Skus)
    $rows.Clear()
    $cfg = $state.Current
    $cfgKeys = @(); $order = @()
    if ($state.Mode -eq 'Reconfigure' -and $cfg) {
        if ($cfg.Licenses) { $cfgKeys = @($cfg.Licenses.PSObject.Properties.Name) }
        # Config order: SortOrder first, then remaining configured licenses
        $order = @($cfg.SortOrder | Where-Object { $_ }) + @($cfgKeys | Where-Object { @($cfg.SortOrder) -notcontains $_ })
    }
    $items = foreach ($s in $Skus) {
        $r = New-Object M365Lr.SkuRow2
        $r.Sku = $s.Sku; $r.Total = $s.Total; $r.Available = $s.Total - $s.Consumed
        if ($cfgKeys -contains $s.Sku) {
            $c = $cfg.Licenses.($s.Sku)
            $r.Monitor = $true
            $r.Name = if ($c.Name) { [string]$c.Name } else { $s.Name }
            $r.Threshold = if ($null -ne $c.Threshold) { [int]$c.Threshold } else { Get-SuggestedThreshold -Enabled $s.Total }
        }
        else {
            $r.Name = $s.Name
            $r.Threshold = Get-SuggestedThreshold -Enabled $s.Total
        }
        $r
    }
    # Configured licenses in config order, then the rest: paid before free, then by name
    $known = foreach ($k in $order) { $items | Where-Object { $_.Sku -eq $k } }
    $rest  = $items | Where-Object { $order -notcontains $_.Sku } | Sort-Object @{ e = { $_.Total -ge 10000 } }, Name
    foreach ($r in @($known) + @($rest)) { if ($r) { $rows.Add($r) } }
    foreach ($r in $rows) { $r.Add_PropertyChanged({ Update-LicenseCount }) }
    Update-LicenseCount
}

function Invoke-LiveRegion {
    <# Tells screen readers that the text of a live region changed. #>
    param($Element)
    try {
        $peer = [Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($Element)
        if ($peer) { $peer.RaiseAutomationEvent([Windows.Automation.Peers.AutomationEvents]::LiveRegionChanged) }
    }
    catch { Write-Verbose "Live region not supported: $($_.Exception.Message)" }
}

function Set-SignInStatus {
    param([string]$Text, [ValidateSet('Neutral', 'Busy', 'Ok', 'Warn', 'Error')][string]$Kind = 'Neutral')
    $script:state.Status = @{ Text = $Text; Kind = $Kind }
    # Icon prefix, so the state is not conveyed by color alone
    $style = @{
        Neutral = @{ Bg = 'Tint';        Fg = 'Text';    Icon = '' }
        Busy    = @{ Bg = 'WarnSoft';    Fg = 'Text';    Icon = [string][char]0x23F3 + '  ' }
        Ok      = @{ Bg = 'SuccessSoft'; Fg = 'Text';    Icon = [string][char]0x2714 + '  ' }
        Warn    = @{ Bg = 'WarnSoft';    Fg = 'Text';    Icon = [string][char]0x26A0 + '  ' }
        Error   = @{ Bg = 'ErrorSoft';   Fg = 'Text';    Icon = [string][char]0x2716 + '  ' }
    }[$Kind]
    $ui.BrdSignInStatus.Background = Get-Brush $style.Bg
    $ui.BrdSignInStatus.BorderBrush = if ($Kind -eq 'Neutral') { Get-Brush Border } else { Get-Brush ($Kind -replace 'Ok', 'Success' -replace 'Busy', 'Warn') }
    $ui.TxtSignInStatus.Foreground = Get-Brush $style.Fg
    $ui.TxtSignInStatus.Text = $style.Icon + $Text
    Invoke-LiveRegion $ui.BrdSignInStatus
}

function Get-TenantInput {
    <# Accepts domain, tenant ID or an e-mail address (uses its domain). #>
    $t = $ui.TxtTenant.Text.Trim()
    if ($t -match '@(.+)$') { $t = $Matches[1] }
    return $t
}

function Start-SignIn {
    param([switch]$Advance)
    $scopes = switch ($script:state.Mode) { 'Install' { $InstallScopes } 'Reconfigure' { $ReconfigureScopes } default { $UninstallScopes } }
    $tenant = Get-TenantInput
    if ($tenant -and $tenant -notmatch '^[A-Za-z0-9.-]+$') { Set-SignInStatus "'$tenant' is not a valid tenant. Use a domain, a tenant ID or leave it empty." Error; return }
    $msg = if ($ui.ChkDeviceCode.IsChecked) { 'Waiting for device code sign-in (see console window)...' } else { 'Waiting for the sign-in in your browser...' }
    Set-SignInStatus $msg Busy
    $ui.TxtSignInNote.Visibility = 'Collapsed'
    $script:state.SignedIn = $false
    $script:state.AdvanceAfterSignIn = [bool]$Advance
    Start-Job2 -Arguments @{ Scopes = $scopes; TenantId = $tenant; UseDeviceCode = [bool]$ui.ChkDeviceCode.IsChecked; CheckApp = ($script:state.Mode -eq 'Install'); AppName = $ui.TxtAppName.Text.Trim() } -Script {
        param($Scopes, $TenantId, $UseDeviceCode, $CheckApp, $AppName)
        $ErrorActionPreference = 'Stop'
        if (Get-MgContext) { Disconnect-MgGraph | Out-Null }
        $ctx = Connect-SetupGraph -Scopes $Scopes -TenantId $TenantId -UseDeviceCode:$UseDeviceCode
        $names = Get-SkuNameMap
        $skus = @(Get-TenantSku | ForEach-Object {
            [PSCustomObject]@{
                Sku      = [string]$_.skuPartNumber
                Name     = Get-SkuDisplayName -SkuPartNumber ([string]$_.skuPartNumber) -NameMap $names
                Total    = [int]$_.prepaidUnits.enabled
                Consumed = [int]$_.consumedUnits
            }
        })
        $existing = if ($CheckApp) { @(Find-LicenseReportApp -DisplayName $AppName) } else { @() }
        return [PSCustomObject]@{ TenantId = $ctx.TenantId; Account = $ctx.Account; Skus = $skus; ExistingApp = $existing }
    } -OnDone {
        param($result, $err)
        if ($err) { Set-SignInStatus "Sign-in failed: $err" Error; Show-Page; return }
        if (@($result.Skus).Count -eq 0) { Set-SignInStatus "Signed in as $($result.Account), but this tenant has no licenses." Error; Show-Page; return }
        $script:state.TenantId = $result.TenantId
        $script:state.Account  = $result.Account
        $script:state.SignedIn = $true
        Import-SkuRow -Skus $result.Skus
        $script:state.ExistingApp = @($result.ExistingApp)
        $script:state.CheckedAppName = $ui.TxtAppName.Text.Trim()
        $plan = Resolve-LicenseReportApp -Existing @($result.ExistingApp)
        if ($plan.Reuse -or $plan.Conflict) {
            # Info only: reuse is automatic, a foreign app just needs another name later
            $ui.TxtSignInNote.Text = if ($plan.Reuse) {
                [string][char]0x2139 + "  The app registration '$($ui.TxtAppName.Text)' from an earlier installation is reused: same client ID, new certificate."
            }
            else {
                [string][char]0x2139 + "  An app registration named '$($ui.TxtAppName.Text)' exists but was not created by this setup. Choose another name on the App and account page."
            }
            $ui.TxtSignInNote.Visibility = 'Visible'
        }
        else { $ui.TxtSignInNote.Visibility = 'Collapsed' }
        Set-SignInStatus ("Signed in as $($result.Account) - $(@($result.Skus).Count) licenses loaded.") Ok
        if ($script:state.AdvanceAfterSignIn -and $script:state.Flow[$script:state.Index] -eq 1) { $script:state.Index++ }
        Show-Page
    }
}

function Test-Page {
    <# Returns an error message or $null. #>
    $page = $state.Flow[$state.Index]
    switch ($page) {
        0 {
            if ($state.Job) { return 'Still checking prerequisites...' }
            if ($state.EngineError -and -not ($ui.RbUninstall.IsChecked -or $ui.RbRenew.IsChecked)) { return 'Choose Windows PowerShell 5.1 or install PowerShell 7 for all users.' }
            $graphMissing = $state.MissingMods -contains 'Microsoft.Graph.Authentication'
            if ($ui.RbUninstall.IsChecked -or $ui.RbRenew.IsChecked) {
                if ($graphMissing) { return 'Install the missing modules first.' }
            }
            elseif ($state.MissingMods.Count) { return 'Install the missing modules first.' }
        }
        2 {
            $null = $ui.GridSkus.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row, $true)
            $sel = Get-SelectedRow
            if ($sel.Count -eq 0) { return 'Select at least one license.' }
            if (@($sel | Where-Object { -not $_.Name.Trim() }).Count) { return 'Every license needs a display name.' }
            if (@($sel | Where-Object { $_.Threshold -lt -1 }).Count) { return 'Thresholds must be -1 or higher.' }
        }
        3 {
            if ($ui.ChkReport.IsChecked -and @(Get-ReportDay).Count -eq 0) { return 'Select at least one report day.' }
            if (-not $ui.ChkReport.IsChecked -and -not $ui.ChkAlerts.IsChecked) { return 'Enable alerts, the report, or both.' }
            if ($ui.ChkAlerts.IsChecked) { try { $null = Get-UiInterval } catch { return $_.Exception.Message } }
        }
        5 {
            if ($state.Mode -eq 'Install' -and (Resolve-LicenseReportApp -Existing @($state.ExistingApp)).Conflict) {
                return 'An app registration with this name exists but was not created by this setup. Choose another name on the App and account page.'
            }
        }
        4 {
            $raw = $ui.TxtAccount.Text.Trim()
            if (-not (Test-ServiceAccountName -Name $raw)) { return 'Invalid account name.' }
            $name = Get-AccountName
            $exists = Test-ServiceAccount -Name $name
            if ($ui.RbAccNew.IsChecked) {
                if ($raw -match '\\' -and $raw -notmatch '^\.\\' -and $name -notlike "$env:COMPUTERNAME\*") { return 'Only local accounts can be created. Enter a name without domain.' }
                if ($exists) { return "'$name' already exists. Select 'Use an existing account'." }
                if (-not $ui.PwdAccount.Password) { return 'Enter a password.' }
                if ($ui.PwdAccount.Password -ne $ui.PwdAccount2.Password) { return 'Passwords do not match.' }
            }
            else {
                if (-not $exists) { return "Account '$name' not found." }
                if (-not $ui.PwdAccount.Password) { return 'Enter the password of the account.' }
            }
            if ($ui.PwdWebhook.Password.Trim() -notmatch '^https://\S+$') { return 'The webhook URL must start with https://' }
            if (-not $ui.TxtAppName.Text.Trim()) { return 'Enter a name for the app registration.' }
            if ($ui.TxtAppName.Text.Trim().Length -gt 120) { return 'The app registration name can have at most 120 characters.' }
            foreach ($t in 'TxtInstallPath', 'TxtDataPath') { if (-not $ui[$t].Text.Trim()) { return 'Advanced settings must not be empty.' } }
        }
    }
    return $null
}

function Move-Next {
    $err = Test-Page
    if ($err) { $ui.TxtError.Text = [string][char]0x2716 + '  ' + $err; Invoke-LiveRegion $ui.TxtError; return }
    $page = $state.Flow[$state.Index]

    if ($page -eq 0) {
        $state.Mode = if ($ui.RbReconfigure.IsChecked) { 'Reconfigure' } elseif ($ui.RbUninstall.IsChecked) { 'Uninstall' } elseif ($ui.RbRenew.IsChecked) { 'Renew' } else { 'Install' }
        $state.Flow = switch ($state.Mode) { 'Install' { @(0, 1, 2, 3, 4, 5, 6) } 'Reconfigure' { @(0, 1, 2, 3, 5, 6) } default { @(0, 5, 6) } }
        $cfgPath = Join-Path $ui.TxtInstallPath.Text 'config.json'
        $state.Current = if (Test-Path $cfgPath) { Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
        Update-CertChoice
        $taskInterval = Get-ReportTaskInterval -TaskName $TaskName
        if ($taskInterval) { Set-UiInterval -Minutes $taskInterval }   # show what the installed task really uses
        Update-IntervalState
        if ($state.Mode -eq 'Reconfigure' -and -not $state.Current) { $ui.TxtError.Text = "No installation found at $cfgPath."; return }
        if ($state.Mode -eq 'Install' -and $state.Current) {
            $answer = [Windows.MessageBox]::Show('An installation already exists. Continue and overwrite it?', 'M365 License Report', 'YesNo', 'Warning')
            if ($answer -ne 'Yes') { return }
        }
        if ($state.Current -and -not $ui.TxtTenant.Text) { $ui.TxtTenant.Text = $state.Current.TenantId; $ui.ExpSignInOptions.IsExpanded = $true }
        if ($state.Mode -eq 'Reconfigure') { Set-ScheduleFromConfig -Config $state.Current }
    }
    if ($page -eq 1 -and -not $state.SignedIn) { Start-SignIn -Advance; return }
    if ($page -eq 4 -and $state.Mode -eq 'Install' -and $ui.TxtAppName.Text.Trim() -ne $state.CheckedAppName) {
        # Name changed since sign-in: look it up before the summary
        $name = $ui.TxtAppName.Text.Trim()
        Start-Job2 -Arguments @{ Name = $name } -Script {
            param($Name)
            [PSCustomObject]@{ Apps = @(Find-LicenseReportApp -DisplayName $Name) }
        } -OnDone {
            param($result, $err)
            if ($err) { $ui.TxtError.Text = "Could not check the app name: $err"; return }
            $script:state.ExistingApp    = @($result.Apps | Where-Object { $_ })
            $script:state.CheckedAppName = $ui.TxtAppName.Text.Trim()
            $script:state.Index++
            Show-Page
        }
        return
    }
    if ($page -eq 5) { Start-MainAction; $state.Index++; Show-Page; return }

    $state.Index++
    Show-Page
}

function Set-ScheduleFromConfig {
    param($Config)
    if ($null -ne $Config.Alert.Enabled)  { $ui.ChkAlerts.IsChecked = [bool]$Config.Alert.Enabled }
    if ($null -ne $Config.Report.Enabled) { $ui.ChkReport.IsChecked = [bool]$Config.Report.Enabled }
    if ($Config.Report.Days) {
        foreach ($d in 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday') {
            $ui["Day$d"].IsChecked = @($Config.Report.Days) -contains $d
        }
    }
    if ($null -ne $Config.Report.Hour) { $ui.CmbHour.SelectedIndex = [int]$Config.Report.Hour }
    $ui.PnlReport.IsEnabled = [bool]$ui.ChkReport.IsChecked
}

function Get-LicenseSelection {
    $sel = Get-SelectedRow
    $licenses = @($sel | ForEach-Object { [PSCustomObject]@{ Key = $_.Sku; Name = $_.Name.Trim(); Threshold = $_.Threshold } })
    $sortOrder = @($sel | ForEach-Object { $_.Sku })   # report order = list order
    return [PSCustomObject]@{ Licenses = $licenses; SortOrder = $sortOrder }
}

function Start-MainAction {
    $ui.TxtLog.Clear()
    $ui.PrgMain.IsIndeterminate = $true
    $ui.PrgMain.Visibility = 'Visible'
    $ui.BtnCancel.Content = 'Close'
    $installPath = $ui.TxtInstallPath.Text.Trim()
    $dataPath    = $ui.TxtDataPath.Text.Trim()
    $engine      = Get-Engine

    $onDone = {
        param($result, $err)
        $ui.PrgMain.IsIndeterminate = $false
        $ui.PrgMain.Value = 100
        $script:state.Done = $true
        if ($err) {
            Write-UiLog -Message $err -Level Error
            $ui.TxtProgressTitle.Text = 'Setup stopped'
            if ($script:state.Mode -eq 'Install') { Write-UiLog -Message 'Fix the cause and run the wizard again. Use "Uninstall" to remove what was already created.' -Level Warn }
            return
        }
        $ui.TxtProgressTitle.Text = switch ($script:state.Mode) { 'Install' { 'Setup complete' } 'Reconfigure' { 'Settings saved' } 'Renew' { 'Certificate renewed' } 'Uninstall' { 'Removed' } }
        if ($script:state.Mode -eq 'Install') {
            $script:state.Installed = $true
            $ui.BtnTestReport.Visibility = 'Visible'
            $ui.BtnOpenFolder.Visibility = 'Visible'
        }
    }

    switch ($state.Mode) {
        'Install' {
            $sel = Get-LicenseSelection
            $state.Credential = New-Object pscredential((Get-AccountName), $ui.PwdAccount.SecurePassword)
            $settings = @{
                Credential      = $state.Credential
                CreateAccount   = [bool]$ui.RbAccNew.IsChecked
                Webhook         = $ui.PwdWebhook.SecurePassword
                TenantId        = $state.TenantId
                AppDisplayName  = $ui.TxtAppName.Text.Trim()
                CertSubject     = $CertSubject
                CertYears       = [int]$ui.CmbCertYears.SelectedItem
                ReuseThumbprint = $(if (Get-CertToReuse) { (Get-CertToReuse).Thumbprint } else { '' })
                InstallPath     = $installPath
                DataPath        = $dataPath
                SourcePath      = $PSScriptRoot
                TaskName        = $TaskName
                IntervalMinutes = (Get-UiInterval)
                Engine          = $engine
                VaultName       = $VaultName
                SecretName      = $SecretName
                Licenses        = $sel.Licenses
                SortOrder       = $sel.SortOrder
                AlertEnabled    = [bool]$ui.ChkAlerts.IsChecked
                ReportEnabled   = [bool]$ui.ChkReport.IsChecked
                ReportDays      = @(Get-ReportDay)
                ReportHour      = [int]$ui.CmbHour.SelectedIndex
                DryRun          = [bool]$ui.ChkDryRun.IsChecked
            }
            Start-Job2 -Arguments @{ S = $settings } -OnDone $onDone -Script {
                param($S)
                $ErrorActionPreference = 'Stop'
                $cred = $S.Credential
                $appPlan = Resolve-LicenseReportApp -Existing @(Find-LicenseReportApp -DisplayName $S.AppDisplayName)
                if ($appPlan.Conflict) {
                    throw "An app registration named '$($S.AppDisplayName)' exists but was not created by this setup. Choose another name on the 'App and account' page."
                }
                Write-SetupLog 'Service account' -Level Step
                if ($S.CreateAccount) { $null = New-LocalServiceAccount -Name $cred.UserName -Password $cred.Password }
                Grant-BatchLogonRight -Account $cred.UserName
                Write-SetupLog 'Certificate' -Level Step
                $cert = Get-AuthCertificate -Subject $S.CertSubject -Years $S.CertYears -Account $cred.UserName -ReuseThumbprint $S.ReuseThumbprint

                Write-SetupLog 'App registration' -Level Step
                $app = New-LicenseReportApp -DisplayName $S.AppDisplayName -Certificate $cert -CertificateName "$($S.CertSubject) $($cert.NotAfter.ToString('yyyy-MM-dd'))" -ExistingApp $appPlan.Reuse
                Remove-StaleAuthCertificate -Subject $S.CertSubject -KeepThumbprint $cert.Thumbprint

                Write-SetupLog 'Files and configuration' -Level Step
                Install-ReportFile -SourcePath $S.SourcePath -InstallPath $S.InstallPath -DataPath $S.DataPath -Account $cred.UserName
                $config = New-ReportConfig -TenantId $S.TenantId -ClientId $app.appId -Thumbprint $cert.Thumbprint `
                    -Licenses $S.Licenses -SortOrder $S.SortOrder -ReportEnabled $S.ReportEnabled -ReportDays $S.ReportDays `
                    -ReportHour $S.ReportHour -AlertEnabled $S.AlertEnabled -DataPath $S.DataPath -VaultName $S.VaultName -SecretName $S.SecretName
                Save-ReportConfig -Config $config -Path (Join-Path $S.InstallPath 'config.json')

                Write-SetupLog 'Webhook secret (as service account)' -Level Step
                Set-WebhookSecret -Credential $cred -WebhookUrl $S.Webhook -InstallPath $S.InstallPath -DataPath $S.DataPath `
                    -TaskName $S.TaskName -Engine $S.Engine -VaultName $S.VaultName -SecretName $S.SecretName

                Write-SetupLog 'Scheduled task' -Level Step
                Register-ReportTask -Credential $cred -InstallPath $S.InstallPath -TaskName $S.TaskName -IntervalMinutes $S.IntervalMinutes -Engine $S.Engine `
                    -AlertEnabled $S.AlertEnabled -ReportEnabled $S.ReportEnabled -ReportDays $S.ReportDays -ReportHour $S.ReportHour

                if ($S.DryRun) {
                    Write-SetupLog 'Test (DryRun as service account)' -Level Step
                    $null = Invoke-ReportTest -Credential $cred -InstallPath $S.InstallPath -DataPath $S.DataPath -TaskName $S.TaskName -Engine $S.Engine -DryRun
                }
                Write-SetupLog 'Done' -Level Step
                Write-SetupLog "App (client) id : $($app.appId)"
                Write-SetupLog "Certificate     : $($cert.Thumbprint), renew before $($cert.NotAfter.ToString('yyyy-MM-dd'))"
                Write-SetupLog 'Change licenses later: run this wizard again and choose "Change licenses".'
                return 'ok'
            }
        }
        'Reconfigure' {
            $sel = Get-LicenseSelection
            Start-Job2 -OnDone $onDone -Arguments @{
                Path = (Join-Path $installPath 'config.json'); Current = $state.Current; Sel = $sel
                Alert = [bool]$ui.ChkAlerts.IsChecked; Report = [bool]$ui.ChkReport.IsChecked
                Days = @(Get-ReportDay); Hour = [int]$ui.CmbHour.SelectedIndex
                TaskName = $TaskName; Interval = (Get-UiInterval)
            } -Script {
                param($Path, $Current, $Sel, $Alert, $Report, $Days, $Hour, $TaskName, $Interval)
                $ErrorActionPreference = 'Stop'
                Write-SetupLog 'Update configuration' -Level Step
                $updated = Update-ReportConfig -Current $Current -Licenses $Sel.Licenses -SortOrder $Sel.SortOrder `
                    -AlertEnabled $Alert -ReportEnabled $Report -ReportDays $Days -ReportHour $Hour
                Save-ReportConfig -Config $updated -Path $Path -Backup
                Write-SetupLog "Backup: $Path.bak. Takes effect on the next task run." -Level Detail
                Set-ReportTaskSchedule -TaskName $TaskName -IntervalMinutes $Interval -AlertEnabled $Alert -ReportEnabled $Report -ReportDays $Days -ReportHour $Hour
                return 'ok'
            }
        }
        'Renew' {
            Start-Job2 -OnDone $onDone -Arguments @{
                ConfigPath = (Join-Path $installPath 'config.json'); TaskName = $TaskName; Current = $state.Current
                Scopes = $UninstallScopes; UseDeviceCode = [bool]$ui.ChkDeviceCode.IsChecked
                Subject = $CertSubject; Years = [int]$ui.CmbCertYears.SelectedItem
            } -Script {
                param($ConfigPath, $TaskName, $Current, $Scopes, $UseDeviceCode, $Subject, $Years)
                $ErrorActionPreference = 'Stop'
                if (-not $Current) { throw 'No installation found.' }
                Write-SetupLog 'Sign in (to update the app registration)' -Level Step
                $null = Connect-SetupGraph -Scopes $Scopes -TenantId $Current.TenantId -UseDeviceCode:$UseDeviceCode
                Write-SetupLog 'Renew certificate' -Level Step
                $null = Update-AuthCertificate -Config $Current -ConfigPath $ConfigPath -TaskName $TaskName -Subject $Subject -Years $Years
                return 'ok'
            }
        }
        'Uninstall' {
            Start-Job2 -OnDone $onDone -Arguments @{
                InstallPath = $installPath; DataPath = $dataPath; TaskName = $TaskName; Current = $state.Current
                Scopes = $UninstallScopes; UseDeviceCode = [bool]$ui.ChkDeviceCode.IsChecked
            } -Script {
                param($InstallPath, $DataPath, $TaskName, $Current, $Scopes, $UseDeviceCode)
                $ErrorActionPreference = 'Stop'
                if ($Current) {
                    Write-SetupLog 'Sign in (to delete the app registration)' -Level Step
                    $null = Connect-SetupGraph -Scopes $Scopes -TenantId $Current.TenantId -UseDeviceCode:$UseDeviceCode
                }
                Write-SetupLog 'Remove' -Level Step
                Remove-LicenseReport -InstallPath $InstallPath -DataPath $DataPath -TaskName $TaskName -Config $Current
                return 'ok'
            }
        }
    }
}

#endregion

#region Events

$ui.BtnNext.Add_Click({ Move-Next })
$ui.BtnBack.Add_Click({
    if ($state.Index -gt 0) { $state.Index--; Show-Page }
})
$ui.BtnCancel.Add_Click({ $window.Close() })

$window.Add_Closing({
    param($s, $e)
    if ($script:state.Job) {
        [Windows.MessageBox]::Show('A step is still running. Please wait until it has finished.', 'M365 License Report', 'OK', 'Information') | Out-Null
        $e.Cancel = $true
        return
    }
    if (-not $script:state.Done -and $script:state.Index -gt 0) {
        if ([Windows.MessageBox]::Show('Close the wizard? Nothing has been changed yet.', 'M365 License Report', 'YesNo', 'Question') -ne 'Yes') { $e.Cancel = $true }
    }
})

$ui.TxtTenant.Add_TextChanged({
    if ($script:state.SignedIn) { $script:state.SignedIn = $false; Set-SignInStatus 'Tenant changed - sign in again.' Neutral; Show-Page }
})
$ui.TxtTenant.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Start-SignIn -Advance } })

$ui.CmbEngine.Add_SelectionChanged({ if ($window.IsLoaded) { Update-Prerequisite } })

$ui.BtnModules.Add_Click({
    $ui.PreEngine.Text = 'Installing modules, this can take a minute...'
    Start-Job2 -Arguments @{ Engine = (Get-Engine); Names = @($script:state.MissingMods) } -Script {
        param($Engine, $Names)
        $ErrorActionPreference = 'Stop'
        Install-EngineModule -Engine $Engine -Name $Names
        # Graph module is also needed in this wizard's own engine
        if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
            Install-Module Microsoft.Graph.Authentication -Repository PSGallery -Scope AllUsers -Force
        }
        return 'ok'
    } -OnDone {
        param($result, $err)
        if ($err) { $ui.PreEngine.Text = [char]0x2716 + "  Installation failed: $err"; return }
        Update-Prerequisite
    }
})

$ui.BtnSignIn.Add_Click({ Start-SignIn })

$ui.TxtPwshCmd.Text = Get-PowerShell7InstallCommand
$ui.BtnCopyPwshCmd.Add_Click({ [Windows.Clipboard]::SetText($ui.TxtPwshCmd.Text) })
$ui.BtnRecheckPwsh.Add_Click({ Update-Prerequisite })

$ui.BtnUp.Add_Click({
    $item = $ui.GridSkus.SelectedItem
    if ($item) { Move-SkuRow -Item $item -To ($rows.IndexOf($item) - 1) }
})
$ui.BtnDown.Add_Click({
    $item = $ui.GridSkus.SelectedItem
    if ($item) { Move-SkuRow -Item $item -To ($rows.IndexOf($item) + 1) }
})
# Drag and drop rows by the grip column (Preview events: TextBoxes in cells would swallow the bubbling ones)
function Find-Ancestor {
    param($Element, [type]$Type)
    while ($Element -and -not ($Element -is $Type)) {
        $Element = if ($Element -is [Windows.Media.Visual] -or $Element -is [Windows.Media.Media3D.Visual3D]) {
            [Windows.Media.VisualTreeHelper]::GetParent($Element)
        } else { [Windows.LogicalTreeHelper]::GetParent($Element) }
    }
    return $Element
}

$drag = @{ Item = $null; Start = $null; Row = $null }

function Set-DropIndicator {
    <# Accent line above or below the target row while dragging. #>
    param($Row, [bool]$Below)
    if ($drag.Row -and $drag.Row -ne $Row) { $drag.Row.ClearValue([Windows.Controls.Control]::BorderThicknessProperty); $drag.Row.ClearValue([Windows.Controls.Control]::BorderBrushProperty) }
    $drag.Row = $Row
    if ($Row) {
        $Row.BorderBrush = Get-Brush Accent
        $Row.BorderThickness = if ($Below) { '0,0,0,3' } else { '0,3,0,0' }
    }
}

function Move-SkuRow {
    <# Moves a row, keeps it selected and briefly highlights it (skipped when animations are off). #>
    param($Item, [int]$To)
    $from = $rows.IndexOf($Item)
    if ($from -lt 0 -or $To -lt 0 -or $To -ge $rows.Count -or $from -eq $To) { return }
    $rows.Move($from, $To)
    $ui.GridSkus.SelectedItem = $Item
    $ui.GridSkus.ScrollIntoView($Item)
    if (-not [Windows.SystemParameters]::ClientAreaAnimation -or $ThemeName -eq 'HighContrast') { return }
    $ui.GridSkus.UpdateLayout()
    $container = $ui.GridSkus.ItemContainerGenerator.ContainerFromItem($Item)
    if (-not $container) { return }
    $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($T.SelBg))
    $container.Background = $brush
    $anim = New-Object Windows.Media.Animation.ColorAnimation
    $anim.To = [Windows.Media.Color][Windows.Media.ColorConverter]::ConvertFromString($T.Surface)
    $anim.Duration = [Windows.Duration][TimeSpan]::FromMilliseconds(700)
    $anim.Add_Completed({ $container.ClearValue([Windows.Controls.Control]::BackgroundProperty) }.GetNewClosure())
    $brush.BeginAnimation([Windows.Media.SolidColorBrush]::ColorProperty, $anim)
}

$ui.GridSkus.Add_PreviewMouseLeftButtonDown({
    param($s, $e)
    $src = $e.OriginalSource
    if ($src.Tag -eq 'grip' -or ($src.Parent -and $src.Parent.Tag -eq 'grip')) {
        $drag.Item  = $src.DataContext
        $drag.Start = $e.GetPosition($ui.GridSkus)
        $ui.GridSkus.SelectedItem = $drag.Item
    }
    else { $drag.Item = $null }
})
$ui.GridSkus.Add_PreviewMouseMove({
    param($s, $e)
    if (-not $drag.Item -or $e.LeftButton -ne 'Pressed') { return }
    $pos = $e.GetPosition($ui.GridSkus)
    if ([math]::Abs($pos.Y - $drag.Start.Y) -lt [Windows.SystemParameters]::MinimumVerticalDragDistance) { return }
    $item = $drag.Item
    $drag.Item = $null
    $null = [Windows.DragDrop]::DoDragDrop($ui.GridSkus, $item, [Windows.DragDropEffects]::Move)
    Set-DropIndicator -Row $null
})
$ui.GridSkus.Add_PreviewDragOver({
    param($s, $e)
    $e.Effects = [Windows.DragDropEffects]::Move
    $item = $e.Data.GetData([M365Lr.SkuRow2])
    $row  = Find-Ancestor -Element $e.OriginalSource -Type ([Windows.Controls.DataGridRow])
    if ($item -and $row -and $row.Item -ne $item) {
        Set-DropIndicator -Row $row -Below ($rows.IndexOf($row.Item) -gt $rows.IndexOf($item))
    }
    else { Set-DropIndicator -Row $null }
    $e.Handled = $true
})
$ui.GridSkus.Add_PreviewDragLeave({ Set-DropIndicator -Row $null })
$ui.GridSkus.Add_PreviewDrop({
    param($s, $e)
    $item = $e.Data.GetData([M365Lr.SkuRow2])
    $row  = Find-Ancestor -Element $e.OriginalSource -Type ([Windows.Controls.DataGridRow])
    Set-DropIndicator -Row $null
    if (-not $item) { return }
    $e.Handled = $true   # keep in-cell TextBoxes from treating it as a text drop
    $to = if ($row) { $rows.IndexOf($row.Item) } else { $rows.Count - 1 }
    Move-SkuRow -Item $item -To $to
})

# Keyboard alternative to drag and drop: Alt+Up / Alt+Down on the focused or selected row
$ui.GridSkus.Add_PreviewKeyDown({
    param($s, $e)
    if ($e.Key -ne 'System' -or [Windows.Input.Keyboard]::Modifiers -ne 'Alt') { return }
    $delta = switch ($e.SystemKey) { 'Up' { -1 } 'Down' { 1 } default { 0 } }
    if (-not $delta) { return }
    $row  = Find-Ancestor -Element ([Windows.Input.Keyboard]::FocusedElement) -Type ([Windows.Controls.DataGridRow])
    $item = if ($row) { $row.Item } else { $ui.GridSkus.SelectedItem }
    if ($item) { Move-SkuRow -Item $item -To ($rows.IndexOf($item) + $delta) }
    $e.Handled = $true
})

$ui.BtnAll.Add_Click({ foreach ($r in $rows) { $r.Monitor = $true } })
$ui.BtnNone.Add_Click({ foreach ($r in $rows) { $r.Monitor = $false } })
$ui.BtnPaid.Add_Click({ foreach ($r in $rows) { $r.Monitor = $r.Total -lt 10000 } })
$ui.BtnSuggest.Add_Click({
    foreach ($r in $rows) { $r.Threshold = Get-SuggestedThreshold -Enabled $r.Total }
})

$ui.ChkReport.Add_Click({ $ui.PnlReport.IsEnabled = [bool]$ui.ChkReport.IsChecked })
$ui.RbAccNew.Add_Checked({ Update-AccountMode })
$ui.RbAccExisting.Add_Checked({ Update-AccountMode })

$ui.BtnTestReport.Add_Click({
    $ui.PrgMain.IsIndeterminate = $true
    Start-Job2 -Arguments @{
        Credential = $script:state.Credential; InstallPath = $ui.TxtInstallPath.Text.Trim(); DataPath = $ui.TxtDataPath.Text.Trim()
        TaskName = $TaskName; Engine = (Get-Engine)
    } -Script {
        param([pscredential]$Credential, $InstallPath, $DataPath, $TaskName, $Engine)
        Write-SetupLog 'Test report to Teams' -Level Step
        Invoke-ReportTest -Credential $Credential -InstallPath $InstallPath -DataPath $DataPath -TaskName $TaskName -Engine $Engine
    } -OnDone {
        param($result, $err)
        $ui.PrgMain.IsIndeterminate = $false
        if ($err) { Write-UiLog -Message $err -Level Error }
    }
})
$ui.BtnOpenFolder.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$($ui.TxtDataPath.Text.Trim())`"" })
foreach ($l in 'LnkDocs', 'LnkSite') {
    $ui[$l].Add_RequestNavigate({ param($s, $e) Start-Process $e.Uri.AbsoluteUri; $e.Handled = $true })
}
$ui.BtnCopyLog.Add_Click({ [Windows.Clipboard]::SetText($ui.TxtLog.Text) })

#endregion

#region Init and run

$ui.TxtTenant.Text      = $TenantId
$ui.ExpSignInOptions.IsExpanded = [bool]$TenantId
$ui.TxtInstallPath.Text = $InstallPath
$ui.TxtDataPath.Text    = $DataPath
$ui.TxtAppName.Text     = $AppDisplayName
$ui.TxtAccount.Text     = $DefaultAccount
0..23 | ForEach-Object { $null = $ui.CmbHour.Items.Add(('{0:00}:00' -f $_)) }
$ui.CmbHour.SelectedIndex = 8
# Check interval: presets plus "Custom..." with a numbers-only field
$script:IntervalPresets = [ordered]@{
    '5 minutes' = 5; '10 minutes' = 10; '15 minutes' = 15; '30 minutes' = 30
    '1 hour' = 60; '2 hours' = 120; '4 hours' = 240; '12 hours' = 720; '24 hours' = 1440
}
$script:IntervalCustom = 'Custom...'
foreach ($k in $IntervalPresets.Keys) { $null = $ui.CmbInterval.Items.Add($k) }
$null = $ui.CmbInterval.Items.Add($IntervalCustom)
$ui.CmbInterval.SelectedItem = '15 minutes'

function Update-IntervalCustom {
    $custom = $ui.CmbInterval.SelectedItem -eq $IntervalCustom
    $vis = if ($custom) { 'Visible' } else { 'Collapsed' }
    $ui.TxtIntervalCustom.Visibility = $vis
    $ui.LblIntervalUnit.Visibility = $vis
    if ($custom -and -not $ui.TxtIntervalCustom.Text) { $ui.TxtIntervalCustom.Text = '45' }
    if ($custom) { $null = $ui.TxtIntervalCustom.Focus() }
}
$ui.CmbInterval.Add_SelectionChanged({ Update-IntervalCustom })
# Digits only (typing); pasted text is checked on Next
$ui.TxtIntervalCustom.Add_PreviewTextInput({ param($s, $e) $e.Handled = $e.Text -notmatch '^\d+$' })

function Set-UiInterval {
    param([int]$Minutes)
    $preset = @($IntervalPresets.Keys | Where-Object { $IntervalPresets[$_] -eq $Minutes })
    if ($preset.Count) { $ui.CmbInterval.SelectedItem = $preset[0] }
    else { $ui.TxtIntervalCustom.Text = [string]$Minutes; $ui.CmbInterval.SelectedItem = $IntervalCustom }
}

function Update-IntervalState {
    # Report only: the task runs at the report times, no interval needed
    $alerts = [bool]$ui.ChkAlerts.IsChecked
    $ui.CmbInterval.IsEnabled = $alerts
    $ui.TxtIntervalCustom.IsEnabled = $alerts
    $ui.TxtIntervalHint.Text = if ($alerts) { 'How often the task checks for shortages. Determines how fast an alert arrives.' }
    else { 'Alerts are off: the task only runs on the report days at the report hour, no interval needed.' }
}
$ui.ChkAlerts.Add_Click({ Update-IntervalState })
Update-IntervalState
1..5 | ForEach-Object { $null = $ui.CmbCertYears.Items.Add($_) }
$ui.CmbCertYears.SelectedItem = $CertValidYears
Update-AccountMode

# Offer reconfigure/uninstall only when something is installed
$installed = (Test-Path (Join-Path $InstallPath 'config.json')) -or [bool](Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue)
$ui.RbReconfigure.IsEnabled = $installed
$ui.RbUninstall.IsEnabled   = $installed
$ui.RbRenew.IsEnabled       = $installed

# Prefer PowerShell 7 when a machine-wide install exists (Windows PowerShell 5.1 is deprecated)
if (Test-PowerShell7Usable) { $ui.CmbEngine.SelectedIndex = 1 }
$window.Add_Loaded({ Update-Prerequisite })
try {
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ui.BrdSignInStatus, [Windows.Automation.AutomationLiveSetting]::Polite)
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ui.TxtError, [Windows.Automation.AutomationLiveSetting]::Assertive)
}
catch { Write-Verbose 'Live regions need .NET Framework 4.7.1 or later.' }
# Dark title bar on Windows 10 20H1+ / 11 (attribute 20, older builds 19); ignored in Windows high contrast
$window.Add_SourceInitialized({
    $hwnd = (New-Object Windows.Interop.WindowInteropHelper($window)).Handle
    $on = 1
    if ([M365Lr.Dwm]::DwmSetWindowAttribute($hwnd, 20, [ref]$on, 4) -ne 0) { $null = [M365Lr.Dwm]::DwmSetWindowAttribute($hwnd, 19, [ref]$on, 4) }
})

function Set-Theme {
    <# Switches all colors at runtime by replacing the brush resources. #>
    param([ValidateSet('Default', 'HighContrast')][string]$Name)
    $script:ThemeName = $Name
    $script:T = Get-ThemeToken -Name $Name
    foreach ($k in @($script:T.Keys)) {
        $window.Resources.Remove($k)
        # Pass the unwrapped .NET object: WPF would otherwise receive the PSObject wrapper and fail
        $brush = New-ThemeBrush -Hex $script:T[$k]
        $window.Resources.Add($k, $brush.psobject.BaseObject)
    }
    # Colors set in code are re-applied
    Show-Page
    if ($script:state.Status) { Set-SignInStatus -Text $script:state.Status.Text -Kind $script:state.Status.Kind }
}
$ui.ChkContrast.IsChecked = $ThemeName -eq 'HighContrast'
$ui.ChkContrast.Add_Click({
    try { Set-Theme -Name $(if ($ui.ChkContrast.IsChecked) { 'HighContrast' } else { 'Default' }) }
    catch {
        [Windows.MessageBox]::Show("Could not switch the color scheme: $($_.Exception.Message)", 'M365 License Report', 'OK', 'Warning') | Out-Null
    }
})

# Last line of defense: show unexpected UI errors instead of closing the wizard
$window.Dispatcher.Add_UnhandledException({
    param($s, $e)
    $e.Handled = $true
    $msg = $e.Exception.Message
    if ($e.Exception.InnerException) { $msg += "`n`n" + $e.Exception.InnerException.Message }
    [Windows.MessageBox]::Show("Unexpected error:`n`n$msg", 'M365 License Report', 'OK', 'Error') | Out-Null
})
Show-Page
$null = $window.ShowDialog()

# Cleanup
$timer.Stop()
try {
    $cleanup = [powershell]::Create(); $cleanup.Runspace = $runspace
    $null = $cleanup.AddScript({ if (Get-MgContext) { Disconnect-MgGraph | Out-Null } }).Invoke()
    $cleanup.Dispose()
}
catch { Write-Verbose "Graph disconnect skipped: $($_.Exception.Message)" }
$runspace.Close()

#endregion
