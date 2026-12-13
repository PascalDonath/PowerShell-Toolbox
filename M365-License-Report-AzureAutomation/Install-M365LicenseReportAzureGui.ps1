<#
.SYNOPSIS
    Graphical setup wizard (WPF) for the Azure Automation variant of the M365 License Report.

.DESCRIPTION
    Installer for the Azure Automation variant, as a wizard:

      Start       deploy / remove, prerequisite check
      Sign in     Azure sign-in, subscription; reads the tenant's licenses and the subscription's policies
      Licenses    licenses read live from the tenant: monitor, display name, threshold, order
      Report      alerts, report days and hour, time zone, check interval (incl. custom), Teams webhook
      Resources   region, naming template, tags (pre-filled from policies), hardening
      Summary     review + pre-flight check by Azure against all assigned policies
      Run         live progress, test job, portal link

    All work runs in a background runspace, so the window stays responsive.
    Logic lives in M365LicenseReport.Azure.psm1.
    Look and feel: same theme as Install-M365LicenseReportGui.ps1.

.NOTES
    Run as   : normal user (no elevation needed, nothing is changed on this machine)
    Modules  : Az.Accounts (3.x+), Az.Resources; the wizard offers to install them
    Azure    : Owner on the subscription
    Entra    : Privileged Role Administrator or Global Administrator (Graph app role for the managed identity)
    PS       : Windows PowerShell 5.1 or PowerShell 7+ on Windows

.EXAMPLE
    .\Install-M365LicenseReportAzureGui.ps1
.EXAMPLE
    .\Install-M365LicenseReportAzureGui.ps1 -TenantId 'contoso.onmicrosoft.com'
#>
[CmdletBinding()]
param(
    # --- Defaults shown in the wizard ---
    [string]$TenantId          = ''
)

# --- Constants ---
$ModulePath  = Join-Path $PSScriptRoot 'M365LicenseReport.Azure.psm1'
$RunbookFile = Join-Path $PSScriptRoot 'Invoke-M365LicenseReport.Runbook.ps1'
# Shown until the real region list of the subscription is loaded after sign-in
$Regions     = @('westeurope', 'northeurope', 'germanywestcentral', 'swedencentral', 'uksouth', 'eastus', 'eastus2', 'westus2', 'centralus', 'canadacentral', 'australiaeast', 'southeastasia', 'japaneast', 'centralindia')

$ErrorActionPreference = 'Stop'
$StartupLog = Join-Path $env:TEMP 'M365LicenseReportAzureGui.log'

# Startup errors: show them instead of a window that silently disappears, and keep a log
trap {
    $msg = "$($_.Exception.Message)`r`n`r`n$($_.InvocationInfo.PositionMessage)`r`n`r`n$($_.ScriptStackTrace)"
    try {
        Add-Content -Path $StartupLog -Value ("[{0:yyyy-MM-dd HH:mm:ss}] PS {1} {2} STA={3} Admin={4}`r`n{5}`r`n" -f (Get-Date), $PSVersionTable.PSVersion,
            (Get-Process -Id $PID).Path, ([Threading.Thread]::CurrentThread.GetApartmentState()),
            ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator), $msg)
    } catch { $null = $_ }
    try {
        Add-Type -AssemblyName PresentationFramework
        [Windows.MessageBox]::Show("Setup could not start:`n`n$msg`n`nLog: $StartupLog", 'M365 License Report', 'OK', 'Error') | Out-Null
    } catch { Write-Host $msg -ForegroundColor Red }
    break
}

#region Bootstrap: Windows, STA

# Files extracted from a downloaded ZIP carry the "from the internet" mark; unblock the siblings once
Get-ChildItem -Path $PSScriptRoot -File -Include *.ps1, *.psm1 -Recurse -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue

if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'This wizard requires Windows.' }

if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    # Restart with the same engine in STA (required by WPF)
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', "`"$PSCommandPath`"")
    foreach ($kv in $PSBoundParameters.GetEnumerator()) {
        if ($kv.Value -is [switch]) { if ($kv.Value.IsPresent) { $argList += "-$($kv.Key)" } }
        else { $argList += "-$($kv.Key)"; $argList += "`"$($kv.Value)`"" }
    }
    Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $argList -WorkingDirectory $PSScriptRoot
    return
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Import-Module $ModulePath -Force

# Tag row for the tag grid (C# 5 syntax for Windows PowerShell 5.1)
if (-not ('M365LrAz.SkuRow' -as [type])) {
    Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
namespace M365LrAz {
    public static class Dwm {
        [DllImport("dwmapi.dll")]
        public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);
    }
    public class SkuRow : INotifyPropertyChanged {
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
    public class TagRow : INotifyPropertyChanged {
        public event PropertyChangedEventHandler PropertyChanged;
        private void Changed(string name) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(name)); }
        private string _name = ""; private string _value = ""; private string _note = ""; private bool _required;
        public string Name     { get { return _name; }     set { _name = value;     Changed("Name"); } }
        public string Value    { get { return _value; }    set { _value = value;    Changed("Value"); } }
        public string Note     { get { return _note; }     set { _note = value;     Changed("Note"); } }
        public bool IsRequired { get { return _required; } set { _required = value; Changed("IsRequired"); Changed("CanEditName"); Changed("CanDelete"); } }
        public bool CanEditName { get { return !_required; } }
        public bool CanDelete   { get { return !_required; } }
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
        Title="M365 License Report - Azure setup" Width="1000" Height="720" MinWidth="880" MinHeight="620"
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
            <TextBlock Text="Azure Automation setup" Foreground="{DynamicResource Muted}" FontSize="12.5"/>
          </StackPanel>
          <Border x:Name="StepBg0" Style="{StaticResource StepPill}"><TextBlock x:Name="Step0" Text="1   Start" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg1" Style="{StaticResource StepPill}"><TextBlock x:Name="Step1" Text="2   Sign in" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg2" Style="{StaticResource StepPill}"><TextBlock x:Name="Step2" Text="3   Licenses" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg3" Style="{StaticResource StepPill}"><TextBlock x:Name="Step3" Text="4   Alerts and report" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg4" Style="{StaticResource StepPill}"><TextBlock x:Name="Step4" Text="5   Resources" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg5" Style="{StaticResource StepPill}"><TextBlock x:Name="Step5" Text="6   Summary" Style="{StaticResource Step}"/></Border>
          <Border x:Name="StepBg6" Style="{StaticResource StepPill}"><TextBlock x:Name="Step6" Text="7   Run" Style="{StaticResource Step}"/></Border>
        </StackPanel>
        <StackPanel DockPanel.Dock="Bottom" VerticalAlignment="Bottom" Margin="4,0,0,0">
          <CheckBox x:Name="ChkContrast" Content="High contrast" FontWeight="SemiBold" Margin="0,0,0,18"
                    ToolTip="Switch to a high contrast color scheme (follows Windows if high contrast is turned on there)"/>
          <TextBlock Foreground="{DynamicResource Muted}" FontSize="12" TextWrapping="Wrap" Margin="0,0,0,14"
                     Text="Runs as Azure Automation runbook with a managed identity. No certificate, no secret on any machine."/>
          <TextBlock FontSize="12.5" Margin="0,0,0,4">
            <Hyperlink x:Name="LnkDocs" NavigateUri="https://github.com/PascalDonath/PowerShell-Toolbox/tree/main/M365-License-Report-AzureAutomation" FontWeight="SemiBold">Documentation</Hyperlink>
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
          <TextBlock Style="{StaticResource Lead}" Text="This wizard runs the license monitoring as an Azure Automation runbook: one resource group, one Automation account, managed identity, no private endpoints. It reads your Azure policies and checks the deployment against them. Nothing is changed before the summary page."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="What do you want to do?" Style="{StaticResource Label}" Margin="0,0,0,6"/>
              <RadioButton x:Name="RbDeploy" Content="Deploy or update - Automation account, runbook, schedule, Graph permission" IsChecked="True" GroupName="Mode"/>
              <RadioButton x:Name="RbRemove" Content="Remove - delete the resource group (optional: cancel the subscription)" GroupName="Mode"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Prerequisites" Style="{StaticResource Label}" Margin="0,0,0,6"/>
              <StackPanel x:Name="PnlPrereq"/>
              <Button x:Name="BtnModules" Content="Install missing modules" HorizontalAlignment="Left" Margin="0,8,0,0" Visibility="Collapsed"/>
              <TextBlock Style="{StaticResource Hint}" Margin="0,8,0,0"
                         Text="No local admin rights needed: nothing is changed on this machine, modules are installed for the current user. Azure: Owner on the subscription. For the Graph permission of the managed identity: Privileged Role Administrator or Global Administrator."/>
            </StackPanel>
          </Border>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 1: Sign in -->
      <ScrollViewer x:Name="Page1" Visibility="Collapsed" VerticalScrollBarVisibility="Auto">
        <StackPanel>
          <TextBlock Text="Sign in" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="Sign in to Azure with an account that is Owner of the test subscription. A browser window opens."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Tenant (optional)" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="Domain or tenant ID. Empty = home tenant of the account."/>
              <TextBox x:Name="TxtTenant" Width="420" HorizontalAlignment="Left" AutomationProperties.Name="Tenant"/>
              <CheckBox x:Name="ChkBrowser" Content="Sign in with the system browser instead of the Windows account picker" Margin="0,2,0,10"/>
              <Button x:Name="BtnSignIn" Content="Sign in" Style="{StaticResource Primary}" HorizontalAlignment="Left"/>
              <Border x:Name="BrdSignInStatus" CornerRadius="8" Padding="12,8" Margin="0,12,0,0" Visibility="Collapsed">
                <TextBlock x:Name="TxtSignInStatus" TextWrapping="Wrap"/>
              </Border>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Subscription" Style="{StaticResource Label}"/>
              <ComboBox x:Name="CmbSubscription" Width="520" HorizontalAlignment="Left" IsEnabled="False" AutomationProperties.Name="Subscription"/>
            </StackPanel>
          </Border>
        </StackPanel>
      </ScrollViewer>

      <!-- Page 4: Resources -->
      <ScrollViewer x:Name="Page4" Visibility="Collapsed" VerticalScrollBarVisibility="Auto">
        <StackPanel>
          <TextBlock Text="Azure resources" Style="{StaticResource H1}"/>
          <TextBlock Style="{StaticResource Lead}" Text="Everything goes into one resource group. The defaults work in open subscriptions; change names, region or tags only if your Azure policies require it."/>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Region" Style="{StaticResource Label}"/>
              <ComboBox x:Name="CmbRegion" Width="400" HorizontalAlignment="Left" AutomationProperties.Name="Region"/>
              <TextBlock Text="Naming template" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="{}{type} becomes rg, aa, rte, rb, sch, var-config, ...; {region} the short region code (gwc, weu, ...). Examples: {type}-licreport-{region}-001 or contoso-{type}-licreport-prd. Single names can be changed below; changing the template resets them."/>
              <TextBox x:Name="TxtTemplate" Width="420" HorizontalAlignment="Left" FontFamily="Cascadia Mono, Consolas" AutomationProperties.Name="Naming template"/>
              <CheckBox x:Name="ChkAdaptNames" Content="Try to adapt the names to the naming policies of the subscription" IsChecked="True" Margin="0,0,0,2"/>
              <TextBlock x:Name="TxtAdaptInfo" Style="{StaticResource Hint}" Margin="26,0,0,10"
                         Text="Works only for simple rules (prefix and/or suffix, e.g. rg-* or *-prd). Other rules are only checked, the names stay as they are."/>
              <Grid x:Name="GrdNames" Margin="0,6,0,0">
                <Grid.ColumnDefinitions><ColumnDefinition Width="170"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                <TextBlock Grid.Row="0" Grid.Column="0" Text="Resource group" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtRg" Grid.Row="0" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Resource group"/>
                <TextBlock Grid.Row="1" Grid.Column="0" Text="Automation account" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtAa" Grid.Row="1" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Automation account"/>
                <TextBlock Grid.Row="2" Grid.Column="0" Text="Runtime environment" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtRte" Grid.Row="2" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Runtime environment"/>
                <TextBlock Grid.Row="3" Grid.Column="0" Text="Runbook" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtRb" Grid.Row="3" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Runbook"/>
                <TextBlock Grid.Row="4" Grid.Column="0" Text="Schedule" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtSch" Grid.Row="4" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Schedule"/>
                <TextBlock Grid.Row="5" Grid.Column="0" Text="Variable: config" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtVarCfg" Grid.Row="5" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Variable: config"/>
                <TextBlock Grid.Row="6" Grid.Column="0" Text="Variable: state" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtVarState" Grid.Row="6" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Variable: state"/>
                <TextBlock Grid.Row="7" Grid.Column="0" Text="Variable: webhook" Foreground="{DynamicResource Muted}" VerticalAlignment="Center" Margin="0,0,0,8"/>
                <TextBox x:Name="TxtVarHook" Grid.Row="7" Grid.Column="1" Margin="0,0,0,6" AutomationProperties.Name="Variable: webhook"/>
              </Grid>
              <Border x:Name="BrdNameRules" CornerRadius="8" Padding="12,8" Margin="0,4,0,0" Visibility="Collapsed">
                <TextBlock x:Name="TxtNameRules" TextWrapping="Wrap"/>
              </Border>
              <Border x:Name="BrdPolicy" CornerRadius="8" Padding="12,8" Margin="0,8,0,0" Visibility="Collapsed">
                <TextBlock x:Name="TxtPolicy" TextWrapping="Wrap"/>
              </Border>
            </StackPanel>
          </Border>
          <Border x:Name="CardTags" Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Tags" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="Optional, as in the Azure portal: type a name and value, a new row appears. Tags required by your policies are added automatically. Set on the resource group and every resource."/>
              <DataGrid x:Name="GridTags" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False"
                        CanUserSortColumns="False" CanUserReorderColumns="False" CanUserResizeRows="False" SelectionMode="Single"
                        HeadersVisibility="Column" GridLinesVisibility="Horizontal" RowHeight="40"
                        HorizontalGridLinesBrush="{DynamicResource Border}" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Border}" Foreground="{DynamicResource Text}"
                        AutomationProperties.Name="Tags">
                <DataGrid.Resources>
                  <Style TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}">
                    <Setter Property="Margin" Value="0,4,8,4"/>
                    <Setter Property="Padding" Value="6,2"/>
                  </Style>
                  <Style TargetType="DataGridCell">
                    <Setter Property="BorderThickness" Value="0"/>
                    <Setter Property="Background" Value="Transparent"/>
                    <Setter Property="Foreground" Value="{DynamicResource Text}"/>
                  </Style>
                </DataGrid.Resources>
                <DataGrid.Columns>
                  <DataGridTemplateColumn Header="Name" Width="*">
                    <DataGridTemplateColumn.CellTemplate>
                      <DataTemplate>
                        <TextBox Text="{Binding Name, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" IsReadOnly="{Binding IsRequired}" AutomationProperties.Name="Tag name"/>
                      </DataTemplate>
                    </DataGridTemplateColumn.CellTemplate>
                  </DataGridTemplateColumn>
                  <DataGridTemplateColumn Header="Value" Width="*">
                    <DataGridTemplateColumn.CellTemplate>
                      <DataTemplate>
                        <TextBox Text="{Binding Value, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding Name, StringFormat='Value for tag {0}'}"/>
                      </DataTemplate>
                    </DataGridTemplateColumn.CellTemplate>
                  </DataGridTemplateColumn>
                  <DataGridTextColumn Header="" Binding="{Binding Note}" Width="150" IsReadOnly="True">
                    <DataGridTextColumn.ElementStyle>
                      <Style TargetType="TextBlock"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource Warn}"/><Setter Property="FontSize" Value="12"/><Setter Property="TextWrapping" Value="Wrap"/></Style>
                    </DataGridTextColumn.ElementStyle>
                  </DataGridTextColumn>
                  <DataGridTemplateColumn Width="48">
                    <DataGridTemplateColumn.CellTemplate>
                      <DataTemplate>
                        <Button Tag="del" Content="&#x2715;" MinWidth="0" MinHeight="0" Padding="8,2" Margin="0,4,4,4" IsEnabled="{Binding CanDelete}"
                                ToolTip="Remove tag" AutomationProperties.Name="{Binding Name, StringFormat='Remove tag {0}'}"/>
                      </DataTemplate>
                    </DataGridTemplateColumn.CellTemplate>
                  </DataGridTemplateColumn>
                </DataGrid.Columns>
              </DataGrid>
            </StackPanel>
          </Border>
          <Border x:Name="CardHardening" Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Hardening" Style="{StaticResource Label}" Margin="0,0,0,4"/>
              <CheckBox x:Name="ChkNoPublic" Content="Disable public network access of the Automation account" IsChecked="True"/>
              <CheckBox x:Name="ChkNoLocalAuth" Content="Disable local authentication (Entra ID only)" IsChecked="True"/>
            </StackPanel>
          </Border>
          <Border x:Name="CardRemove" Style="{StaticResource Card}" Visibility="Collapsed">
            <StackPanel>
              <TextBlock Text="After deleting" Style="{StaticResource Label}" Margin="0,0,0,4"/>
              <CheckBox x:Name="ChkCancelSub" Content="Also cancel the subscription (only if nothing else is left in it)"/>
              <TextBlock Style="{StaticResource Hint}" Margin="26,0,0,0"
                         Text="Azure disables it now and deletes it after up to 90 days. The payment method can be removed after the final invoice."/>
            </StackPanel>
          </Border>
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
            <Run Text="Licenses read live from the tenant. Tick the licenses to monitor. Display name and threshold are editable. An alert is sent when available units drop to the threshold or below (-1 = report only, 0 = alert when none left)."/>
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
                  <TextBox Text="{Binding Name, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" ToolTip="{Binding Name}" AutomationProperties.Name="{Binding Sku, StringFormat='Display name for {0}'}"/>
                </DataTemplate>
              </DataGridTemplateColumn.CellTemplate>
            </DataGridTemplateColumn>
            <DataGridTextColumn Header="SKU" Binding="{Binding Sku}" Width="140">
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

      <!-- Page 3: Alerts and report -->
      <ScrollViewer x:Name="Page3" Visibility="Collapsed" VerticalScrollBarVisibility="Auto">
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
                <TextBlock Text="From" Style="{StaticResource Label}"/>
                <ComboBox x:Name="CmbHour" AutomationProperties.Name="Report hour" Width="120" HorizontalAlignment="Left"/>
              </StackPanel>
              <TextBlock Text="Time zone" Style="{StaticResource Label}" Margin="0,10,0,0"/>
              <TextBlock Style="{StaticResource Hint}" Text="Azure runs the job in UTC. Report day, report hour and check times below use this time zone, daylight saving included."/>
              <ComboBox x:Name="CmbTimeZone" Width="460" HorizontalAlignment="Left" AutomationProperties.Name="Time zone"/>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Check interval" Style="{StaticResource Label}"/>
              <TextBlock Style="{StaticResource Hint}" Text="How often Azure checks the licenses, i.e. how fast an alert arrives. Azure Automation runs at most once per hour. 500 job minutes per month are free; hourly checks cost at most a few cents."/>
              <ComboBox x:Name="CmbInterval" Width="300" HorizontalAlignment="Left" AutomationProperties.Name="Check interval"/>
              <StackPanel x:Name="PnlCustomInterval" Orientation="Horizontal" Margin="0,0,0,8" Visibility="Collapsed">
                <TextBlock Text="Every" VerticalAlignment="Center" Margin="0,0,8,8"/>
                <TextBox x:Name="TxtCustomHours" Width="60" TextAlignment="Right" AutomationProperties.Name="Custom interval in hours"/>
                <TextBlock Text="hours (1-24)" VerticalAlignment="Center" Margin="8,0,0,8"/>
              </StackPanel>
              <TextBlock Text="First check of the day at" Style="{StaticResource Label}"/>
              <ComboBox x:Name="CmbStartTime" Width="120" HorizontalAlignment="Left" AutomationProperties.Name="First check of the day"/>
              <Border x:Name="BrdRunTimes" CornerRadius="8" Padding="12,8" Margin="0,4,0,0">
                <TextBlock x:Name="TxtRunTimes" TextWrapping="Wrap"/>
              </Border>
            </StackPanel>
          </Border>
          <Border Style="{StaticResource Card}">
            <StackPanel>
              <TextBlock Text="Teams webhook" Style="{StaticResource Label}" Margin="0,0,0,4"/>
              <TextBlock Style="{StaticResource Hint}" Text="URL of the Teams Workflows webhook (Teams channel > Workflows > 'Post to a channel when a webhook request is received'). Stored only as encrypted Automation variable, never written to disk. On an update, paste it again."/>
              <PasswordBox x:Name="PwdHook" Margin="0,2,0,10" AutomationProperties.Name="Webhook URL"/>
              <CheckBox x:Name="ChkTestJob" Content="Send the full report to Teams once after deployment (test job)" IsChecked="True"/>
            </StackPanel>
          </Border>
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
          <CheckBox x:Name="ChkConfirm" Visibility="Collapsed"/>
        </StackPanel>
      </Grid>

      <!-- Page 6: Run -->
      <Grid x:Name="Page6" Visibility="Collapsed">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0">
          <TextBlock x:Name="TxtProgressTitle" Text="Working..." Style="{StaticResource H1}"/>
          <ProgressBar x:Name="PrgMain" Height="6" IsIndeterminate="True" Margin="0,4,0,12" AutomationProperties.Name="Progress"/>
        </StackPanel>
        <TextBox x:Name="TxtLog" Grid.Row="1" VerticalContentAlignment="Top" IsReadOnly="True" FontFamily="Cascadia Mono, Consolas" FontSize="12" Margin="0"
                 VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" TextWrapping="Wrap"
                 Background="{DynamicResource LogBg}" Foreground="{DynamicResource LogText}" BorderBrush="{DynamicResource Border}" Padding="12,10" AutomationProperties.Name="Log"/>
        <StackPanel Grid.Row="2" Orientation="Horizontal" Margin="0,10,0,0">
          <Button x:Name="BtnTestJob" Content="Send report to Teams again" Visibility="Collapsed"/>
          <Button x:Name="BtnDryRun" Content="Run DryRun job" Visibility="Collapsed"/>
          <Button x:Name="BtnPortal" Content="Open in Azure portal" Visibility="Collapsed"/>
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

# Page numbers (x:Name PageN in the XAML)
$Pg = @{ Start = 0; SignIn = 1; Licenses = 2; Report = 3; Resources = 4; Summary = 5; Run = 6 }
$Flows = @{
    Deploy = @(0, 1, 2, 3, 4, 5, 6)
    Remove = @(0, 1, 4, 5, 6)
}

$state = @{
    Flow        = $Flows.Deploy
    Index       = 0
    Mode        = 'Deploy'
    SignedIn    = $false
    Account     = ''
    TenantId    = ''
    Job         = $null
    Done        = $false
    Settings    = $null
    MissingMods = @()
    Status      = $null
    PolicyReq   = $null       # required tags / regions read from the subscription's policies
    PolicyError = $null       # why the policies could not be read
    Preflight   = $null       # result of the Azure validation (Passed / Blocked / Inconclusive)
}

# Tag grid, Azure-portal style: always one empty row at the end
$tagRows = New-Object 'System.Collections.ObjectModel.ObservableCollection[M365LrAz.TagRow]'
$ui.GridTags.ItemsSource = $tagRows

# License grid
$skuRows = New-Object 'System.Collections.ObjectModel.ObservableCollection[M365LrAz.SkuRow]'
$ui.GridSkus.ItemsSource = $skuRows

# Background runspace keeps the Azure sign-in across steps; logs come back through a queue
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
    Set-AzSetupLogHandler -Handler { param($Message, $Level) $sync.Queue.Enqueue(@($Level, $Message)) }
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
    $page = $state.Flow[$state.Index]
    $ui.BtnNext.IsEnabled = -not $Busy
    $ui.BtnBack.IsEnabled = -not $Busy -and $state.Index -gt 0 -and $page -ne $Pg.Run
    foreach ($b in 'BtnSignIn', 'BtnModules', 'BtnTestJob', 'BtnDryRun') { $ui[$b].IsEnabled = -not $Busy }
    $ui.PrgMain.IsIndeterminate = $Busy
    $window.Cursor = if ($Busy) { [Windows.Input.Cursors]::AppStarting } else { $null }
}

function Write-UiLog {
    param([string]$Message, [string]$Level = 'Info')
    $prefix = switch ($Level) { 'Step' { "`r`n== " } 'Success' { '   OK  ' } 'Warn' { '   !   ' } 'Error' { '   ERR ' } 'Detail' { '       ' } default { '   ' } }
    $ui.TxtLog.AppendText("$prefix$Message`r`n")
    $ui.TxtLog.ScrollToEnd()
    if ($state.Flow[$state.Index] -eq $Pg.SignIn -and $state.Job -and $Level -in 'Info', 'Success') { Set-SignInStatus -Text $Message -Kind Neutral }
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

#region Helpers

function Set-StatusBox {
    <# Colored status line (border + text), kinds: Success, Error, Warn, Neutral. #>
    param($Border, $TextBlock, [string]$Text, [ValidateSet('Success', 'Error', 'Warn', 'Neutral')][string]$Kind)
    $Border.Visibility = if ($Text) { 'Visible' } else { 'Collapsed' }
    $TextBlock.Text = $Text
    switch ($Kind) {
        'Success' { $Border.Background = Get-Brush SuccessSoft; $TextBlock.Foreground = Get-Brush Success }
        'Error'   { $Border.Background = Get-Brush ErrorSoft;   $TextBlock.Foreground = Get-Brush Error }
        'Warn'    { $Border.Background = Get-Brush WarnSoft;    $TextBlock.Foreground = Get-Brush Warn }
        default   { $Border.Background = Get-Brush Tint;        $TextBlock.Foreground = Get-Brush Text }
    }
    $Border.BorderBrush = $TextBlock.Foreground
    $Border.BorderThickness = if ($ThemeName -eq 'HighContrast') { 1 } else { 0 }
}

function Set-SignInStatus {
    param([string]$Text, [string]$Kind = 'Neutral')
    $script:state.Status = @{ Text = $Text; Kind = $Kind }
    Set-StatusBox -Border $ui.BrdSignInStatus -TextBlock $ui.TxtSignInStatus -Text $Text -Kind $Kind
}

function Get-Mode {
    if ($ui.RbRemove.IsChecked) { return 'Remove' }
    return 'Deploy'
}

$NameBoxes = [ordered]@{
    ResourceGroupName = 'TxtRg'; AutomationAccountName = 'TxtAa'; RuntimeEnvName = 'TxtRte'; RunbookName = 'TxtRb'
    ScheduleName = 'TxtSch'; VarConfigName = 'TxtVarCfg'; VarStateName = 'TxtVarState'; VarWebhookName = 'TxtVarHook'
}

$NameTypeMap = @{
    ResourceGroupName     = 'Microsoft.Resources/subscriptions/resourceGroups'
    AutomationAccountName = 'Microsoft.Automation/automationAccounts'
    RuntimeEnvName        = 'Microsoft.Automation/automationAccounts/runtimeEnvironments'
    RunbookName           = 'Microsoft.Automation/automationAccounts/runbooks'
    ScheduleName          = 'Microsoft.Automation/automationAccounts/schedules'
    VarConfigName         = 'Microsoft.Automation/automationAccounts/variables'
    VarStateName          = 'Microsoft.Automation/automationAccounts/variables'
    VarWebhookName        = 'Microsoft.Automation/automationAccounts/variables'
}

# Type codes the template puts at {type} (same as in the module)
$NameTypeCode = @{
    ResourceGroupName = 'rg'; AutomationAccountName = 'aa'; RuntimeEnvName = 'rte'; RunbookName = 'rb'; ScheduleName = 'sch'
    VarConfigName = 'var-config'; VarStateName = 'var-state'; VarWebhookName = 'var-webhook'
}

function Get-AdaptedName {
    <#
        QoL: applies simple naming rules (like-pattern with one *, i.e. prefix and/or suffix) to a proposed name.
        Anything more complex is left alone; the normal check still reports it.
    #>
    param([string]$Name, [string]$Field, $Rules)
    $type = $NameTypeMap[$Field]
    foreach ($r in @($Rules)) {
        if (-not $r -or $r.Op -ne 'notLike') { continue }
        if (@($r.Types).Count -and @($r.Types) -notcontains $type) { continue }
        $p = [string]$r.Pattern
        if (([regex]::Matches($p, '\*')).Count -ne 1) { continue }
        $i = $p.IndexOf('*')
        $pre = $p.Substring(0, $i); $suf = $p.Substring($i + 1)
        if ($pre -and -not $Name.StartsWith($pre, [StringComparison]::OrdinalIgnoreCase)) {
            # The policy prefix replaces the template's type prefix (rg-...), instead of stacking (rgtest-rg-...)
            $code = "$($NameTypeCode[$Field])-"
            if ($Name.StartsWith($code, [StringComparison]::OrdinalIgnoreCase)) { $Name = $Name.Substring($code.Length) }
            $sep = ''
            if ($pre -notmatch '[-_.]$') { $sep = '-' }
            $Name = $pre + $sep + $Name
        }
        if ($suf -and -not $Name.EndsWith($suf, [StringComparison]::OrdinalIgnoreCase)) {
            $sep = ''
            if ($suf -notmatch '^[-_.]') { $sep = '-' }
            $Name = $Name + $sep + $suf
        }
    }
    return $Name
}

function Update-NamesFromTemplate {
    <# Regenerates all single names from the template (and region), optionally adapted to simple naming policies. #>
    $tpl = $ui.TxtTemplate.Text.Trim()
    if (-not $tpl) { return }
    $loc = Get-UiRegion
    if (-not $loc) { $loc = 'westeurope' }
    $names = Get-AzLicReportName -Template $tpl -Location $loc
    $rules = @()
    if ($ui.ChkAdaptNames.IsChecked -and $state.PolicyReq) { $rules = @($state.PolicyReq.NamingRules) }
    $script:SuppressNameEvents = $true
    foreach ($k in $NameBoxes.Keys) {
        $n = $names[$k]
        if ($rules.Count) { $n = Get-AdaptedName -Name $n -Field $k -Rules $rules }
        $ui[$NameBoxes[$k]].Text = $n
    }
    $script:SuppressNameEvents = $false
    Update-NameRule
}

function Get-PolicyNameFinding {
    <# Names against the naming rules read from the subscription's policies (Deploy only). #>
    $req = $state.PolicyReq
    if ($state.Mode -ne 'Deploy' -or -not $req -or @($req.NamingRules).Count -eq 0) { return }
    try { Test-AzPolicyNaming -Settings (Get-UiSetting) -NamingRules $req.NamingRules } catch { $_.Exception.Message }
}

function Update-NameRule {
    <# Azure naming rules (always) - independent of any policy. #>
    try { $bad = @(Test-AzLicReportName -Settings (Get-UiSetting)) } catch { $bad = @($_.Exception.Message) }
    $pol = @(Get-PolicyNameFinding)
    $parts = @()
    if ($bad.Count) { $parts += "Not valid in Azure:`n" + (($bad | ForEach-Object { "- $_" }) -join "`n") }
    if ($pol.Count) { $parts += "Blocked by your naming policy:`n" + (($pol | ForEach-Object { "- $_" }) -join "`n") }
    if ($parts.Count) { Set-StatusBox -Border $ui.BrdNameRules -TextBlock $ui.TxtNameRules -Kind Error -Text ($parts -join "`n") }
    elseif ($state.PolicyReq -and @($state.PolicyReq.NamingRules).Count) {
        Set-StatusBox -Border $ui.BrdNameRules -TextBlock $ui.TxtNameRules -Kind Success -Text ([char]0x2714 + '  All names match the naming policies of this subscription.')
    }
    else { Set-StatusBox -Border $ui.BrdNameRules -TextBlock $ui.TxtNameRules -Kind Neutral -Text '' }
    Clear-Preflight
}

function Clear-Preflight {
    <# Any change after a pre-flight run makes its result stale. #>
    $script:state.Preflight = $null
}

function Add-TagRow {
    param([string]$Name = '', [string]$Value = '', [string]$Note = '', [bool]$Required = $false)
    $row = New-Object M365LrAz.TagRow
    $row.Name = $Name; $row.Value = $Value; $row.Note = $Note; $row.IsRequired = $Required
    $row.add_PropertyChanged({ Update-TagRow; Clear-Preflight })
    # Insert before the trailing empty row
    $last = if ($tagRows.Count) { $tagRows[$tagRows.Count - 1] } else { $null }
    if ($last -and -not $last.Name -and -not $last.Value -and -not $last.IsRequired -and ($Name -or $Required)) {
        $tagRows.Insert($tagRows.Count - 1, $row)
    }
    else { $tagRows.Add($row) }
}

function Update-TagRow {
    <# Keeps an empty row at the end (a new row appears while typing, like in the portal). #>
    if ($script:UpdatingTags) { return }
    $script:UpdatingTags = $true
    try {
        $last = if ($tagRows.Count) { $tagRows[$tagRows.Count - 1] } else { $null }
        if (-not $last -or $last.Name -or $last.Value -or $last.IsRequired) { Add-TagRow }
    }
    finally { $script:UpdatingTags = $false }
}

function Get-UiTag {
    $d = [ordered]@{}
    foreach ($r in $tagRows) {
        $n = ([string]$r.Name).Trim()
        if ($n) { $d[$n] = ([string]$r.Value).Trim() }
    }
    return , $d
}

function Test-UiTag {
    <# Azure tag rules + policy requirements. Returns an error message or $null. #>
    $seen = @{}
    foreach ($r in $tagRows) {
        $n = ([string]$r.Name).Trim(); $v = ([string]$r.Value).Trim()
        if (-not $n -and -not $v) { continue }
        if (-not $n) { return "Tag value '$v' has no name." }
        if ($n.Length -gt 512 -or $n -match '[<>%&\\?/]') { return "Tag name '$n': max. 512 characters, none of < > % & \ ? /" }
        if ($v.Length -gt 256) { return "Tag '$n': value max. 256 characters." }
        if ($seen.ContainsKey($n.ToLowerInvariant())) { return "Tag '$n' is listed twice." }
        $seen[$n.ToLowerInvariant()] = $true
        if ($r.IsRequired -and -not $v) { return "Tag '$n' is required by a policy - enter a value." }
    }
    return $null
}

function Update-PolicyInfo {
    <# Info box on the resources page: what the subscription's policies require. #>
    $req = $state.PolicyReq
    if ($state.Mode -eq 'Deploy' -and $state.PolicyError) {
        Set-StatusBox -Border $ui.BrdPolicy -TextBlock $ui.TxtPolicy -Kind Error -Text ("The policies of this subscription could not be read, so tags, regions and naming rules are not checked here: $($state.PolicyError)`nThe pre-flight check on the summary page still validates against all policies.")
        return
    }
    if ($state.Mode -ne 'Deploy' -or -not $req) { $ui.BrdPolicy.Visibility = 'Collapsed'; return }
    $lines = @()
    if ($req.RequiredTags.Count) { $lines += "Required tags: $(@($req.RequiredTags.Keys) -join ', ') (added to the tag list)" }
    if ($req.AllowedLocations.Count) {
        $lines += "Allowed regions: $($req.AllowedLocations -join ', ') (only these are offered)"
        # Show which assignments restrict the regions: resource group and resources share one region, so all apply
        foreach ($src in @($req.LocationSources)) { $lines += "    from $src" }
    }
    foreach ($n in @($req.NamingRules)) {
        if (-not $n) { continue }
        $what = if ($n.Types.Count) { ($n.Types | ForEach-Object { ($_ -split '/')[-1] }) -join ', ' } else { 'all resources' }
        $how  = if ($n.Op -like 'not*') { "must match '$($n.Pattern)'" } else { "must not match '$($n.Pattern)'" }
        $lines += "Naming: $what $how"
    }
    if ($lines.Count) {
        $text = "Policies on this subscription ($($req.AssignmentCount) assignments):`n" + (($lines | ForEach-Object { "- $_" }) -join "`n") +
            "`nAll other Deny rules are checked by Azure itself on the summary page."
        Set-StatusBox -Border $ui.BrdPolicy -TextBlock $ui.TxtPolicy -Kind Warn -Text $text
    }
    else {
        $text = "No tag, region or naming requirements found in the $($req.AssignmentCount) policy assignment(s). Other rules are checked by Azure on the summary page."
        Set-StatusBox -Border $ui.BrdPolicy -TextBlock $ui.TxtPolicy -Kind Neutral -Text $text
    }
}

function Set-PolicyRequirement {
    <# Applies what was read from the policies: required tag rows, allowed region. #>
    param($Req)
    $script:state.PolicyReq = $Req
    if (-not $Req) { return }
    foreach ($name in $Req.RequiredTags.Keys) {
        $existing = $tagRows | Where-Object { ([string]$_.Name).Trim() -eq $name } | Select-Object -First 1
        $fixed = [string]$Req.RequiredTags[$name]
        $note = if ($fixed) { 'Required value' } else { 'Required by policy' }
        if ($existing) {
            $existing.IsRequired = $true; $existing.Note = $note
            if ($fixed) { $existing.Value = $fixed }
        }
        else { Add-TagRow -Name $name -Value $fixed -Note $note -Required $true }
    }
    Update-TagRow
    if ($Req.AllowedLocations.Count -and $Req.AllowedLocations -notcontains (Get-UiRegion)) {
        Select-UiRegion -Name $Req.AllowedLocations[0]
    }
}

function Get-UiRegion {
    $item = $ui.CmbRegion.SelectedItem
    if ($item -is [Windows.Controls.ComboBoxItem]) { return [string]$item.Tag }
    return [string]$item
}

function Select-UiRegion {
    param([string]$Name)
    foreach ($item in $ui.CmbRegion.Items) { if ([string]$item.Tag -eq $Name) { $ui.CmbRegion.SelectedItem = $item; return } }
    $new = New-Object Windows.Controls.ComboBoxItem
    $new.Content = $Name; $new.Tag = $Name
    $null = $ui.CmbRegion.Items.Add($new)
    $ui.CmbRegion.SelectedItem = $new
}

function Set-RegionList {
    <# Regions with Azure Automation; limited to the allowed ones if a policy restricts locations. #>
    param($Regions, $Allowed)
    $current = Get-UiRegion
    $list = @($Regions)
    if (@($Allowed).Count) { $list = @($list | Where-Object { @($Allowed) -contains $_.Name }) }
    if ($list.Count -eq 0) { return }
    $ui.CmbRegion.Items.Clear()
    foreach ($r in $list) {
        $item = New-Object Windows.Controls.ComboBoxItem
        $item.Content = "$($r.DisplayName)  ($($r.Name))"; $item.Tag = $r.Name
        $null = $ui.CmbRegion.Items.Add($item)
    }
    $keep = $list | Where-Object { $_.Name -eq $current } | Select-Object -First 1
    if ($keep) { Select-UiRegion -Name $current } else { $ui.CmbRegion.SelectedIndex = 0 }
}

function Get-SelectedSubscription {
    $item = $ui.CmbSubscription.SelectedItem
    if ($item) { return @{ Id = [string]$item.Tag; Name = [string]$item.Content } }
    return $null
}

function Get-UiSetting {
    <# Settings from the module defaults plus everything entered in the wizard. #>
    $s = Get-AzLicReportDefault
    $s.TenantId                   = $state.TenantId
    $sub = Get-SelectedSubscription
    if ($sub) { $s.SubscriptionId = $sub.Id }
    $reg = Get-UiRegion
    if ($reg) { $s.Location = $reg }
    $s.NameTemplate               = $ui.TxtTemplate.Text.Trim()
    foreach ($k in $NameBoxes.Keys) { $s[$k] = $ui[$NameBoxes[$k]].Text.Trim() }
    $s.Tags                       = Get-UiTag
    $s.DisablePublicNetworkAccess = [bool]$ui.ChkNoPublic.IsChecked
    $s.DisableLocalAuth           = [bool]$ui.ChkNoLocalAuth.IsChecked
    if (Test-ReportOnly) {
        # No alerts: run only on the report days at the report hour
        $s.ScheduleWeekDays      = @(Get-ReportDay)
        $s.ScheduleStartTime     = '{0:00}:00' -f [int]$ui.CmbHour.SelectedIndex
        $s.ScheduleIntervalHours = 1
    }
    else {
        $s.ScheduleWeekDays = @()
        $iv = Get-UiInterval
        if ($iv) { $s.ScheduleIntervalHours = $iv }
        if ($ui.CmbStartTime.SelectedItem) { $s.ScheduleStartTime = [string]$ui.CmbStartTime.SelectedItem }
    }
    if ($ui.CmbTimeZone.SelectedItem) { $s.ReportTimeZone = [string]$ui.CmbTimeZone.SelectedItem.Tag }
    return , $s
}

function Update-Prerequisite {
    $ui.PnlPrereq.Children.Clear()
    $missing = @()
    foreach ($p in (Test-AzSetupPrerequisite)) {
        $t = New-Object Windows.Controls.TextBlock
        $t.Margin = New-Object Windows.Thickness 0, 2, 0, 2
        $t.Text = if ($p.Present) { [char]0x2714 + "  $($p.Name) available" } else { [char]0x2716 + "  $($p.Name) missing" }
        $null = $ui.PnlPrereq.Children.Add($t)
        if (-not $p.Present) { $missing += $p.Name }
    }
    $script:state.MissingMods = $missing
    $ui.BtnModules.Visibility = if ($missing.Count) { 'Visible' } else { 'Collapsed' }
}

#endregion

#region Pages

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
        $step.Opacity = if ($inFlow -or $ThemeName -eq 'HighContrast') { 1 } else { 0.5 }
        # Assign directly: an if-expression would unroll the TextDecorationCollection into a single TextDecoration
        if (-not $inFlow -and $ThemeName -eq 'HighContrast') { $step.TextDecorations = [Windows.TextDecorations]::Strikethrough }
        else { $step.TextDecorations = $null }
        [Windows.Automation.AutomationProperties]::SetName($step, "Step $($i + 1): $($step.Text.Substring(1).Trim())$(if ($active) { ', current' } elseif (-not $inFlow) { ', skipped' })")
    }
    $ui.TxtError.Text = ''
    $ui.BtnBack.IsEnabled = $state.Index -gt 0 -and $page -ne $Pg.Run -and -not $state.Job
    $ui.BtnNext.Visibility = if ($page -eq $Pg.Run) { 'Collapsed' } else { 'Visible' }
    $ui.BtnNext.Content = if ($page -eq $Pg.Summary) {
        switch ($state.Mode) { 'Deploy' { 'Deploy' } 'Remove' { 'Delete' } }
    } elseif ($page -eq $Pg.SignIn -and -not $state.SignedIn) { 'Sign in' } else { 'Next' }

    switch ($page) {
        ($Pg.Licenses) { Update-LicenseCount }
        ($Pg.Report)   { Update-RunTime }
        ($Pg.Resources) {
            $remove = $state.Mode -eq 'Remove'
            $ui.CardTags.Visibility      = if ($remove) { 'Collapsed' } else { 'Visible' }
            $ui.CardHardening.Visibility = if ($remove) { 'Collapsed' } else { 'Visible' }
            $ui.CardRemove.Visibility    = if ($remove) { 'Visible' } else { 'Collapsed' }
            Update-PolicyInfo
            Update-NameRule
        }
        ($Pg.Summary) { Update-Summary }
    }
}

function Test-Page {
    <# Returns an error message for the current page, or $null. #>
    $page = $state.Flow[$state.Index]
    switch ($page) {
        ($Pg.SignIn) {
            if (-not $state.SignedIn) { return 'Sign in first.' }
            if (-not (Get-SelectedSubscription)) { return 'Select a subscription.' }
        }
        ($Pg.Licenses) {
            $sel = @(Get-SelectedSkuRow)
            if ($sel.Count -eq 0) { return 'Tick at least one license to monitor.' }
            foreach ($r in $sel) { if (-not ([string]$r.Name).Trim()) { return "Enter a display name for $($r.Sku)." } }
        }
        ($Pg.Report) {
            if (-not $ui.ChkAlerts.IsChecked -and -not $ui.ChkReport.IsChecked) { return 'Turn on alerts, the report or both.' }
            if ($ui.ChkReport.IsChecked -and @(Get-ReportDay).Count -eq 0) { return 'Select at least one report day.' }
            if (-not $ui.CmbTimeZone.SelectedItem) { return 'Select a time zone.' }
            if (-not (Test-ReportOnly) -and $null -eq (Get-UiInterval)) { return 'Custom interval: enter whole hours from 1 to 24.' }
            if (-not (Test-ReportOnly) -and $ui.ChkReport.IsChecked -and -not (Test-ReportReachable)) { return 'No check runs at or after the report hour. Move the first check or shorten the interval.' }
            if ($ui.PwdHook.Password.Trim() -notmatch '^https://\S+$') { return 'Paste the Teams webhook URL (starts with https://).' }
        }
        ($Pg.Resources) {
            try { $bad = @(Test-AzLicReportName -Settings (Get-UiSetting)) } catch { return $_.Exception.Message }
            if ($bad.Count) { return "Invalid name: $($bad[0])" }
            $pol = @(Get-PolicyNameFinding)
            if ($pol.Count) { return "Naming policy: $($pol[0])" }
            if ($state.Mode -ne 'Remove') {
                $tagErr = Test-UiTag
                if ($tagErr) { return $tagErr }
                $req = $state.PolicyReq
                if ($req -and $req.AllowedLocations.Count -and $req.AllowedLocations -notcontains (Get-UiRegion)) {
                    return "Region not allowed by policy. Allowed: $($req.AllowedLocations -join ', ')"
                }
            }
        }
        ($Pg.Summary) {
            if ($ui.ChkConfirm.Visibility -eq 'Visible' -and -not $ui.ChkConfirm.IsChecked) { return 'Confirm the checkbox first.' }
            if ($state.Mode -eq 'Deploy') {
                if (-not $state.Preflight) { return 'Wait for the pre-flight check.' }
                if ($state.Preflight.Status -eq 'Blocked') { return 'Blocked - see the pre-flight check, then go back and adjust names, region or tags.' }
            }
        }
    }
    return $null
}

function Move-Next {
    $page = $state.Flow[$state.Index]
    if ($page -eq $Pg.SignIn -and -not $state.SignedIn) { Start-SignIn; return }
    $err = Test-Page
    if ($err) { $ui.TxtError.Text = $err; return }
    if ($page -eq $Pg.Start) {
        $script:state.Mode = Get-Mode
        $script:state.Flow = $Flows[$state.Mode]
    }
    if ($page -eq $Pg.Summary) { $script:state.Index++; Show-Page; Start-MainAction; return }
    if ($page -eq $Pg.SignIn -and $state.Mode -eq 'Deploy') {
        # Read the tenant's licenses and the policies of the subscription, then pre-fill the wizard
        $ui.TxtError.Text = 'Reading licenses and policies...'
        Start-Job2 -Script {
            param($Settings)
            $skus = Get-AzLicReportSku
            $regions = @()
            try { $regions = Get-AzLicReportRegion } catch { Write-AzSetupLog -Level Warn "Regions not readable: $($_.Exception.Message)" }
            $req = $null; $polErr = $null
            try { $req = Get-AzPolicyRequirement -Settings $Settings }
            catch {
                $where = (([string]$_.ScriptStackTrace) -split "`n" | Select-Object -First 2) -join ' <- '
                $polErr = "$($_.Exception.Message) [$where]"
                Write-AzSetupLog -Level Warn "Policies not readable: $polErr"
            }
            [PSCustomObject]@{ Skus = $skus; Regions = $regions; PolicyReq = $req; PolicyError = $polErr }
        } -Arguments @{ Settings = (Get-UiSetting) } -OnDone {
            param($result, $err)
            if ($err) { $ui.TxtError.Text = "Could not read the licenses: $err"; return }
            Import-SkuRow -Skus $result.Skus
            $script:state.PolicyError = $result.PolicyError
            $allowed = @()
            if ($result.PolicyReq) { $allowed = @($result.PolicyReq.AllowedLocations) }
            if (@($result.Regions).Count) { Set-RegionList -Regions $result.Regions -Allowed $allowed }
            Set-PolicyRequirement -Req $result.PolicyReq
            if ($ui.ChkAdaptNames.IsChecked -and $result.PolicyReq -and @($result.PolicyReq.NamingRules).Count) { Update-NamesFromTemplate }
            $script:state.Index++
            Show-Page
        }
        return
    }
    $script:state.Index++
    Show-Page
}

#region Licenses and schedule

function Get-SelectedSkuRow { @($skuRows | Where-Object { $_.Monitor }) }

function Update-LicenseCount {
    $sel = Get-SelectedSkuRow
    $ui.TxtLicCount.Text = "$($sel.Count) of $($skuRows.Count) monitored"
}

function Import-SkuRow {
    <# Fills the grid from the tenant's SKUs; keeps choices of an earlier load (back/next). #>
    param($Skus)
    $prev = @{}
    foreach ($r in $skuRows) { $prev[$r.Sku] = $r }
    $skuRows.Clear()
    $items = foreach ($x in @($Skus)) {
        $r = New-Object M365LrAz.SkuRow
        $r.Sku = $x.Sku; $r.Total = $x.Total; $r.Available = $x.Total - $x.Consumed
        if ($prev.ContainsKey($x.Sku)) {
            $r.Monitor = $prev[$x.Sku].Monitor; $r.Name = $prev[$x.Sku].Name; $r.Threshold = $prev[$x.Sku].Threshold
        }
        else {
            $r.Name = $x.Name
            $r.Threshold = Get-SuggestedThreshold -Enabled $x.Total
            $r.Monitor = $x.Total -lt 10000      # paid licenses preselected
        }
        $r
    }
    # Paid before free, then by name
    foreach ($r in @($items | Sort-Object @{ e = { $_.Total -ge 10000 } }, Name)) { if ($r) { $skuRows.Add($r) } }
    foreach ($r in $skuRows) { $r.Add_PropertyChanged({ Update-LicenseCount }) }
    Update-LicenseCount
}

function Get-LicenseSelection {
    $sel = Get-SelectedSkuRow
    [PSCustomObject]@{
        Licenses  = @($sel | ForEach-Object { [PSCustomObject]@{ Key = $_.Sku; Name = $_.Name.Trim(); Threshold = $_.Threshold } })
        SortOrder = @($sel | ForEach-Object { $_.Sku })   # report order = list order
    }
}

function Get-ReportDay {
    @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday') | Where-Object { $ui["Day$_"].IsChecked }
}

function Test-ReportOnly {
    <# Report without alerts: the check interval is irrelevant, Azure runs only at the report times. #>
    (-not $ui.ChkAlerts.IsChecked) -and [bool]$ui.ChkReport.IsChecked
}

function Get-UiInterval {
    <# Check interval in hours, $null if the custom value is invalid. #>
    $item = $ui.CmbInterval.SelectedItem
    if (-not $item) { return $null }
    if ($item.Tag -ne 'custom') { return [int]$item.Tag }
    $h = 0
    if ([int]::TryParse($ui.TxtCustomHours.Text.Trim(), [ref]$h) -and $h -ge 1 -and $h -le 24) { return $h }
    return $null
}

function Get-RunHour {
    <# Hours of the day with a check, from the first check and the interval (first day). #>
    $interval = Get-UiInterval
    if (-not $interval -or -not $ui.CmbStartTime.SelectedItem) { return }
    $t = [TimeSpan]::Parse([string]$ui.CmbStartTime.SelectedItem)
    while ($t.TotalHours -lt 24) { $t; $t = $t.Add([TimeSpan]::FromHours($interval)) }
}

function Test-ReportReachable {
    $hour = [int]$ui.CmbHour.SelectedIndex
    @(Get-RunHour | Where-Object { $_.Hours -ge $hour }).Count -gt 0
}

function Update-RunTime {
    if (-not $ui.CmbStartTime.SelectedItem -or $ui.CmbHour.SelectedIndex -lt 0) { return }   # still initializing
    $reportOnly = Test-ReportOnly
    foreach ($c in 'CmbInterval', 'PnlCustomInterval', 'CmbStartTime') { $ui[$c].IsEnabled = -not $reportOnly }
    if ($reportOnly) {
        $days = @(Get-ReportDay)
        $short = ($days | ForEach-Object { $_.Substring(0, 3) }) -join ', '
        $text = "Shortage alerts are off, so Azure runs only when the report is due: $short at $('{0:00}' -f [int]$ui.CmbHour.SelectedIndex):00."
        $text += "`nAbout $([math]::Ceiling($days.Count * 4.35)) runs per month. Interval and first check are not used."
        Set-StatusBox -Border $ui.BrdRunTimes -TextBlock $ui.TxtRunTimes -Kind Neutral -Text $text
        Clear-Preflight
        return
    }
    $interval = Get-UiInterval
    $ui.PnlCustomInterval.Visibility = if ($ui.CmbInterval.SelectedItem -and $ui.CmbInterval.SelectedItem.Tag -eq 'custom') { 'Visible' } else { 'Collapsed' }
    if (-not $interval) { Set-StatusBox -Border $ui.BrdRunTimes -TextBlock $ui.TxtRunTimes -Kind Error -Text 'Enter whole hours from 1 to 24.'; return }
    $times = @(Get-RunHour)
    $list = ($times | ForEach-Object { '{0:hh\:mm}' -f $_ }) -join ', '
    $text = "Checks run at: $list (every $interval h"
    $text += if (24 % $interval) { '; times shift from day to day because 24 is not a multiple of the interval)' } else { ')' }
    $runsMonth = [math]::Ceiling(744 / $interval)
    $text += "`nAbout $runsMonth runs per month."
    if ($ui.ChkReport.IsChecked) {
        $hour = [int]$ui.CmbHour.SelectedIndex
        $first = $times | Where-Object { $_.Hours -ge $hour } | Select-Object -First 1
        if ($first) {
            $text += "`nThe report is sent with the first check at or after $('{0:00}' -f $hour):00, i.e. at $('{0:hh\:mm}' -f $first)."
            Set-StatusBox -Border $ui.BrdRunTimes -TextBlock $ui.TxtRunTimes -Kind Neutral -Text $text
        }
        else {
            $text += "`nNo check runs at or after the report hour $('{0:00}' -f $hour):00 - the report would never be sent."
            Set-StatusBox -Border $ui.BrdRunTimes -TextBlock $ui.TxtRunTimes -Kind Error -Text $text
        }
    }
    else { Set-StatusBox -Border $ui.BrdRunTimes -TextBlock $ui.TxtRunTimes -Kind Neutral -Text $text }
    Clear-Preflight
}

#endregion

function Start-SignIn {
    Set-SignInStatus -Text 'Signing in... a browser or account picker opens.' -Kind Neutral
    $ui.CmbSubscription.Items.Clear(); $ui.CmbSubscription.IsEnabled = $false
    Start-Job2 -Script {
        param($TenantId, $UseBrowser)
        Connect-AzSetup -TenantId $TenantId -UseBrowser:$UseBrowser
    } -Arguments @{ TenantId = $ui.TxtTenant.Text.Trim(); UseBrowser = [bool]$ui.ChkBrowser.IsChecked } -OnDone {
        param($result, $err)
        if ($err) { Set-SignInStatus "Sign-in failed: $err" Error; Show-Page; return }
        $subs = @($result.Subscriptions)
        if ($subs.Count -eq 0) { Set-SignInStatus "Signed in as $($result.Account), but no enabled subscription found in this tenant." Error; Show-Page; return }
        $script:state.SignedIn = $true
        $script:state.Account  = $result.Account
        $script:state.TenantId = $result.TenantId
        foreach ($sub in $subs) {
            $item = New-Object Windows.Controls.ComboBoxItem
            $item.Content = "$($sub.Name)  ($($sub.Id))"
            $item.Tag = $sub.Id
            $null = $ui.CmbSubscription.Items.Add($item)
        }
        $ui.CmbSubscription.SelectedIndex = 0
        $ui.CmbSubscription.IsEnabled = $true
        Set-SignInStatus "Signed in as $($result.Account) - tenant $($result.TenantId)" Success
        Show-Page
    }
}

#endregion

#region Summary

function New-SummaryCard {
    <# Card with a title and label/value rows. Rows: flat array label, value, label, value, ... #>
    param([string]$Title, [object[]]$Rows, [string]$Note)
    $card = New-Object Windows.Controls.Border
    $card.Style = $window.Resources['Card']
    $sp = New-Object Windows.Controls.StackPanel
    $t = New-Object Windows.Controls.TextBlock
    $t.Text = $Title; $t.Style = $window.Resources['Label']; $t.Margin = New-Object Windows.Thickness 0, 0, 0, 8
    $null = $sp.Children.Add($t)

    $grid = New-Object Windows.Controls.Grid
    $c1 = New-Object Windows.Controls.ColumnDefinition; $c1.Width = New-Object Windows.GridLength 190
    $c2 = New-Object Windows.Controls.ColumnDefinition
    $grid.ColumnDefinitions.Add($c1); $grid.ColumnDefinitions.Add($c2)
    # Rows come flat (label, value, label, value, ...): nested arrays unroll inside @()
    $r = 0
    for ($i = 0; $i + 1 -lt @($Rows).Count; $i += 2) {
        $row = @($Rows[$i], $Rows[$i + 1])
        $grid.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition))
        $l = New-Object Windows.Controls.TextBlock
        $l.Text = [string]$row[0]; $l.Margin = New-Object Windows.Thickness 0, 2, 12, 2
        $l.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Muted')
        $v = New-Object Windows.Controls.TextBlock
        $v.Text = [string]$row[1]; $v.TextWrapping = 'Wrap'; $v.Margin = New-Object Windows.Thickness 0, 2, 0, 2
        [Windows.Controls.Grid]::SetRow($l, $r); [Windows.Controls.Grid]::SetRow($v, $r)
        [Windows.Controls.Grid]::SetColumn($v, 1)
        $null = $grid.Children.Add($l); $null = $grid.Children.Add($v)
        $r++
    }
    $null = $sp.Children.Add($grid)
    if ($Note) {
        $n = New-Object Windows.Controls.TextBlock
        $n.Text = $Note; $n.Style = $window.Resources['Hint']; $n.Margin = New-Object Windows.Thickness 0, 8, 0, 0
        $null = $sp.Children.Add($n)
    }
    $card.Child = $sp
    return , $card
}

function Set-PreflightText {
    param([string]$Text, [string]$Kind)
    if (-not $script:PreflightCard) { return }
    $grid = $script:PreflightCard.Child.Children[1]
    $value = $grid.Children[1]
    $value.Text = $Text
    switch ($Kind) {
        'Success' { $value.Foreground = Get-Brush Success }
        'Error'   { $value.Foreground = Get-Brush Error }
        'Warn'    { $value.Foreground = Get-Brush Warn }
        default   { $value.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'Text') }
    }
}

function Show-PreflightResult {
    $r = $state.Preflight
    switch ($r.Status) {
        'Passed'  { Set-PreflightText -Kind Success -Text ([char]0x2714 + '  Passed: no policy blocks this deployment.') }
        'Blocked' {
            $lines = @($r.Violations | ForEach-Object { "- $($_.Resource): $($_.Policy)" } | Select-Object -Unique)
            Set-PreflightText -Kind Error -Text ("Blocked:`n" + ($lines -join "`n") + "`nGo back and adjust names, region or tags.")
        }
        default   { Set-PreflightText -Kind Warn -Text "Not conclusive, deployment possible: $($r.Message)" }
    }
}

function Start-Preflight {
    param($Settings)
    Start-Job2 -Script {
        param($Settings)
        try { Test-LicenseReportPreflight -Settings $Settings }
        catch {
            # Keep the position for diagnosis
            [PSCustomObject]@{ Status = 'Inconclusive'; Violations = @(); Message = "$($_.Exception.Message) [$($_.InvocationInfo.ScriptName | Split-Path -Leaf):$($_.InvocationInfo.ScriptLineNumber)]" }
        }
    } -Arguments @{ Settings = $Settings } -OnDone {
        param($result, $err)
        if ($err) { $result = [PSCustomObject]@{ Status = 'Inconclusive'; Violations = @(); Message = $err } }
        $script:state.Preflight = $result
        if ($state.Flow[$state.Index] -eq $Pg.Summary) {
            Show-PreflightResult
            $ui.BtnNext.IsEnabled = $result.Status -ne 'Blocked'
        }
    }
}

function Update-Summary {
    $ui.PnlSummary.Children.Clear()
    $s = Get-UiSetting
    $sub = Get-SelectedSubscription
    $target = New-SummaryCard -Title 'Target' -Rows @(
        @('Account', $state.Account)
        @('Tenant', $state.TenantId)
        @('Subscription', $sub.Name)
    )
    $null = $ui.PnlSummary.Children.Add($target)
    $ui.ChkConfirm.Visibility = 'Collapsed'
    $ui.ChkConfirm.IsChecked = $false

    switch ($state.Mode) {
        'Deploy' {
            $ui.TxtSummaryLead.Text = 'These resources are created or updated. Running it again only updates runbook, config and webhook; the alert state is kept.'
            $tags = ($s.Tags.Keys | ForEach-Object { "$_=$($s.Tags[$_])" }) -join ', '
            if (-not $tags) { $tags = 'none' }
            $null = $ui.PnlSummary.Children.Add((New-SummaryCard -Title 'Azure resources' -Rows @(
                @('Region', $s.Location)
                @('Resource group', $s.ResourceGroupName)
                @('Automation account', "$($s.AutomationAccountName) (Basic, system-assigned managed identity)")
                @('Runtime environment', "$($s.RuntimeEnvName) (PowerShell $($s.PowerShellVersion), no extra modules)")
                @('Runbook', $s.RunbookName)
                @('Schedule', "$($s.ScheduleName)")
                @('Variables (encrypted)', "$($s.VarConfigName), $($s.VarStateName), $($s.VarWebhookName)")
                @('Public network access', $(if ($s.DisablePublicNetworkAccess) { 'disabled' } else { 'enabled' }))
                @('Local authentication', $(if ($s.DisableLocalAuth) { 'disabled' } else { 'enabled' }))
                @('Tags', $tags)
            ) -Note 'No Key Vault, Storage, VNet, private endpoint or Log Analytics.'))

            $selLic = Get-LicenseSelection
            $licText = ($selLic.Licenses | ForEach-Object { "$($_.Name) ($(if ($_.Threshold -lt 0) { 'report only' } else { "alert at $($_.Threshold)" }))" }) -join "`n"
            $times = ($(Get-RunHour) | ForEach-Object { '{0:hh\:mm}' -f $_ }) -join ', '
            $tzName = [string]$ui.CmbTimeZone.SelectedItem.Content
            $null = $ui.PnlSummary.Children.Add((New-SummaryCard -Title "Licenses ($($selLic.Licenses.Count))" -Rows @('Monitored', $licText)))
            $null = $ui.PnlSummary.Children.Add((New-SummaryCard -Title 'Alerts and report' -Rows @(
                @('Shortage alerts', $(if ($ui.ChkAlerts.IsChecked) { 'on' } else { 'off' }))
                @('Report', $(if ($ui.ChkReport.IsChecked) { "$((Get-ReportDay) -join ', ') from $('{0:00}' -f $ui.CmbHour.SelectedIndex):00" } else { 'off' }))
                @('Checks', $(if (Test-ReportOnly) { "only when the report is due ($((Get-ReportDay) -join ', ') at $($s.ScheduleStartTime))" } else { "every $($s.ScheduleIntervalHours) h at $times" }))
                @('Time zone', $tzName)
                @('Webhook', 'pasted, stored as encrypted Automation variable')
                @('Test job', $(if ($ui.ChkTestJob.IsChecked) { 'full report to Teams after deployment' } else { 'no' }))
            )))

            $null = $ui.PnlSummary.Children.Add((New-SummaryCard -Title 'Graph permission' -Rows @(
                @('Managed identity', ($s.GraphAppRoles -join ', ') + ' (application)')
            ) -Note 'Granted with your Azure sign-in, no second sign-in. Needs Privileged Role Administrator or Global Administrator.'))

            # Pre-flight: Azure validates the deployment against all assigned policies (nothing is created)
            $script:PreflightCard = New-SummaryCard -Title 'Pre-flight check (Azure Policy)' -Rows @('Result', 'Running... Azure validates the deployment against all assigned policies.') `
                -Note 'Same check as Review + create in the portal. Covers every Deny policy, including custom rules like naming conventions.'
            $null = $ui.PnlSummary.Children.Insert(1, $script:PreflightCard)
            if ($state.Preflight) { Show-PreflightResult } else { Start-Preflight -Settings $s }
        }
        'Remove' {
            $ui.TxtSummaryLead.Text = 'The resource group and everything in it is deleted. This cannot be undone.'
            $null = $ui.PnlSummary.Children.Add((New-SummaryCard -Title 'Will be deleted' -Rows @(
                @('Resource group', $s.ResourceGroupName)
                @('Contains', 'Automation account, runbook, schedule, variables, managed identity and its Graph permission')
                @('Cancel subscription', $(if ($ui.ChkCancelSub.IsChecked) { 'yes, if nothing else is left' } else { 'no' }))
            ) -Note 'After the final invoice: Cost Management + Billing > Payment methods > Detach, then Delete.'))
            $ui.ChkConfirm.Content = "I understand that $($s.ResourceGroupName) is deleted permanently"
            $ui.ChkConfirm.Visibility = 'Visible'
        }
    }
}

#endregion

#region Main action

function Complete-MainAction {
    param([string]$Err)
    $ui.PrgMain.IsIndeterminate = $false
    $ui.PrgMain.Value = 100
    if ($Err) {
        Write-UiLog -Level Error -Message $Err
        $ui.TxtProgressTitle.Text = 'Failed'
        $ui.PrgMain.Foreground = Get-Brush Error
    }
    else {
        $ui.TxtProgressTitle.Text = 'Done'
        $ui.PrgMain.Foreground = Get-Brush Success
    }
    $ui.BtnCancel.Content = 'Close'
    $script:state.Done = $true
    if ($state.Mode -eq 'Deploy' -and -not $Err) {
        $ui.BtnTestJob.Visibility = 'Visible'
        $ui.BtnDryRun.Visibility  = 'Visible'
    }
    if ($state.Mode -eq 'Deploy') { $ui.BtnPortal.Visibility = 'Visible' }
}

function New-UiReportConfig {
    $sel = Get-LicenseSelection
    New-ReportCloudConfig -Licenses $sel.Licenses -SortOrder $sel.SortOrder -ReportEnabled ([bool]$ui.ChkReport.IsChecked) `
        -ReportDays @(Get-ReportDay) -ReportHour ([int]$ui.CmbHour.SelectedIndex) -AlertEnabled ([bool]$ui.ChkAlerts.IsChecked) `
        -TimeZone ([string]$ui.CmbTimeZone.SelectedItem.Tag)
}

function Start-MainAction {
    $s = Get-UiSetting
    $script:state.Settings = $s
    $ui.TxtLog.Clear()
    $ui.TxtProgressTitle.Text = switch ($state.Mode) {
        'Deploy' { 'Deploying...' } 'Remove' { 'Deleting...' }
    }
    $onDone = { param($result, $err) Complete-MainAction -Err $err }

    switch ($state.Mode) {
        'Deploy' {
            Start-Job2 -Script {
                param($Settings, $RunbookFile, $ConfigJson, $Webhook, $RunTest)
                $json = $ConfigJson
                $r = Install-LicenseReportAzure -Settings $Settings -RunbookFile $RunbookFile -ReportConfigJson $json -WebhookUrl $Webhook
                if ($RunTest) {
                    # A fresh Graph permission needs a few minutes until the managed identity's token carries it
                    Write-AzSetupLog 'Waiting 120 s for Graph role propagation...'
                    Start-Sleep -Seconds 120
                    for ($try = 1; $try -le 3; $try++) {
                        $job = Start-LicenseReportAzureJob -Settings $Settings -ForceReport
                        if ($job.Status -eq 'Completed') { break }
                        if ($try -lt 3) { Write-AzSetupLog "Retrying in 90 s ($try/3)..."; Start-Sleep -Seconds 90 }
                    }
                }
                $r
            } -Arguments @{
                Settings    = $s
                RunbookFile = $RunbookFile
                ConfigJson  = (New-UiReportConfig)
                Webhook     = $ui.PwdHook.SecurePassword.Copy()
                RunTest     = [bool]$ui.ChkTestJob.IsChecked
            } -OnDone $onDone
        }
        'Remove' {
            Start-Job2 -Script {
                param($Settings, $Cancel)
                $left = Remove-LicenseReportAzure -Settings $Settings
                if ($Cancel) {
                    if (@($left).Count) { Write-AzSetupLog -Level Warn 'Resources left in the subscription: NOT cancelled.' }
                    else { Stop-AzSetupSubscription -SubscriptionId $Settings.SubscriptionId }
                }
                'ok'
            } -Arguments @{ Settings = $s; Cancel = [bool]$ui.ChkCancelSub.IsChecked } -OnDone $onDone
        }
    }
}

function Start-RunbookJob {
    param([switch]$DryRun)
    $ui.TxtProgressTitle.Text = 'Running job...'
    $ui.PrgMain.Foreground = Get-Brush Accent
    Start-Job2 -Script {
        param($Settings, $DryRun)
        Start-LicenseReportAzureJob -Settings $Settings -ForceReport -DryRun:$DryRun
    } -Arguments @{ Settings = $state.Settings; DryRun = [bool]$DryRun } -OnDone {
        param($result, $err)
        $ui.PrgMain.Value = 100
        if ($err) { Write-UiLog -Level Error -Message $err; $ui.TxtProgressTitle.Text = 'Job failed' }
        else { $ui.TxtProgressTitle.Text = "Job $($result.Status)" }
    }
}

#endregion

#region Events

$ui.BtnNext.Add_Click({ Move-Next })
$ui.BtnBack.Add_Click({
    if ($state.Index -gt 0) { $script:state.Index--; Show-Page }
})
$ui.BtnCancel.Add_Click({ $window.Close() })
$window.Add_Closing({
    param($s, $e)
    if ($script:state.Job) {
        $r = [Windows.MessageBox]::Show('A step is still running. Close anyway?', 'M365 License Report', 'YesNo', 'Warning')
        if ($r -ne 'Yes') { $e.Cancel = $true }
    }
})

$ui.BtnSignIn.Add_Click({ Start-SignIn })
$ui.TxtTenant.Add_TextChanged({
    if ($script:state.SignedIn) {
        $script:state.SignedIn = $false
        $ui.CmbSubscription.Items.Clear(); $ui.CmbSubscription.IsEnabled = $false
        Set-SignInStatus 'Tenant changed - sign in again.' Neutral
        Show-Page
    }
})

$ui.BtnModules.Add_Click({
    $mods = @($script:state.MissingMods)
    if (-not $mods.Count) { return }
    $ui.BtnModules.Content = 'Installing...'
    Start-Job2 -Script { param($Name) Install-AzSetupModule -Name $Name; 'ok' } -Arguments @{ Name = $mods } -OnDone {
        param($result, $err)
        $ui.BtnModules.Content = 'Install missing modules'
        if ($err) { $ui.TxtError.Text = "Module install failed: $err" }
        Update-Prerequisite
    }
})

foreach ($tb in @($NameBoxes.Values)) {
    $ui[$tb].Add_TextChanged({ if (-not $script:SuppressNameEvents -and $state.Flow[$state.Index] -eq $Pg.Resources) { Update-NameRule } })
}
$ui.TxtTemplate.Add_TextChanged({ Update-NamesFromTemplate })
$ui.ChkAdaptNames.Add_Click({ Update-NamesFromTemplate })
$ui.CmbRegion.Add_SelectionChanged({ Update-NamesFromTemplate })

# Schedule page: live preview of the check times
$ui.CmbInterval.Add_SelectionChanged({ Update-RunTime })
$ui.CmbStartTime.Add_SelectionChanged({ Update-RunTime })
$ui.TxtCustomHours.Add_TextChanged({ Update-RunTime })
$ui.CmbHour.Add_SelectionChanged({ Update-RunTime })
$ui.ChkReport.Add_Click({ $ui.PnlReport.IsEnabled = [bool]$ui.ChkReport.IsChecked; Update-RunTime })
$ui.ChkAlerts.Add_Click({ Update-RunTime })
foreach ($d in 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday') { $ui["Day$d"].Add_Click({ Update-RunTime }) }
$ui.CmbTimeZone.Add_SelectionChanged({ Clear-Preflight })

# License grid: buttons, drag and drop, keyboard (same as the scheduled-task wizard)
$ui.BtnUp.Add_Click({
    $item = $ui.GridSkus.SelectedItem
    if ($item) { Move-SkuRow -Item $item -To ($skuRows.IndexOf($item) - 1) }
})
$ui.BtnDown.Add_Click({
    $item = $ui.GridSkus.SelectedItem
    if ($item) { Move-SkuRow -Item $item -To ($skuRows.IndexOf($item) + 1) }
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
    $from = $skuRows.IndexOf($Item)
    if ($from -lt 0 -or $To -lt 0 -or $To -ge $skuRows.Count -or $from -eq $To) { return }
    $skuRows.Move($from, $To)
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
    $item = $e.Data.GetData([M365LrAz.SkuRow])
    $row  = Find-Ancestor -Element $e.OriginalSource -Type ([Windows.Controls.DataGridRow])
    if ($item -and $row -and $row.Item -ne $item) {
        Set-DropIndicator -Row $row -Below ($skuRows.IndexOf($row.Item) -gt $skuRows.IndexOf($item))
    }
    else { Set-DropIndicator -Row $null }
    $e.Handled = $true
})
$ui.GridSkus.Add_PreviewDragLeave({ Set-DropIndicator -Row $null })
$ui.GridSkus.Add_PreviewDrop({
    param($s, $e)
    $item = $e.Data.GetData([M365LrAz.SkuRow])
    $row  = Find-Ancestor -Element $e.OriginalSource -Type ([Windows.Controls.DataGridRow])
    Set-DropIndicator -Row $null
    if (-not $item) { return }
    $e.Handled = $true   # keep in-cell TextBoxes from treating it as a text drop
    $to = if ($row) { $skuRows.IndexOf($row.Item) } else { $skuRows.Count - 1 }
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
    if ($item) { Move-SkuRow -Item $item -To ($skuRows.IndexOf($item) + $delta) }
    $e.Handled = $true
})

$ui.BtnAll.Add_Click({ foreach ($r in $skuRows) { $r.Monitor = $true } })
$ui.BtnNone.Add_Click({ foreach ($r in $skuRows) { $r.Monitor = $false } })
$ui.BtnPaid.Add_Click({ foreach ($r in $skuRows) { $r.Monitor = $r.Total -lt 10000 } })
$ui.BtnSuggest.Add_Click({
    foreach ($r in $skuRows) { $r.Threshold = Get-SuggestedThreshold -Enabled $r.Total }
})


# Tag grid: remove button
$ui.GridTags.AddHandler([Windows.Controls.Button]::ClickEvent, [Windows.RoutedEventHandler]{
    param($src, $e)
    $btn = $e.OriginalSource
    if ($btn -is [Windows.Controls.Button] -and $btn.Tag -eq 'del' -and $btn.DataContext -is [M365LrAz.TagRow]) {
        $row = $btn.DataContext
        if (-not $row.IsRequired) { $null = $tagRows.Remove($row); Update-TagRow; Clear-Preflight }
    }
})
$ui.ChkNoPublic.Add_Click({ Clear-Preflight })
$ui.ChkNoLocalAuth.Add_Click({ Clear-Preflight })

$ui.BtnTestJob.Add_Click({ Start-RunbookJob })
$ui.BtnDryRun.Add_Click({ Start-RunbookJob -DryRun })
$ui.BtnPortal.Add_Click({ if ($state.Settings) { Start-Process (Get-LicenseReportPortalUrl -Settings $state.Settings) } })
$ui.BtnCopyLog.Add_Click({ [Windows.Clipboard]::SetText($ui.TxtLog.Text) })

foreach ($l in 'LnkDocs', 'LnkSite') {
    $ui[$l].Add_RequestNavigate({ param($s, $e) Start-Process $e.Uri.AbsoluteUri; $e.Handled = $true })
}

#endregion

#region Init and run

$d = Get-AzLicReportDefault
$ui.TxtTenant.Text = $TenantId
foreach ($r in $Regions) {
    $item = New-Object Windows.Controls.ComboBoxItem
    $item.Content = $r; $item.Tag = $r
    $null = $ui.CmbRegion.Items.Add($item)
}
Select-UiRegion -Name $d.Location   # default by the computer's country, e.g. eastus in the US
$script:SuppressNameEvents = $false
$ui.TxtTemplate.Text = $d.NameTemplate   # fills all single names
foreach ($k in $d.Tags.Keys) { Add-TagRow -Name $k -Value $d.Tags[$k] }
Update-TagRow
# Check interval: labelled options plus custom
foreach ($opt in @(@(1, 'Every hour'), @(2, 'Every 2 hours'), @(3, 'Every 3 hours'), @(4, 'Every 4 hours'), @(6, 'Every 6 hours'),
                   @(12, 'Every 12 hours'), @(24, 'Once a day (every 24 hours)'), @('custom', 'Custom interval...'))) {
    $item = New-Object Windows.Controls.ComboBoxItem
    $item.Tag = $opt[0]; $item.Content = $opt[1]
    $null = $ui.CmbInterval.Items.Add($item)
}
$ui.CmbInterval.SelectedIndex = 0
$ui.TxtCustomHours.Text = '8'
for ($h = 0; $h -lt 24; $h++) { foreach ($m in '00', '30') { $null = $ui.CmbStartTime.Items.Add(('{0:00}:{1}' -f $h, $m)) } }
$ui.CmbStartTime.SelectedItem = '00:00'
0..23 | ForEach-Object { $null = $ui.CmbHour.Items.Add(('{0:00}:00' -f $_)) }
$ui.CmbHour.SelectedIndex = 8
# Time zones of this machine, default: local time zone
foreach ($tz in [TimeZoneInfo]::GetSystemTimeZones()) {
    $item = New-Object Windows.Controls.ComboBoxItem
    $item.Content = $tz.DisplayName; $item.Tag = $tz.Id
    $null = $ui.CmbTimeZone.Items.Add($item)
    if ($tz.Id -eq [TimeZoneInfo]::Local.Id) { $ui.CmbTimeZone.SelectedItem = $item }
}

$window.Add_Loaded({ Update-Prerequisite })
try {
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ui.BrdSignInStatus, [Windows.Automation.AutomationLiveSetting]::Polite)
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ui.TxtError, [Windows.Automation.AutomationLiveSetting]::Assertive)
}
catch { Write-Verbose 'Live regions need .NET Framework 4.7.1 or later.' }
# Dark title bar on Windows 10 20H1+ / 11 (attribute 20, older builds 19)
$window.Add_SourceInitialized({
    $hwnd = (New-Object Windows.Interop.WindowInteropHelper($window)).Handle
    $on = 1
    if ([M365LrAz.Dwm]::DwmSetWindowAttribute($hwnd, 20, [ref]$on, 4) -ne 0) { $null = [M365LrAz.Dwm]::DwmSetWindowAttribute($hwnd, 19, [ref]$on, 4) }
})

function Set-Theme {
    <# Switches all colors at runtime by replacing the brush resources. #>
    param([ValidateSet('Default', 'HighContrast')][string]$Name)
    $script:ThemeName = $Name
    $script:T = Get-ThemeToken -Name $Name
    foreach ($k in @($script:T.Keys)) {
        $window.Resources.Remove($k)
        $brush = New-ThemeBrush -Hex $script:T[$k]
        $window.Resources.Add($k, $brush.psobject.BaseObject)
    }
    Show-Page
    if ($script:state.Status) { Set-SignInStatus -Text $script:state.Status.Text -Kind $script:state.Status.Kind }
}
$ui.ChkContrast.IsChecked = $ThemeName -eq 'HighContrast'
$ui.ChkContrast.Add_Click({
    try { Set-Theme -Name $(if ($ui.ChkContrast.IsChecked) { 'HighContrast' } else { 'Default' }) }
    catch { [Windows.MessageBox]::Show("Could not switch the color scheme: $($_.Exception.Message)", 'M365 License Report', 'OK', 'Warning') | Out-Null }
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
    $null = $cleanup.AddScript({ Disconnect-AzAccount -Scope Process -ErrorAction SilentlyContinue | Out-Null }).Invoke()
    $cleanup.Dispose()
}
catch { Write-Verbose $_.Exception.Message }
$runspace.Close()

#endregion
