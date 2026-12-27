<#
.SYNOPSIS
    How-To Guide Maker - Make big-print, step-by-step how-to guides with pictures, ready to print or save as Word.

.DESCRIPTION
    PowerShell/WPF tool for making big-print, step-by-step how-to guides with pictures, to print or save as Word.

    A guide has a title, a line under it (such as who it's for), a few words to start with, and any
    number of "how to" parts, each a heading and its steps. A step is a numbered step, plain text, a
    note in a box or a small table, with a picture if you like (from a file, or pasted from a
    screenshot). Little pictures, such as a remote control's buttons, can sit in the middle of a line:
    type [Play] and the Play picture is shown there. The guide is shown as it will print while you
    type, in big, clear print, and can be printed, saved as a Word document, a PDF or a web page.
    Old guides typed in Word can be read in.

    Project layout (house style):
        <project>\Source\               the git repo (this script is in Source\src\)
        <project>\Source\assets\        icon (.ico) and logo (.png)
        <project>\Builds\               "How-To Guide Maker v<version>\" release folders, their zips and
                                        "How-To Guide Maker.lnk", made by Build.cmd (no exe)
    Settings and guides: %APPDATA%\How-To Guide Maker

.NOTES
    Author:    Jason Rhodes
    Copyright: (c) 2026 Jason Rhodes - MIT licence (see LICENSE)
    Version:   see $script:AppVersion below and CHANGELOG.md
    Runs in Windows PowerShell 5.1 on an STA thread (WPF needs it).
#>

#Requires -Version 5.1

$ErrorActionPreference = 'Stop'

# The version lives here and in CHANGELOG.md; Build.cmd stops if they disagree.
# Two-digit minor: 1.00, 1.01 ... 1.10. The release folder is "How-To Guide Maker v<version>".
$script:AppName     = 'How-To Guide Maker'
$script:AppVersion  = '1.03'
$script:Description = 'PowerShell/WPF tool for making big-print, step-by-step how-to guides with pictures, to print or save as Word'
$script:Copyright   = 'Copyright (c) 2026 Jason Rhodes'
$script:RepoUrl     = 'https://github.com/jason4bury/How-To-Guide-Maker'
$script:IsPrivate   = $false   # private tools keep their data in <project>\Data, inside the vault
$script:AppId       = 'jason4bury.How-To-Guide-Maker'   # taskbar ID; the shortcut made by New-HowToGuideMakerShortcut.ps1 uses the same one

# ---------------------------------------------------------------------------
#  Where is everything? No exe: this script runs from Source\src\ (while
#  developing) or from a release folder, Builds\How-To Guide Maker v<version>\ (or
#  wherever the release zip was unpacked), with assets\ beside it.
# ---------------------------------------------------------------------------
# WPF needs an STA thread. Started any other way, restart in Windows PowerShell with -STA.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process -FilePath $ps -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$PSCommandPath`"")
    return
}

# One taskbar button with the tool's own icon (not PowerShell's), and pinning it pins the tool.
try {
    Add-Type -Namespace 'HomeTool' -Name 'Shell' -MemberDefinition '[DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);'
    [void][HomeTool.Shell]::SetCurrentProcessExplicitAppUserModelID($script:AppId)
} catch { Write-Verbose "No taskbar ID: $($_.Exception.Message)" }

$script:ProgramDir = Split-Path -Parent $PSCommandPath
$script:AssetsDir  = @((Join-Path $script:ProgramDir 'assets'), (Join-Path (Split-Path -Parent $script:ProgramDir) 'assets')) |
    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $script:AssetsDir) { $script:AssetsDir = Join-Path $script:ProgramDir 'assets' }

function Get-DataDir {
    <# Public tools: %APPDATA%\<App Name>. Never inside Source\ (keeps personal data out of git) or a
       release folder (each version has its own, so data kept there would be left behind by the next
       version). HTG_DATA_DIR overrides it (for tests). #>
    if ($env:HTG_DATA_DIR) { return $env:HTG_DATA_DIR }
    if (-not $script:IsPrivate) { return (Join-Path $env:APPDATA $script:AppName) }
    $up = Split-Path -Parent $script:ProgramDir
    if (@('Source', 'Builds') -contains (Split-Path -Leaf $up)) { return (Join-Path (Split-Path -Parent $up) 'Data') }
    return (Join-Path $script:ProgramDir 'Data')
}
$script:DataDir      = Get-DataDir
$script:SettingsPath = Join-Path $script:DataDir 'settings.json'
$script:GuidesDir    = Join-Path $script:DataDir 'Guides'
$script:BackupsDir   = Join-Path $script:DataDir 'Backups'
$script:LogPath      = Join-Path $script:DataDir "$($script:AppName).log"
foreach ($d in $script:DataDir, $script:GuidesDir) { if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Printing, ReachFramework, System.Drawing, System.Windows.Forms, Microsoft.VisualBasic, System.IO.Compression, System.IO.Compression.FileSystem

# ---------------------------------------------------------------------------
#  Small helpers
# ---------------------------------------------------------------------------
function Write-AppLog {
    param([string]$Message)
    try { Add-Content -LiteralPath $script:LogPath -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Message) -Encoding UTF8 }
    catch { Write-Verbose "Couldn't write the log: $($_.Exception.Message)" }
}

function Get-AssetImage {
    <# A frozen image for a WPF Image or window Icon, or $null if the asset is missing. #>
    param([string]$Name)
    $path = Join-Path $script:AssetsDir $Name
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    if ($Name -like '*.ico') { return [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($path))), 'None', 'OnLoad') }   # every size of the .ico, so the taskbar and title bar get a sharp, full-size icon
    $img = New-Object Windows.Media.Imaging.BitmapImage
    $img.BeginInit()
    $img.StreamSource = New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($path))
    $img.CacheOption = 'OnLoad'
    $img.EndInit(); $img.Freeze()
    return $img
}

function Get-AppSetting {
    <# Settings from settings.json in the data folder, with the defaults for anything unset. #>
    $s = [ordered]@{
        Look          = 'Light'    # Light, Dark or System
        Guide         = ''         # the guide last open (its Id)
        Window        = ''         # where the window was last: left,top,width,height,maximised
    }
    if (Test-Path -LiteralPath $script:SettingsPath) {
        try {
            $j = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $j.PSObject.Properties) { if ($s.Contains($p.Name)) { $s[$p.Name] = [string]$p.Value } }
        } catch { Write-AppLog "settings.json couldn't be read: $($_.Exception.Message)" }
    }
    return $s
}

function Save-AppSetting {
    try { ConvertTo-Json -InputObject ([pscustomobject]$script:Settings) -Depth 3 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8 }
    catch { Write-AppLog "settings.json couldn't be saved: $($_.Exception.Message)" }
}


# ---------------------------------------------------------------------------
#  Look: Light, Dark or System (follow Windows), used from the next start.
#  The colour is fixed: it's chosen when the app is built, not in Settings.
#  The light and dark shades are worked out from it. (HTG_PREVIEW_ACCENT is only for making colour previews.)
# ---------------------------------------------------------------------------
$script:Settings = Get-AppSetting
function Test-DarkLook {
    switch ($script:Settings.Look) {
        'Dark' { return $true }
        'System' {
            try { return ([int](Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name AppsUseLightTheme -ErrorAction Stop).AppsUseLightTheme -eq 0) }
            catch { return $false }  # no Windows look setting saved: use the light look
        }
        default { return $false }
    }
}
$script:Dark = Test-DarkLook
$script:AccentColour = '#2F5D7C'   # storm blue
if ($env:HTG_PREVIEW_ACCENT -match '^#[0-9A-Fa-f]{6}$') { $script:AccentColour = $env:HTG_PREVIEW_ACCENT }
function Get-Mix([string]$A, [string]$B, [double]$Part) {
    <# Colour A mixed with colour B: Part 0 is all B, 1 is all A. #>
    $ca = [Windows.Media.ColorConverter]::ConvertFromString($A); $cb = [Windows.Media.ColorConverter]::ConvertFromString($B)
    $m = { param($x, $y) [byte][Math]::Round($x * $Part + $y * (1 - $Part)) }
    return '#{0:X2}{1:X2}{2:X2}' -f (& $m $ca.R $cb.R), (& $m $ca.G $cb.G), (& $m $ca.B $cb.B)
}
$tint = if ($script:Dark) {
    @{ Fill = $script:AccentColour; Accent = (Get-Mix $script:AccentColour '#FFFFFF' 0.55); Select = (Get-Mix $script:AccentColour '#121418' 0.45); Hover = (Get-Mix $script:AccentColour '#121418' 0.22); Band = (Get-Mix $script:AccentColour '#121418' 0.16) }
} else {
    @{ Fill = $script:AccentColour; Accent = $script:AccentColour; Select = (Get-Mix $script:AccentColour '#FFFFFF' 0.16); Hover = (Get-Mix $script:AccentColour '#FFFFFF' 0.07); Band = (Get-Mix $script:AccentColour '#FFFFFF' 0.12) }
}
$script:Palette = if ($script:Dark) {
    @{ Page = '#121418'; Card = '#1A1D23'; Line = '#2C313A'; ScrollThumb = '#2C313A'; Ink = '#E6E9EF'; Soft = '#9AA2B1'; AccentInk = '#FFFFFF'
       Field = '#101216'; Good = '#4CC38A'; Warn = '#E8A93E'; Bad = '#F07178'; Gold = '#F2B33D' }
} else {
    @{ Page = '#F4F5F8'; Card = '#FFFFFF'; Line = '#D9DCE4'; ScrollThumb = '#858B97'; Ink = '#1B1F27'; Soft = '#5A6170'; AccentInk = '#FFFFFF'
       Field = '#FFFFFF'; Good = '#1E8A57'; Warn = '#9A5B00'; Bad = '#B3261E'; Gold = '#B7791F' }
}
foreach ($k in $tint.Keys) { $script:Palette[$k] = $tint[$k] }
$script:BrushConv = New-Object Windows.Media.BrushConverter
function Get-Brush([string]$Key) { return $script:BrushConv.ConvertFromString($script:Palette[$Key]) }

function Set-TitleBar([Windows.Window]$Window) {
    <# A dark title bar in the dark look (Windows 10 20H1 and later; older Windows ignores it). #>
    if (-not $script:Dark) { return }
    try {
        if (-not ('HtgDwm' -as [type])) { Add-Type -Namespace '' -Name 'HtgDwm' -MemberDefinition '[DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(System.IntPtr h, int a, ref int v, int s);' }
        $h = (New-Object Windows.Interop.WindowInteropHelper $Window).EnsureHandle()
        $on = 1; [void][HtgDwm]::DwmSetWindowAttribute($h, 20, [ref]$on, 4)
    } catch { Write-Verbose 'no dark title bar' }
}

function Expand-Xaml([string]$Xaml) {
    <# Puts the look's colours into a window's XAML ({Page}, {Ink} ...) and the shared styles in place of STYLES. #>
    $Xaml = $Xaml.Replace('STYLES', $script:Styles)
    foreach ($k in $script:Palette.Keys) { $Xaml = $Xaml.Replace("{$k}", $script:Palette[$k]) }
    return $Xaml
}

function New-XamlWindow {
    param([Parameter(Mandatory)][string]$Xaml, [Windows.Window]$Owner)
    $w = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader ([xml](Expand-Xaml $Xaml))))
    if ($Owner) { $w.Owner = $Owner; $w.Icon = $Owner.Icon }
    elseif ($script:AppIcon) { $w.Icon = $script:AppIcon }
    $w.Add_SourceInitialized({ Set-TitleBar $this })
    return $w
}
$script:AppIcon = Get-AssetImage 'How-To-Guide-Maker.ico'

# The little x inside a type-in box empties it (any TextBox using the ClearBox style).
[Windows.EventManager]::RegisterClassHandler([Windows.Controls.TextBox], [Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
        param($s, $e)
        if ($e.OriginalSource -is [Windows.Controls.Button] -and $e.OriginalSource.Name -eq 'ClearX') { $s.Clear(); [void]$s.Focus(); $e.Handled = $true }
    })

# Shared styles: rounded buttons (normal and accent), slim scroll bars, text boxes (ClearBox has
# its own clear button), tick boxes, round choice buttons, drop-down lists, list rows, menus and the calendar.
$script:Styles = @'
    <Style TargetType="Button">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="Padding" Value="14,6"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Background" Value="{Select}"/><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Accent" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="{Fill}"/><Setter Property="Foreground" Value="{AccentInk}"/><Setter Property="BorderBrush" Value="{Fill}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderThickness="0" CornerRadius="6" Padding="{TemplateBinding Padding}" RenderTransformOrigin="0.5,0.5">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.88"/></Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="B" Property="Opacity" Value="0.7"/>
            <Setter TargetName="B" Property="RenderTransform"><Setter.Value><ScaleTransform ScaleX="0.96" ScaleY="0.96"/></Setter.Value></Setter>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Small" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="9,4"/><Setter Property="Margin" Value="0,0,6,0"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="Icon" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Padding" Value="8,5"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="FontFamily" Value="Segoe MDL2 Assets"/><Setter Property="FontSize" Value="13"/>
    </Style>
    <Style x:Key="BuThumb" TargetType="Thumb">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb">
        <Border x:Name="T" CornerRadius="4" Background="{ScrollThumb}"/>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="T" Property="Background" Value="{Soft}"/></Trigger>
          <Trigger Property="IsDragging" Value="True"><Setter TargetName="T" Property="Background" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="BuPage" TargetType="RepeatButton">
      <Setter Property="Focusable" Value="False"/><Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Background" Value="Transparent"/>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Vertical">
          <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" IsDirectionReversed="True" Width="6" HorizontalAlignment="Center" Margin="0,3">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Width" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Height" Value="12"/><Setter Property="MinHeight" Value="12"/>
          <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" Height="6" VerticalAlignment="Center" Margin="3,0">
                <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                <Track.Thumb><Thumb Style="{StaticResource BuThumb}"/></Track.Thumb>
                <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource BuPage}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
              </Track>
            </Grid>
            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PART_Track" Property="Height" Value="9"/></Trigger></ControlTemplate.Triggers>
          </ControlTemplate></Setter.Value></Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="{Field}"/><Setter Property="Foreground" Value="{Ink}"/><Setter Property="BorderBrush" Value="{Line}"/>
      <Setter Property="CaretBrush" Value="{Ink}"/><Setter Property="Padding" Value="8,0"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
          <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Border x:Name="Box" Width="18" Height="18" CornerRadius="4" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" VerticalAlignment="Center">
            <TextBlock x:Name="Tick" Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="11" Foreground="{AccentInk}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Box" Property="Background" Value="{Fill}"/><Setter TargetName="Box" Property="BorderBrush" Value="{Fill}"/>
            <Setter TargetName="Tick" Property="Visibility" Value="Visible"/>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="ComboToggle" TargetType="ToggleButton">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
        <Border x:Name="B" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6">
          <TextBlock Text="&#xE70D;" FontFamily="Segoe MDL2 Assets" FontSize="10" Foreground="{Soft}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Height" Value="32"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,4,0,0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
        <Grid>
          <ToggleButton Style="{StaticResource ComboToggle}" Focusable="False" ClickMode="Press"
                        IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
          <ContentPresenter Content="{TemplateBinding SelectionBoxItem}" Margin="10,0,32,0" VerticalAlignment="Center" IsHitTestVisible="False"/>
          <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
            <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4" Margin="0,4,0,0"
                    MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
              <ScrollViewer MaxHeight="360" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
            </Border>
          </Popup>
        </Grid>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="4"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="Foreground" Value="{Ink}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="10,7" CornerRadius="6" Margin="0,0,0,2"><ContentPresenter/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{Select}"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ContextMenu">
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
        <Border Background="{Card}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4"><StackPanel IsItemsHost="True"/></Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="MenuItem">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
        <Border x:Name="B" Background="Transparent" Padding="12,7" CornerRadius="4"><ContentPresenter ContentSource="Header"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{Hover}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Head" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style x:Key="Label" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{Soft}"/><Setter Property="Margin" Value="0,10,0,4"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{Card}"/><Setter Property="BorderBrush" Value="{Line}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="8"/>
    </Style>
    <Style x:Key="ClearBox" TargetType="TextBox" BasedOn="{StaticResource {x:Type TextBox}}">
      <Setter Property="Height" Value="32"/><Setter Property="Padding" Value="8,0,30,0"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="6">
          <Grid>
            <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
            <Button x:Name="ClearX" Content="&#xE711;" FontFamily="Segoe MDL2 Assets" FontSize="10" Foreground="{Soft}" HorizontalAlignment="Right" VerticalAlignment="Top"
                    Margin="0,4,4,0" Width="22" Height="22" Padding="0" Cursor="Hand" ToolTip="Clear" Focusable="False">
              <Button.Template><ControlTemplate TargetType="Button">
                <Border x:Name="C" Background="Transparent" CornerRadius="4"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="C" Property="Background" Value="{Hover}"/></Trigger></ControlTemplate.Triggers>
              </ControlTemplate></Button.Template>
            </Button>
          </Grid>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="Text" Value=""><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
          <Trigger Property="IsReadOnly" Value="True"><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.5"/><Setter TargetName="ClearX" Property="Visibility" Value="Collapsed"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{Ink}"/><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Border x:Name="Ring" Width="18" Height="18" CornerRadius="9" Background="{Field}" BorderBrush="{Line}" BorderThickness="1" VerticalAlignment="Center">
            <Ellipse x:Name="Dot" Width="8" Height="8" Fill="{AccentInk}" Visibility="Collapsed"/>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ring" Property="BorderBrush" Value="{Accent}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Ring" Property="Background" Value="{Fill}"/><Setter TargetName="Ring" Property="BorderBrush" Value="{Fill}"/>
            <Setter TargetName="Dot" Property="Visibility" Value="Visible"/>
          </Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Section" TargetType="TextBlock">
      <Setter Property="FontSize" Value="13"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="{Accent}"/><Setter Property="Margin" Value="0,18,0,6"/>
    </Style>
    <Style x:Key="MiniList" TargetType="ListBox">
      <Setter Property="BorderThickness" Value="1"/><Setter Property="BorderBrush" Value="{Line}"/><Setter Property="Background" Value="{Field}"/><Setter Property="Padding" Value="3"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBox">
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="6" Padding="{TemplateBinding Padding}">
          <ScrollViewer Focusable="False" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
        </Border>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
'@
#region MESSAGES
# ---------------------------------------------------------------------------
#  Messages and questions in the app's own look (not Windows' grey MessageBox)
# ---------------------------------------------------------------------------
$script:MessageXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="Height" Width="500" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,18,22,16">
    <TextBlock x:Name="MsgText" TextWrapping="Wrap" LineHeight="21"/>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">
      <Button x:Name="MsgYes" Style="{StaticResource Accent}" MinWidth="84" IsDefault="True"/>
      <Button x:Name="MsgNo" MinWidth="84" Margin="0" IsCancel="True"/>
    </StackPanel>
  </StackPanel>
</Window>
'@

function Show-AppMessage {
    <# A message, or a question (with -NoText: $true for the first button). #>
    param([Parameter(Mandatory)][string]$Text, [string]$Title = $script:AppName, [string]$YesText = 'OK', [string]$NoText,
          [Windows.Window]$Owner = $script:Window)
    $w = New-XamlWindow $script:MessageXaml $Owner
    if (-not $Owner) { $w.WindowStartupLocation = 'CenterScreen' }
    $w.Title = $Title
    $w.FindName('MsgText').Text = $Text
    $yes = $w.FindName('MsgYes'); $no = $w.FindName('MsgNo')
    $yes.Content = $YesText
    if ($NoText) { $no.Content = $NoText } else { $no.Visibility = 'Collapsed'; $yes.Margin = '0'; $yes.IsCancel = $true }
    $script:MsgAnswer = $false
    $yes.Add_Click({ $script:MsgAnswer = $true; [Windows.Window]::GetWindow($this).Close() })
    $no.Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
    return $script:MsgAnswer
}
#endregion MESSAGES

#region ABOUT-BOX
# ---------------------------------------------------------------------------
#  About box (house style): logo, name, version, the one-line description,
#  the copyright and MIT licence, the repo link and where settings live.
# ---------------------------------------------------------------------------
$script:AboutXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        SizeToContent="WidthAndHeight" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="13" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22" MaxWidth="440">
    <StackPanel Orientation="Horizontal">
      <Image x:Name="AboutLogo" Width="64" Height="64" Margin="0,0,16,0" RenderOptions.BitmapScalingMode="HighQuality"/>
      <StackPanel VerticalAlignment="Center">
        <TextBlock x:Name="AboutName" FontSize="20" FontWeight="SemiBold" TextWrapping="Wrap"/>
        <TextBlock x:Name="AboutVersion" Foreground="{Soft}"/>
      </StackPanel>
    </StackPanel>
    <TextBlock x:Name="AboutDescription" TextWrapping="Wrap" Margin="0,14,0,0"/>
    <TextBlock x:Name="AboutData" TextWrapping="Wrap" Margin="0,10,0,0" Foreground="{Soft}"/>
    <TextBlock Margin="0,10,0,0"><Hyperlink x:Name="AboutRepo" Foreground="{Accent}"><Run x:Name="AboutRepoText"/></Hyperlink></TextBlock>
    <TextBlock x:Name="AboutCopyright" Margin="0,4,0,0" Foreground="{Soft}"/>
    <Button x:Name="AboutClose" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,16,0,0" IsDefault="True" IsCancel="True"/>
  </StackPanel>
</Window>
'@

function Show-About {
    param([Windows.Window]$Owner)
    $w = New-XamlWindow $script:AboutXaml $Owner
    $w.Title = "About $script:AppName"
    $w.FindName('AboutLogo').Source       = Get-AssetImage 'How-To-Guide-Maker.png'
    $w.FindName('AboutName').Text         = $script:AppName
    $w.FindName('AboutVersion').Text      = "Version $script:AppVersion"
    $w.FindName('AboutDescription').Text  = $script:Description
    $w.FindName('AboutData').Text         = "Guides, pictures and settings: $script:DataDir"
    $w.FindName('AboutRepoText').Text     = $script:RepoUrl
    $w.FindName('AboutRepo').NavigateUri  = [Uri]$script:RepoUrl
    $w.FindName('AboutRepo').Add_RequestNavigate({ param($s, $e) Start-Process $e.Uri.AbsoluteUri; $e.Handled = $true })
    $w.FindName('AboutCopyright').Text    = "$script:Copyright  ·  MIT licence"
    $w.FindName('AboutClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}
#endregion ABOUT-BOX

# ---------------------------------------------------------------------------
#  Help
# ---------------------------------------------------------------------------
$script:HelpText = @'
=== Getting started
## What it does
How-To Guide Maker makes step-by-step guides in big, clear print, with pictures: how to use the TV remote, how to make a video call, how to set the heating. You type the steps, add pictures, and see the guide as it will print while you go. Print it, or save it as a Word document, a PDF or a web page.
## A new guide
New guide starts one. The guide opens on its Front page: give it a title (such as Using the TV), a line under the title if you like (such as For Mum, or Sky Q and the Sony TV), a few words to start with, and any notes for the end. Text size (Large, Extra large or Huge), the font and the paper size are here too, with Start each how-to on a new page and List the how-tos at the start.
Changed your mind? Cancel new guide (by New guide) or Cancel this guide (on the Front page) throws the new guide away and goes back to the one you had open. If you've typed anything in it, it asks first, and what you typed goes to the Recycle Bin.
## The preview
The right-hand side shows the guide as it will print, and changes as you type. Everything is saved as you go: there's no Save button.

=== How-tos and steps
## How-tos and steps
A guide is made of how-tos, each a heading and its steps. Add a how-to (in the In this guide list) starts one: type its heading, such as How to watch a recorded programme, then Add a step for each step. The arrows move a how-to or a step up and down, and the cross takes it away.
Added a how-to and changed your mind? Cancel (next to Add a how-to, while that how-to is open) takes it away and goes back to where you were. It asks first if you've typed anything in it.
## Kinds of step
Each step is one of four kinds (the box at the top of the step):
- Numbered step: the step's number in a coloured box, then the words. Numbers start at 1 in each how-to.
- Plain text: words with no number, for explaining something.
- Note box: words in a tinted box, for something to remember, such as Don't press the red button.
- Table: a small table. Type one row a line and put a | between the boxes, such as Speed | Presses. The first line is the headings.

=== Pictures
## Pictures
- Picture... puts a picture from a file with the step (a photo of the remote, a screenshot).
- Paste picture puts in a picture you've copied, such as a screenshot: press Windows+Shift+S, drag round the part of the screen you want, then Paste picture (or Ctrl+V in the step's words).
- You can also drag a picture file onto a step.
- Picture size is Small, Medium or Large on the page. Remove picture takes it off the step.
- Add a step with a picture... (under the steps) adds a new step and asks for its picture file straight away; Add a step with a pasted picture adds a new step with the picture you've copied.
## Little pictures in the words
A little picture sits in the middle of a line, such as a picture of a button: Press the [Play] button.
- Little pictures... keeps the guide's little pictures, each with a name: add one with Add from a file... or paste it, then type its name in square brackets in any step, such as [Play], and the picture is shown there.
- The Little picture button on a step puts one in where you're typing.
- Renaming a little picture changes it in the steps too.

=== Saving and printing
## Print, Word, PDF and web page
- Print... prints the guide; each page has the guide's title and the page number at the foot.
- Save as... makes a Word document (.docx, Word isn't needed to make it), a PDF (Windows asks where to save it) or a web page (one .html file with the pictures inside it, to email or open in any browser).
## Old guides in Word
Read a Word guide... reads a guide you typed in Word (.docx, or .doc when Word is on the PC) into a new guide. Headings (Word's heading styles, lines in bold, or lines starting How to) start a how-to, other lines become steps, tables become tables, and the pictures come in too: a picture in the middle of a line becomes a little picture. Look it over afterwards and change any step's kind: the Word file is only read, never changed.

=== More
## Finding a guide
The Find box shows only guides with all the words you type, in the title or anywhere in the guide; Clear empties it. More... makes a copy of a guide (to start a similar one) or removes it (to the Recycle Bin).
## Backups
Backup... saves every guide, with its pictures, as one zip file, and Restore a backup puts one back (what you had is saved first in the Backups folder, just in case).
## Settings
Settings has the look (Light, Dark or the same as Windows; the look is used from the next start) and opens the folder the guides are kept in. Settings stays open after Save; Close shuts it.
## Where your guides are kept
Everything is kept on this PC in %APPDATA%\How-To Guide Maker: a folder for each guide (its words and pictures), settings.json and the Backups folder. About shows the full path. Nothing is sent anywhere.
'@

function Show-Help {
    <# Help, one page per topic (buttons along the top). -Topic opens a page, such as More. #>
    param([string]$Topic = 'Getting started', $Owner = $script:Window)
    $x = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1100" Height="880" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14.5" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="24,18,24,16">
    <WrapPanel x:Name="HelpTabs" DockPanel.Dock="Top" Margin="0,0,0,14"/>
    <Button x:Name="HelpClose" DockPanel.Dock="Bottom" Content="Close" HorizontalAlignment="Right" MinWidth="80" Margin="0,14,0,0" IsCancel="True" IsDefault="True"/>
    <Border BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="0,10,0,0">
      <ScrollViewer x:Name="HelpScroll" VerticalScrollBarVisibility="Auto"><StackPanel x:Name="HelpHost" Margin="0,0,14,0" MaxWidth="880" HorizontalAlignment="Left"/></ScrollViewer>
    </Border>
  </DockPanel>
</Window>
'@
    $w = New-XamlWindow $x $Owner
    $w.Title = "$script:AppName Help"
    $pages = [ordered]@{}
    $name = ''
    foreach ($line in ($script:HelpText -split "`r?`n")) {
        if ($line -match '^=== (.+)$') { $name = $Matches[1]; $pages[$name] = New-Object System.Collections.Generic.List[string]; continue }
        if ($name) { $pages[$name].Add($line) }
    }
    $state = @{ Window = $w; Pages = $pages; Host = $w.FindName('HelpHost'); Scroll = $w.FindName('HelpScroll'); Tabs = $w.FindName('HelpTabs'); Buttons = @{} }
    $state.Show = {
        param($st, [string]$Page)
        $hostPanel = $st.Host
        $hostPanel.Children.Clear()
        foreach ($k in $st.Buttons.Keys) {
            $b = $st.Buttons[$k]
            if ($k -eq $Page) { $b.Style = $st.Window.FindResource('Accent') } else { $b.ClearValue([Windows.FrameworkElement]::StyleProperty) }
        }
        $title = New-Object Windows.Controls.TextBlock
        $title.Text = $Page; $title.FontSize = 22; $title.FontWeight = 'SemiBold'; $title.Margin = '0,0,0,4'
        [void]$hostPanel.Children.Add($title)
        foreach ($line in $st.Pages[$Page]) {
            if (-not $line.Trim()) { continue }
            $tb = New-Object Windows.Controls.TextBlock
            $tb.TextWrapping = 'Wrap'; $tb.LineHeight = 22
            if ($line -match '^## (.+)$') {
                $tb.Text = $Matches[1]; $tb.FontWeight = 'SemiBold'; $tb.FontSize = 16; $tb.Foreground = Get-Brush 'Accent'; $tb.Margin = '0,16,0,6'
                [void]$hostPanel.Children.Add($tb); continue
            }
            $mark = ''
            if ($line -match '^(\d+)\. (.+)$') { $mark = "$($Matches[1])."; $line = $Matches[2] }
            elseif ($line -match '^- (.+)$') { $mark = [string][char]0x2022; $line = $Matches[1] }
            if ($mark) {
                $row = New-Object Windows.Controls.DockPanel
                $row.Margin = '6,2,0,4'
                $m = New-Object Windows.Controls.TextBlock
                $m.Text = $mark; $m.Width = 26; $m.Foreground = Get-Brush 'Accent'; $m.FontWeight = 'SemiBold'; $m.LineHeight = 22
                [Windows.Controls.DockPanel]::SetDock($m, 'Left')
                $tb.Text = $line
                [void]$row.Children.Add($m); [void]$row.Children.Add($tb)
                [void]$hostPanel.Children.Add($row); continue
            }
            $tb.Text = $line; $tb.Margin = '0,0,0,6'
            [void]$hostPanel.Children.Add($tb)
        }
        $st.Scroll.ScrollToTop()
    }
    foreach ($p in $pages.Keys) {
        $b = New-Object Windows.Controls.Button
        $b.Content = $p; $b.Margin = '0,0,8,8'; $b.MinWidth = 90; $b.Tag = @{ St = $state; Page = $p }
        $b.Add_Click({ & $this.Tag.St.Show $this.Tag.St $this.Tag.Page })
        $state.Buttons[$p] = $b
        [void]$state.Tabs.Children.Add($b)
    }
    if (-not $pages.Contains($Topic)) { $Topic = @($pages.Keys)[0] }
    & $state.Show $state $Topic
    $w.FindName('HelpClose').Add_Click({ [Windows.Window]::GetWindow($this).Close() })
    [void]$w.ShowDialog()
}
function New-MenuResource([Windows.FrameworkElement]$Anchor) {
    <# A pop-up isn't inside the window, so it gets the window's styles this way. #>
    $rd = New-Object Windows.ResourceDictionary
    $win = [Windows.Window]::GetWindow($Anchor)
    if ($win) { $rd.MergedDictionaries.Add($win.Resources) }
    return $rd
}

function Show-MenuOn([Windows.Controls.Button]$Button, [object[]]$Items) {
    <# A small menu under a button: pairs of 'Text', { action } ($null action = a greyed line). #>
    $menu = New-Object Windows.Controls.ContextMenu
    $menu.Resources = New-MenuResource $Button
    for ($n = 0; $n -lt $Items.Count; $n += 2) {
        $mi = New-Object Windows.Controls.MenuItem; $mi.Header = $Items[$n]; $mi.Tag = $Items[$n + 1]
        if ($null -eq $Items[$n + 1]) { $mi.IsEnabled = $false } else { $mi.Add_Click({ $a = $this.Tag; Invoke-Safely { & $a } }) }
        [void]$menu.Items.Add($mi)
    }
    $menu.PlacementTarget = $Button; $menu.Placement = 'Bottom'
    $menu.IsOpen = $true
}

#region WORD-AND-PAGES
# ---------------------------------------------------------------------------
#  Word documents (.docx) written directly, so Word isn't needed to make them,
#  and printed pages with the guide's name and the page number at the foot.
# ---------------------------------------------------------------------------
if (-not ('HowToGuide.Docx' -as [type])) {
    $refs = @('System.Drawing', 'System.IO.Compression', 'System.Xml', 'System.Core', 'System.Xaml',
        [Windows.Media.Visual].Assembly.Location, [Windows.DependencyObject].Assembly.Location, [Windows.Window].Assembly.Location)
    Add-Type -ReferencedAssemblies $refs -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace HowToGuide {
    public class Docx {
        const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        readonly StringBuilder body = new StringBuilder();
        readonly List<KeyValuePair<string, byte[]>> media = new List<KeyValuePair<string, byte[]>>();
        readonly Dictionary<string, string> mediaByFile = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        int nextId = 1;

        public string Accent = "2F5D7C";
        public string Band = "E7F1F0";
        public string Soft = "555B66";
        public string FontName = "Arial";
        public double FontSize = 18;       // points
        public bool Letter;                // US Letter instead of A4
        public string Footer = "";

        public int PageWidth { get { return Letter ? 12240 : 11906; } }
        public int PageHeight { get { return Letter ? 15840 : 16838; } }
        public const int Margin = 1134;    // 2 cm
        public int TextWidth { get { return PageWidth - 2 * Margin; } }

        public static string Esc(string s) {
            if (s == null) return "";
            StringBuilder b = new StringBuilder(s.Length);
            foreach (char c in s) {
                if (c == '&') b.Append("&amp;"); else if (c == '<') b.Append("&lt;"); else if (c == '>') b.Append("&gt;");
                else if (c == '"') b.Append("&quot;");
                else if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') continue;
                else b.Append(c);
            }
            return b.ToString();
        }

        /// <summary>A run of text. Line breaks in the text become line breaks in Word.</summary>
        public string Run(string text, bool bold = false, double size = 0, string color = null, string fill = null) {
            StringBuilder rpr = new StringBuilder();
            if (bold) rpr.Append("<w:b/><w:bCs/>");
            if (!string.IsNullOrEmpty(color)) rpr.Append("<w:color w:val=\"" + color + "\"/>");
            if (size > 0) { int hp = (int)Math.Round(size * 2); rpr.Append("<w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/>"); }
            if (!string.IsNullOrEmpty(fill)) rpr.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + fill + "\"/>");
            string pr = rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "";
            StringBuilder r = new StringBuilder();
            string[] lines = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (int i = 0; i < lines.Length; i++) {
                if (i > 0) r.Append("<w:br/>");
                string[] tabs = lines[i].Split('\t');
                for (int j = 0; j < tabs.Length; j++) {
                    if (j > 0) r.Append("<w:tab/>");
                    if (tabs[j].Length > 0) r.Append("<w:t xml:space=\"preserve\">" + Esc(tabs[j]) + "</w:t>");
                }
            }
            return "<w:r>" + pr + r + "</w:r>";
        }

        /// <summary>A paragraph. style: a style id (Title, Subtitle, Heading1) or null.</summary>
        public string Para(string runs, string style = null, string align = null, bool keepNext = false, bool pageBreakBefore = false,
                           int before = -1, int after = -1, bool keepLines = false) {
            StringBuilder p = new StringBuilder();
            if (!string.IsNullOrEmpty(style)) p.Append("<w:pStyle w:val=\"" + style + "\"/>");
            if (keepNext) p.Append("<w:keepNext/>");
            if (keepLines) p.Append("<w:keepLines/>");
            if (pageBreakBefore) p.Append("<w:pageBreakBefore/>");
            if (before >= 0 || after >= 0)
                p.Append("<w:spacing" + (before >= 0 ? " w:before=\"" + before + "\"" : "") + (after >= 0 ? " w:after=\"" + after + "\"" : "") + "/>");
            if (!string.IsNullOrEmpty(align)) p.Append("<w:jc w:val=\"" + align + "\"/>");
            return "<w:p>" + (p.Length > 0 ? "<w:pPr>" + p + "</w:pPr>" : "") + runs + "</w:p>";
        }

        public void Add(string xml) { body.Append(xml); }

        /// <summary>A very small empty paragraph: keeps two tables apart without a big gap.</summary>
        public string Spacer() {
            return "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"160\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"4\"/></w:rPr></w:pPr></w:p>";
        }

        /// <summary>A picture run, fitted inside maxW x maxH (twips). Empty when the file isn't there.</summary>
        public string Picture(string path, int maxW, int maxH) {
            if (string.IsNullOrEmpty(path) || !File.Exists(path)) return "";
            int pw, ph;
            try {
                using (FileStream fs = File.OpenRead(path))
                using (System.Drawing.Image img = System.Drawing.Image.FromStream(fs, false, false)) { pw = img.Width; ph = img.Height; }
            } catch { return ""; }
            if (pw <= 0 || ph <= 0) return "";
            double scale = Math.Min((double)maxW / pw, (double)maxH / ph);
            long cx = (long)(pw * scale * 635), cy = (long)(ph * scale * 635);   // twips to EMU
            string rid;
            if (!mediaByFile.TryGetValue(path, out rid)) {
                string ext = Path.GetExtension(path).ToLowerInvariant();
                if (ext == ".jpeg") ext = ".jpg";
                rid = "rIdImg" + (media.Count + 1);
                media.Add(new KeyValuePair<string, byte[]>("image" + (media.Count + 1) + ext, File.ReadAllBytes(path)));
                mediaByFile[path] = rid;
            }
            int id = nextId++;
            return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>" +
                   "<wp:docPr id=\"" + id + "\" name=\"Picture " + id + "\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
                   "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
                   "<pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"Picture " + id + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
                   "<pic:blipFill><a:blip r:embed=\"" + rid + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                   "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
                   "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        }

        static string Cell(int width, string content, string fill = null, string borders = null, string valign = "top") {
            string pr = "<w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>" + (borders ?? "") +
                        (!string.IsNullOrEmpty(fill) ? "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"" + fill + "\"/>" : "") + "<w:vAlign w:val=\"" + valign + "\"/>";
            return "<w:tc><w:tcPr>" + pr + "</w:tcPr>" + (string.IsNullOrEmpty(content) ? "<w:p/>" : content) + "</w:tc>";
        }

        static string TableStart(int[] widths, bool borders, int padding) {
            StringBuilder t = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"" + widths.Sum() + "\" w:type=\"dxa\"/>");
            string b = borders ? "single" : "nil";
            string col = borders ? " w:sz=\"6\" w:space=\"0\" w:color=\"9CA3AF\"" : "";
            t.Append("<w:tblBorders><w:top w:val=\"" + b + "\"" + col + "/><w:left w:val=\"" + b + "\"" + col + "/><w:bottom w:val=\"" + b + "\"" + col +
                     "/><w:right w:val=\"" + b + "\"" + col + "/><w:insideH w:val=\"" + b + "\"" + col + "/><w:insideV w:val=\"" + b + "\"" + col + "/></w:tblBorders>");
            t.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"" + padding + "\" w:type=\"dxa\"/><w:left w:w=\"" + (padding + 40) + "\" w:type=\"dxa\"/><w:bottom w:w=\"" + padding +
                     "\" w:type=\"dxa\"/><w:right w:w=\"" + (padding + 40) + "\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>");
            foreach (int w in widths) t.Append("<w:gridCol w:w=\"" + w + "\"/>");
            t.Append("</w:tblGrid>");
            return t.ToString();
        }

        /// <summary>A numbered step: the number in a coloured box on the left, the step beside it.</summary>
        public string Step(int number, string content, int numberWidth) {
            int rest = TextWidth - numberWidth;
            string num = Para(Run(" " + number.ToString(CultureInfo.InvariantCulture) + " ", true, FontSize * 1.1, "FFFFFF", Accent), null, null, false, false, 0, 0);
            return TableStart(new[] { numberWidth, rest }, false, 90) + "<w:tr><w:trPr><w:cantSplit/></w:trPr>" +
                   Cell(numberWidth, num, null, null, "top") + Cell(rest, content) + "</w:tr></w:tbl>" + Spacer();
        }

        /// <summary>A note in a tinted box with a thick coloured line down its left side.</summary>
        public string Note(string content) {
            string side = "<w:tcBorders><w:left w:val=\"single\" w:sz=\"36\" w:space=\"0\" w:color=\"" + Accent + "\"/></w:tcBorders>";
            return TableStart(new[] { TextWidth }, false, 120) + "<w:tr><w:trPr><w:cantSplit/></w:trPr>" + Cell(TextWidth, content, Band, side) + "</w:tr></w:tbl>" + Para("", null, null, false, false, 0, 80);
        }

        /// <summary>A table with lines round every cell. cells[row][col] hold paragraph XML; the first row is shaded when header is set.</summary>
        public string Grid(List<string[]> cells, bool header) {
            int cols = cells.Count == 0 ? 1 : cells.Max(r => r.Length);
            int w = TextWidth / Math.Max(1, cols);
            int[] widths = Enumerable.Repeat(w, cols).ToArray();
            StringBuilder t = new StringBuilder(TableStart(widths, true, 60));
            for (int r = 0; r < cells.Count; r++) {
                t.Append("<w:tr><w:trPr><w:cantSplit/>" + (header && r == 0 ? "<w:tblHeader/>" : "") + "</w:trPr>");
                for (int c = 0; c < cols; c++) t.Append(Cell(w, c < cells[r].Length ? cells[r][c] : null, header && r == 0 ? Band : null));
                t.Append("</w:tr>");
            }
            t.Append("</w:tbl>");
            return t + Para("", null, null, false, false, 0, 80);
        }

        string Styles() {
            int hp = (int)Math.Round(FontSize * 2);
            string font = Esc(FontName);
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<w:styles xmlns:w=\"" + W + "\">" +
                "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font + "\" w:eastAsia=\"" + font + "\" w:cs=\"" + font + "\"/>" +
                "<w:color w:val=\"1B1F27\"/><w:sz w:val=\"" + hp + "\"/><w:szCs w:val=\"" + hp + "\"/><w:lang w:val=\"en-GB\"/></w:rPr></w:rPrDefault>" +
                "<w:pPrDefault><w:pPr><w:spacing w:after=\"120\" w:line=\"300\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
                "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
                "<w:pPr><w:spacing w:after=\"60\"/></w:pPr><w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"" + (int)(hp * 2) + "\"/><w:szCs w:val=\"" + (int)(hp * 2) + "\"/></w:rPr></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Subtitle\"><w:name w:val=\"Subtitle\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
                "<w:pPr><w:spacing w:after=\"240\"/></w:pPr><w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"" + (int)(hp * 1.15) + "\"/><w:szCs w:val=\"" + (int)(hp * 1.15) + "\"/></w:rPr></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>" +
                "<w:pPr><w:keepNext/><w:pBdr><w:bottom w:val=\"single\" w:sz=\"12\" w:space=\"4\" w:color=\"" + Accent + "\"/></w:pBdr><w:spacing w:before=\"360\" w:after=\"200\"/><w:outlineLvl w:val=\"0\"/></w:pPr>" +
                "<w:rPr><w:b/><w:color w:val=\"" + Accent + "\"/><w:sz w:val=\"" + (int)(hp * 1.45) + "\"/><w:szCs w:val=\"" + (int)(hp * 1.45) + "\"/></w:rPr></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Footer\"><w:name w:val=\"footer\"/><w:basedOn w:val=\"Normal\"/>" +
                "<w:rPr><w:color w:val=\"" + Soft + "\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/></w:rPr></w:style>" +
                "</w:styles>";
        }

        public void Save(string path) {
            string ns = "xmlns:w=\"" + W + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                        "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
            string sect = "<w:sectPr><w:footerReference w:type=\"default\" r:id=\"rIdFooter\"/><w:pgSz w:w=\"" + PageWidth + "\" w:h=\"" + PageHeight + "\"/>" +
                          "<w:pgMar w:top=\"" + Margin + "\" w:right=\"" + Margin + "\" w:bottom=\"" + Margin + "\" w:left=\"" + Margin + "\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/></w:sectPr>";
            string doc = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + ns + "><w:body>" + body + sect + "</w:body></w:document>";
            string footer = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr " + ns + "><w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr>" +
                            Run((Footer.Length > 0 ? Footer + "   ·   " : "") + "Page ") +
                            "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>";
            StringBuilder rels = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            rels.Append("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
            rels.Append("<Relationship Id=\"rIdFooter\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>");
            for (int i = 0; i < media.Count; i++)
                rels.Append("<Relationship Id=\"rIdImg" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/" + media[i].Key + "\"/>");
            rels.Append("</Relationships>");
            string types = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"jpg\" ContentType=\"image/jpeg\"/><Default Extension=\"gif\" ContentType=\"image/gif\"/><Default Extension=\"bmp\" ContentType=\"image/bmp\"/>" +
                "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
                "<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>" +
                "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>";
            string root = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>";
            string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
            string core = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
                "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">" +
                "<dc:title>" + Esc(Footer) + "</dc:title><dc:creator>How-To Guide Maker</dc:creator>" +
                "<dcterms:created xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">" + now + "</dcterms:modified></cp:coreProperties>";

            string tmp = path + ".tmp";
            using (FileStream fs = File.Create(tmp))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create)) {
                Put(zip, "[Content_Types].xml", types);
                Put(zip, "_rels/.rels", root);
                Put(zip, "docProps/core.xml", core);
                Put(zip, "word/document.xml", doc);
                Put(zip, "word/styles.xml", Styles());
                Put(zip, "word/footer1.xml", footer);
                Put(zip, "word/_rels/document.xml.rels", rels.ToString());
                foreach (var m in media) {
                    ZipArchiveEntry e = zip.CreateEntry("word/media/" + m.Key, CompressionLevel.NoCompression);
                    using (Stream s = e.Open()) s.Write(m.Value, 0, m.Value.Length);
                }
            }
            if (File.Exists(path)) File.Delete(path);
            File.Move(tmp, path);
        }

        static void Put(ZipArchive zip, string name, string text) {
            ZipArchiveEntry e = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (Stream s = e.Open()) { byte[] b = new UTF8Encoding(false).GetBytes(text); s.Write(b, 0, b.Length); }
        }
    }

    /// <summary>Prints a flow document's pages with a line at the foot of each: the guide's name and the page number.</summary>
    public class FooterPaginator : DocumentPaginator {
        readonly DocumentPaginator inner;
        readonly string footer;
        readonly Typeface face;
        readonly double bottom;
        public FooterPaginator(DocumentPaginator inner, string footer, string font, double bottom) {
            this.inner = inner; this.footer = footer ?? ""; this.bottom = bottom;
            face = new Typeface(new FontFamily(font), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        }
        public override DocumentPage GetPage(int pageNumber) {
            DocumentPage page = inner.GetPage(pageNumber);
            ContainerVisual v = new ContainerVisual();
            v.Children.Add(page.Visual);
            DrawingVisual d = new DrawingVisual();
            using (DrawingContext dc = d.RenderOpen()) {
                string t = (footer.Length > 0 ? footer + "   ·   " : "") + "Page " + (pageNumber + 1).ToString(CultureInfo.InvariantCulture);
                FormattedText ft = new FormattedText(t, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, face, 14,
                    new SolidColorBrush(Color.FromRgb(0x55, 0x5B, 0x66)), 1.0);
                dc.DrawText(ft, new Point((page.Size.Width - ft.Width) / 2, page.Size.Height - bottom + (bottom - ft.Height) / 2));
            }
            v.Children.Add(d);
            return new DocumentPage(v, page.Size, page.BleedBox, page.ContentBox);
        }
        public override bool IsPageCountValid { get { return inner.IsPageCountValid; } }
        public override int PageCount { get { return inner.PageCount; } }
        public override Size PageSize { get { return inner.PageSize; } set { inner.PageSize = value; } }
        public override IDocumentPaginatorSource Source { get { return inner.Source; } }
    }
}
'@
}
#endregion WORD-AND-PAGES

#region DATA
# ---------------------------------------------------------------------------
#  Guides: a folder each in Guides\, guide.json and a pictures\ folder
# ---------------------------------------------------------------------------
$script:UK = [Globalization.CultureInfo]::GetCultureInfo('en-GB')
$script:Guides = New-Object System.Collections.ArrayList
$script:Guide = $null
$script:NewGuideId = ''     # the guide just started with New guide (Cancel new guide can throw it away)
$script:BeforeNewId = ''    # the guide that was open before it
$script:NewPartId = ''      # the how-to just added with Add a how-to (Cancel can take it away)
$script:BeforePartId = ''   # the part that was open before it
$script:Kinds = [ordered]@{ Step = 'Numbered step'; Text = 'Plain text'; Note = 'Note box'; Table = 'Table' }
$script:TextSizes = [ordered]@{ Large = 16; 'Extra large' = 20; Huge = 24 }   # points, for the words of the steps
$script:Fonts = @('Arial', 'Verdana', 'Tahoma', 'Calibri', 'Segoe UI', 'Georgia', 'Comic Sans MS')
$script:PicSizes = [ordered]@{ Small = 0.35; Medium = 0.6; Large = 1.0 }
$script:PicTypes = @('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.webp', '.emf', '.wmf')

function New-Id { return [guid]::NewGuid().ToString('N').Substring(0, 12) }
function New-List($Items) { $l = New-Object System.Collections.ArrayList; foreach ($i in @($Items)) { if ($null -ne $i) { [void]$l.Add($i) } }; return , $l }
function Format-Plural([int]$N, [string]$One, [string]$Many) { if ($N -eq 1) { return "1 $One" }; if (-not $Many) { $Many = "$($One)s" }; return "$N $Many" }

function New-Step([string]$Kind = 'Step', [string]$Text = '') {
    return [pscustomobject]@{ Id = (New-Id); Kind = $Kind; Text = $Text; Picture = ''; PicSize = 'Medium' }
}
function New-Section([string]$Heading = '') {
    return [pscustomobject]@{ Id = (New-Id); Heading = $Heading; Steps = (New-List @()) }
}
function New-Guide([string]$Title = '') {
    $now = (Get-Date).ToString('s')
    return [pscustomobject]@{
        Id = (New-Id); Title = $Title; Subtitle = ''; Intro = ''; Notes = ''
        TextSize = 'Extra large'; Font = 'Arial'; Paper = 'A4'; NewPage = $false; Contents = $true
        Created = $now; Changed = $now; Sections = (New-List @()); Little = (New-List @())
    }
}

function ConvertTo-Guide($o) {
    <# A guide read from guide.json, with anything missing filled in. #>
    $g = New-Guide
    foreach ($p in 'Id', 'Title', 'Subtitle', 'Intro', 'Notes', 'TextSize', 'Font', 'Paper', 'Created', 'Changed') { if ($null -ne $o.$p) { $g.$p = [string]$o.$p } }
    foreach ($p in 'NewPage', 'Contents') { if ($null -ne $o.$p) { $g.$p = [bool]$o.$p } }
    if (-not $script:TextSizes.Contains($g.TextSize)) { $g.TextSize = 'Extra large' }
    if ($g.Paper -ne 'Letter') { $g.Paper = 'A4' }
    foreach ($s in @($o.Sections)) {
        if (-not $s) { continue }
        $sec = New-Section ([string]$s.Heading); if ($s.Id) { $sec.Id = [string]$s.Id }
        foreach ($t in @($s.Steps)) {
            if (-not $t) { continue }
            $st = New-Step ([string]$t.Kind) ([string]$t.Text)
            if ($t.Id) { $st.Id = [string]$t.Id }
            if (-not $script:Kinds.Contains($st.Kind)) { $st.Kind = 'Step' }
            $st.Picture = [string]$t.Picture
            if ($script:PicSizes.Contains([string]$t.PicSize)) { $st.PicSize = [string]$t.PicSize }
            [void]$sec.Steps.Add($st)
        }
        [void]$g.Sections.Add($sec)
    }
    foreach ($l in @($o.Little)) { if ($l -and $l.Name -and $l.File) { [void]$g.Little.Add([pscustomobject]@{ Name = [string]$l.Name; File = [string]$l.File }) } }
    return $g
}

function Get-GuideDir($Guide) { return (Join-Path $script:GuidesDir $Guide.Id) }
function Get-PictureDir($Guide) { return (Join-Path (Get-GuideDir $Guide) 'pictures') }
function Get-PicturePath($Guide, [string]$File) {
    if (-not $File) { return $null }
    $p = Join-Path (Get-PictureDir $Guide) $File
    if (Test-Path -LiteralPath $p) { return $p }
    return $null
}

function Read-Guides {
    $script:Guides.Clear()
    foreach ($d in @(Get-ChildItem -LiteralPath $script:GuidesDir -Directory -ErrorAction SilentlyContinue)) {
        $f = Join-Path $d.FullName 'guide.json'
        if (-not (Test-Path -LiteralPath $f)) { continue }
        try {
            $g = ConvertTo-Guide (Get-Content -LiteralPath $f -Raw -Encoding UTF8 | ConvertFrom-Json)
            $g.Id = $d.Name   # the folder is the guide
            [void]$script:Guides.Add($g)
        } catch { Write-AppLog "$f couldn't be read: $($_.Exception.Message)" }
    }
}

function Save-Guide($Guide) {
    if (-not $Guide) { return }
    $dir = Get-GuideDir $Guide
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $Guide.Changed = (Get-Date).ToString('s')
    $json = ConvertTo-Json -InputObject $Guide -Depth 8
    $path = Join-Path $dir 'guide.json'
    [IO.File]::WriteAllText("$path.tmp", $json, (New-Object Text.UTF8Encoding $false))
    if (Test-Path -LiteralPath $path) { [IO.File]::Replace("$path.tmp", $path, [NullString]::Value) } else { [IO.File]::Move("$path.tmp", $path) }
}

function Get-GuideTitle($Guide) { if ($Guide.Title.Trim()) { return $Guide.Title.Trim() } else { return 'A new guide' } }

function Get-StepCount($Guide) { $n = 0; foreach ($s in $Guide.Sections) { $n += $s.Steps.Count }; return $n }

function Get-GuideWords($Guide) {
    <# Everything in a guide, for the Find box. #>
    $b = New-Object Text.StringBuilder
    foreach ($v in $Guide.Title, $Guide.Subtitle, $Guide.Intro, $Guide.Notes) { [void]$b.Append(" $v") }
    foreach ($s in $Guide.Sections) { [void]$b.Append(" $($s.Heading)"); foreach ($t in $s.Steps) { [void]$b.Append(" $($t.Text)") } }
    return $b.ToString().ToLowerInvariant()
}

function Clear-UnusedPictures($Guide) {
    <# Pictures taken off every step and out of the little pictures aren't needed any more. #>
    if (-not $Guide) { return }
    $dir = Get-PictureDir $Guide
    if (-not (Test-Path -LiteralPath $dir)) { return }
    $used = @{}
    foreach ($s in $Guide.Sections) { foreach ($t in $s.Steps) { if ($t.Picture) { $used[$t.Picture.ToLowerInvariant()] = 1 } } }
    foreach ($l in $Guide.Little) { $used[$l.File.ToLowerInvariant()] = 1 }
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)) {
        if (-not $used.ContainsKey($f.Name.ToLowerInvariant())) { try { Remove-Item -LiteralPath $f.FullName -Force } catch { Write-AppLog "Couldn't tidy $($f.FullName): $($_.Exception.Message)" } }
    }
}

function Find-Little($Guide, [string]$Name) {
    foreach ($l in $Guide.Little) { if ($l.Name -ieq $Name.Trim()) { return $l } }
    return $null
}
#endregion DATA

#region PICTURES
# ---------------------------------------------------------------------------
#  Pictures: copied into the guide's pictures folder, big ones made smaller
# ---------------------------------------------------------------------------
$script:MaxPicture = 1800   # pixels across; bigger pictures are made this size (plenty for a printed page)

function Save-DrawingImage($Guide, [Drawing.Image]$Image, [string]$Ext = '.png') {
    <# Saves a System.Drawing picture into the guide (made smaller when it's huge) and returns its file name. #>
    $dir = Get-PictureDir $Guide
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $img = $Image; $made = $null
    if ($Image.Width -gt $script:MaxPicture) {
        $h = [int][Math]::Max(1, [Math]::Round($Image.Height * $script:MaxPicture / $Image.Width))
        $made = New-Object Drawing.Bitmap $script:MaxPicture, $h
        $g = [Drawing.Graphics]::FromImage($made)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.SmoothingMode = 'HighQuality'; $g.PixelOffsetMode = 'HighQuality'
        if ($Ext -eq '.jpg') { $g.Clear([Drawing.Color]::White) }
        $g.DrawImage($Image, 0, 0, $script:MaxPicture, $h); $g.Dispose()
        $img = $made
    }
    $name = "$(New-Id)$Ext"
    $path = Join-Path $dir $name
    try {
        if ($Ext -eq '.jpg') {
            $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
            $ps = New-Object Drawing.Imaging.EncoderParameters 1
            $ps.Param[0] = New-Object Drawing.Imaging.EncoderParameter ([Drawing.Imaging.Encoder]::Quality), ([long]88)
            $img.Save($path, $codec, $ps)
        } else { $img.Save($path, [Drawing.Imaging.ImageFormat]::Png) }
    } finally { if ($made) { $made.Dispose() } }
    return $name
}

function Add-PictureFile($Guide, [string]$Path) {
    <# A picture file put into the guide; returns its file name in the guide, or $null when it isn't a picture. #>
    $ext = [IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($script:PicTypes -notcontains $ext) { return $null }
    $dir = Get-PictureDir $Guide
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $img = $null
    try {
        $bytes = [IO.File]::ReadAllBytes($Path)
        try { $img = [Drawing.Image]::FromStream((New-Object IO.MemoryStream (, $bytes))) } catch { $img = $null }
        if ($img) {
            if (@('.png', '.jpg', '.jpeg', '.gif') -contains $ext -and $img.Width -le $script:MaxPicture) {
                if ($ext -eq '.jpeg') { $ext = '.jpg' }
                $name = "$(New-Id)$ext"
                [IO.File]::WriteAllBytes((Join-Path $dir $name), $bytes)
                return $name
            }
            $to = if (@('.jpg', '.jpeg') -contains $ext) { '.jpg' } else { '.png' }
            return (Save-DrawingImage $Guide $img $to)
        }
        # Not one System.Drawing reads (such as WebP): Windows' own picture readers, saved as PNG.
        $dec = [Windows.Media.Imaging.BitmapDecoder]::Create((New-Object IO.MemoryStream (, $bytes)), 'PreservePixelFormat', 'OnLoad')
        $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder
        $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($dec.Frames[0]))
        $ms = New-Object IO.MemoryStream; $enc.Save($ms)
        $img = [Drawing.Image]::FromStream((New-Object IO.MemoryStream (, $ms.ToArray())))
        return (Save-DrawingImage $Guide $img '.png')
    } catch {
        Write-AppLog "Picture $Path couldn't be read: $($_.Exception.Message)"
        return $null
    } finally { if ($img) { $img.Dispose() } }
}

function Get-ClipboardPicture($Guide) {
    <# A picture from the clipboard (a screenshot, or a copied picture file) put into the guide; its file name, or $null. #>
    try {
        if ([Windows.Forms.Clipboard]::ContainsImage()) {
            $img = [Windows.Forms.Clipboard]::GetImage()
            if ($img) { try { return (Save-DrawingImage $Guide $img '.png') } finally { $img.Dispose() } }
        }
        if ([Windows.Forms.Clipboard]::ContainsFileDropList()) {
            foreach ($f in [Windows.Forms.Clipboard]::GetFileDropList()) { $n = Add-PictureFile $Guide $f; if ($n) { return $n } }
        }
    } catch { Write-AppLog "Clipboard picture: $($_.Exception.Message)" }
    return $null
}

function Test-ClipboardPicture {
    try {
        if ([Windows.Forms.Clipboard]::ContainsImage()) { return $true }
        if ([Windows.Forms.Clipboard]::ContainsFileDropList()) {
            foreach ($f in [Windows.Forms.Clipboard]::GetFileDropList()) { if ($script:PicTypes -contains [IO.Path]::GetExtension($f).ToLowerInvariant()) { return $true } }
        }
    } catch { Write-Verbose 'clipboard busy' }
    return $false
}

function Select-PictureFile([string]$Title = 'Pick a picture', [switch]$Many) {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = $Title
    $dlg.Filter = 'Pictures|*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.tiff;*.webp;*.emf;*.wmf|All files|*.*'
    $dlg.Multiselect = [bool]$Many
    if ($dlg.ShowDialog($script:Window)) { return @($dlg.FileNames) }
    return @()
}

$script:PicCache = @{}
function Get-PictureSource([string]$Path, [int]$Decode = 0) {
    <# A frozen picture for WPF, kept so the preview doesn't read the file again each time. #>
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    $key = "$Path|$Decode"
    if ($script:PicCache.ContainsKey($key)) { return $script:PicCache[$key] }
    try {
        $img = New-Object Windows.Media.Imaging.BitmapImage
        $img.BeginInit()
        $img.StreamSource = New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes($Path))
        $img.CacheOption = 'OnLoad'
        if ($Decode -gt 0) { $img.DecodePixelWidth = $Decode }
        $img.EndInit(); $img.Freeze()
        $script:PicCache[$key] = $img
        return $img
    } catch { Write-AppLog "Picture $Path couldn't be shown: $($_.Exception.Message)"; return $null }
}
#endregion PICTURES

#region PAGES
# ---------------------------------------------------------------------------
#  The guide as it prints: one flow document for the preview and the printer,
#  and the same layout as a Word document and as a web page.
#  Printed guides are always black on white, with the app's colour for the
#  headings, the step numbers and the note boxes.
# ---------------------------------------------------------------------------
$script:PaperInk  = '#1B1F27'
$script:PaperSoft = '#555B66'
$script:PaperBand = Get-Mix $script:AccentColour '#FFFFFF' 0.12
$script:PaperLine = '#B9BEC8'
function Get-PaperBrush([string]$Hex) { return $script:BrushConv.ConvertFromString($Hex) }
function Get-PointSize($Guide) { return [double]$script:TextSizes[$Guide.TextSize] }
function Get-PaperSize($Guide) { if ($Guide.Paper -eq 'Letter') { return @(816.0, 1056.0) } else { return @(793.7, 1122.5) } }

function Split-GuideText([string]$Text) {
    <# The words of a step cut where little pictures go: [Name] pieces and plain pieces. #>
    return @([regex]::Split("$Text", '(\[[^\[\]\r\n]{1,40}\])') | Where-Object { $_ -ne '' })
}

function Split-TableText([string]$Text) {
    <# Table steps: a row a line, the boxes split by | (or a tab). #>
    $rows = New-Object System.Collections.ArrayList
    foreach ($line in ("$Text" -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $cells = if ($line.Contains('|')) { $line -split '\|' } else { $line -split "`t" }
        [void]$rows.Add(@($cells | ForEach-Object { $_.Trim() }))
    }
    return , $rows
}

function Add-FlowText($Inlines, [string]$Text, $Guide, [double]$Size) {
    $lines = ("$Text" -replace "`r`n", "`n") -split "`n"
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($i) { $Inlines.Add((New-Object Windows.Documents.LineBreak)) }
        foreach ($part in (Split-GuideText $lines[$i])) {
            $little = $null
            if ($part -match '^\[(.+)\]$') { $little = Find-Little $Guide $matches[1] }
            $src = if ($little) { Get-PictureSource (Get-PicturePath $Guide $little.File) }
            if ($src) {
                $img = New-Object Windows.Controls.Image
                $img.Source = $src; $img.Stretch = 'Uniform'; $img.Height = $Size * 1.5
                $img.Margin = New-Object Windows.Thickness 2, 0, 2, 0
                RenderOptions_SetQuality $img
                $c = New-Object Windows.Documents.InlineUIContainer $img
                $c.BaselineAlignment = 'Center'
                $Inlines.Add($c)
            } else { $Inlines.Add((New-Object Windows.Documents.Run $part)) }
        }
    }
}
function RenderOptions_SetQuality($Element) { [Windows.Media.RenderOptions]::SetBitmapScalingMode($Element, 'HighQuality') }

function New-FlowPara([string]$Text, $Guide, [double]$Size, [switch]$Bold, [string]$Colour, [double]$Before = 0, [double]$After = 0) {
    $p = New-Object Windows.Documents.Paragraph
    $p.FontSize = $Size
    $p.Margin = New-Object Windows.Thickness 0, $Before, 0, $After
    if ($Bold) { $p.FontWeight = 'Bold' }
    if ($Colour) { $p.Foreground = Get-PaperBrush $Colour }
    Add-FlowText $p.Inlines $Text $Guide $Size
    return $p
}

function Get-PictureWidth($Src, [double]$Room, [string]$PicSize, [double]$MaxH) {
    <# How wide a step's picture is on the page: its share of the room, never more than three times its own size,
       and short enough to leave room for the words. #>
    $f = if ($script:PicSizes.Contains($PicSize)) { $script:PicSizes[$PicSize] } else { 0.6 }
    $w = [Math]::Min($Room * $f, $Src.Width * 3)
    if ($Src.Height -gt 0) { $w = [Math]::Min($w, $MaxH * $Src.Width / $Src.Height) }
    return [Math]::Max(16, $w)
}

function New-FlowPicture($Guide, $Step, [double]$Room, [double]$MaxH, [double]$Px) {
    $src = Get-PictureSource (Get-PicturePath $Guide $Step.Picture)
    if (-not $src) { return $null }
    $img = New-Object Windows.Controls.Image
    $img.Source = $src; $img.Stretch = 'Uniform'; $img.HorizontalAlignment = 'Left'
    $img.Width = Get-PictureWidth $src $Room $Step.PicSize $MaxH
    RenderOptions_SetQuality $img
    $b = New-Object Windows.Documents.BlockUIContainer $img
    $b.Margin = New-Object Windows.Thickness 0, ($Px * 0.25), 0, ($Px * 0.35)
    return $b
}

function New-FlowTable($Rows, $Guide, [double]$Px) {
    $t = New-Object Windows.Documents.Table
    $t.CellSpacing = 0
    $t.BorderBrush = Get-PaperBrush $script:PaperLine; $t.BorderThickness = New-Object Windows.Thickness 1, 1, 0, 0
    $t.Margin = New-Object Windows.Thickness 0, ($Px * 0.2), 0, ($Px * 0.6)
    $cols = 1; foreach ($r in $Rows) { $cols = [Math]::Max($cols, $r.Count) }
    for ($c = 0; $c -lt $cols; $c++) { $t.Columns.Add((New-Object Windows.Documents.TableColumn)) }
    $group = New-Object Windows.Documents.TableRowGroup
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        $row = New-Object Windows.Documents.TableRow
        if ($r -eq 0) { $row.Background = Get-PaperBrush $script:PaperBand; $row.FontWeight = 'Bold' }
        for ($c = 0; $c -lt $cols; $c++) {
            $text = if ($c -lt $Rows[$r].Count) { $Rows[$r][$c] } else { '' }
            $cell = New-Object Windows.Documents.TableCell (New-FlowPara $text $Guide $Px)
            $cell.BorderBrush = Get-PaperBrush $script:PaperLine; $cell.BorderThickness = New-Object Windows.Thickness 0, 0, 1, 1
            $cell.Padding = New-Object Windows.Thickness ($Px * 0.45), ($Px * 0.2), ($Px * 0.45), ($Px * 0.2)
            $row.Cells.Add($cell)
        }
        $group.Rows.Add($row)
    }
    $t.RowGroups.Add($group)
    return $t
}

function New-GuideDocument($Guide, [double]$PageWidth, [double]$PageHeight, [Windows.Thickness]$Padding) {
    <# The whole guide as a flow document. $script:FlowHeads gets each how-to's heading, so the preview can show it. #>
    $script:FlowHeads = @{}
    $pt = Get-PointSize $Guide; $px = $pt * 96 / 72
    $accent = $script:AccentColour
    $doc = New-Object Windows.Documents.FlowDocument
    $doc.FontFamily = New-Object Windows.Media.FontFamily $Guide.Font
    $doc.FontSize = $px; $doc.LineHeight = $px * 1.3
    $doc.Foreground = Get-PaperBrush $script:PaperInk; $doc.Background = [Windows.Media.Brushes]::White
    $doc.PageWidth = $PageWidth; $doc.ColumnWidth = $PageWidth
    if ($PageHeight -gt 0) { $doc.PageHeight = $PageHeight }
    $doc.PagePadding = $Padding
    $doc.TextAlignment = 'Left'
    $room = $PageWidth - $Padding.Left - $Padding.Right
    $maxH = if ($PageHeight -gt 0) { ($PageHeight - $Padding.Top - $Padding.Bottom) * 0.62 } else { 640 }

    # The front: title, the line under it, the words to start with and the list of how-tos.
    $doc.Blocks.Add((New-FlowPara (Get-GuideTitle $Guide) $Guide ($px * 2) -Bold -Colour $accent -After ($px * 0.2)))
    if ($Guide.Subtitle.Trim()) { $doc.Blocks.Add((New-FlowPara $Guide.Subtitle.Trim() $Guide ($px * 1.15) -Colour $script:PaperSoft -After ($px * 0.6))) }
    foreach ($para in ($Guide.Intro.Trim() -split "(?:`r?`n){2,}" | Where-Object { $_.Trim() })) { $doc.Blocks.Add((New-FlowPara $para.Trim() $Guide $px -After ($px * 0.5))) }
    $named = @($Guide.Sections | Where-Object { $_.Heading.Trim() })
    if ($Guide.Contents -and $named.Count -ge 2) {
        $doc.Blocks.Add((New-FlowPara 'In this guide' $Guide ($px * 1.1) -Bold -Colour $accent -Before ($px * 0.4) -After ($px * 0.2)))
        $list = New-Object Windows.Documents.List
        $list.MarkerStyle = 'Disc'; $list.Margin = New-Object Windows.Thickness 0, 0, 0, ($px * 0.5); $list.Padding = New-Object Windows.Thickness ($px * 1.3), 0, 0, 0
        foreach ($s in $named) { $list.ListItems.Add((New-Object Windows.Documents.ListItem (New-FlowPara $s.Heading.Trim() $Guide $px -After ($px * 0.15)))) }
        $doc.Blocks.Add($list)
    }

    $first = $true
    foreach ($s in $Guide.Sections) {
        $numberRoom = $px * 2.4
        if ($s.Heading.Trim()) {
            $h = New-FlowPara $s.Heading.Trim() $Guide ($px * 1.45) -Bold -Colour $accent -Before ($px * 1.1) -After ($px * 0.6)
            $h.BorderBrush = Get-PaperBrush $accent; $h.BorderThickness = New-Object Windows.Thickness 0, 0, 0, 2.5
            $h.Padding = New-Object Windows.Thickness 0, 0, 0, ($px * 0.2)
            $h.KeepWithNext = $true
            if ($Guide.NewPage -and -not $first) { $h.BreakPageBefore = $true }
            $doc.Blocks.Add($h)
            $script:FlowHeads[$s.Id] = $h
        }
        $first = $false
        $n = 0
        foreach ($t in $s.Steps) {
            switch ($t.Kind) {
                'Step' {
                    $n++
                    $table = New-Object Windows.Documents.Table
                    $table.CellSpacing = 0; $table.Margin = New-Object Windows.Thickness 0, 0, 0, ($px * 0.55)
                    $c1 = New-Object Windows.Documents.TableColumn; $c1.Width = New-Object Windows.GridLength $numberRoom
                    $table.Columns.Add($c1); $table.Columns.Add((New-Object Windows.Documents.TableColumn))
                    $badge = New-Object Windows.Controls.Border
                    $badge.Width = $px * 1.75; $badge.Height = $px * 1.75; $badge.CornerRadius = New-Object Windows.CornerRadius ($px * 0.4)
                    $badge.Background = Get-PaperBrush $accent; $badge.HorizontalAlignment = 'Left'
                    $num = New-Object Windows.Controls.TextBlock
                    $num.Text = "$n"; $num.Foreground = [Windows.Media.Brushes]::White; $num.FontWeight = 'Bold'; $num.FontSize = $px * 1.0
                    $num.FontFamily = $doc.FontFamily; $num.HorizontalAlignment = 'Center'; $num.VerticalAlignment = 'Center'
                    $badge.Child = $num
                    $cell1 = New-Object Windows.Documents.TableCell (New-Object Windows.Documents.BlockUIContainer $badge)
                    $cell2 = New-Object Windows.Documents.TableCell
                    $cell2.Padding = New-Object Windows.Thickness 0, ($px * 0.12), 0, 0
                    if ($t.Text.Trim()) { $cell2.Blocks.Add((New-FlowPara $t.Text.TrimEnd() $Guide $px)) }
                    $pic = New-FlowPicture $Guide $t ($room - $numberRoom) $maxH $px
                    if ($pic) { $cell2.Blocks.Add($pic) }
                    if (-not $cell2.Blocks.Count) { $cell2.Blocks.Add((New-Object Windows.Documents.Paragraph)) }
                    $row = New-Object Windows.Documents.TableRow; $row.Cells.Add($cell1); $row.Cells.Add($cell2)
                    $g = New-Object Windows.Documents.TableRowGroup; $g.Rows.Add($row); $table.RowGroups.Add($g)
                    $doc.Blocks.Add($table)
                }
                'Note' {
                    $box = New-Object Windows.Documents.Section
                    $box.Background = Get-PaperBrush $script:PaperBand
                    $box.BorderBrush = Get-PaperBrush $accent; $box.BorderThickness = New-Object Windows.Thickness ($px * 0.3), 0, 0, 0
                    $box.Padding = New-Object Windows.Thickness ($px * 0.8), ($px * 0.5), ($px * 0.8), ($px * 0.5)
                    $box.Margin = New-Object Windows.Thickness 0, ($px * 0.2), 0, ($px * 0.7)
                    if ($t.Text.Trim()) { $box.Blocks.Add((New-FlowPara $t.Text.TrimEnd() $Guide $px)) }
                    $pic = New-FlowPicture $Guide $t ($room - $px * 2) $maxH $px
                    if ($pic) { $box.Blocks.Add($pic) }
                    if ($box.Blocks.Count) { $doc.Blocks.Add($box) }
                }
                'Table' {
                    $rows = Split-TableText $t.Text
                    if ($rows.Count) { $doc.Blocks.Add((New-FlowTable $rows $Guide $px)) }
                    $pic = New-FlowPicture $Guide $t $room $maxH $px
                    if ($pic) { $doc.Blocks.Add($pic) }
                }
                default {
                    if ($t.Text.Trim()) { $doc.Blocks.Add((New-FlowPara $t.Text.TrimEnd() $Guide $px -After ($px * 0.45))) }
                    $pic = New-FlowPicture $Guide $t $room $maxH $px
                    if ($pic) { $doc.Blocks.Add($pic) }
                }
            }
        }
    }

    if ($Guide.Notes.Trim()) {
        $h = New-FlowPara 'Notes' $Guide ($px * 1.45) -Bold -Colour $accent -Before ($px * 1.1) -After ($px * 0.6)
        $h.BorderBrush = Get-PaperBrush $accent; $h.BorderThickness = New-Object Windows.Thickness 0, 0, 0, 2.5
        $h.Padding = New-Object Windows.Thickness 0, 0, 0, ($px * 0.2); $h.KeepWithNext = $true
        $doc.Blocks.Add($h)
        foreach ($line in ($Guide.Notes.Trim() -split "`r?`n" | Where-Object { $_.Trim() })) { $doc.Blocks.Add((New-FlowPara $line.Trim() $Guide $px -After ($px * 0.4))) }
    }
    return $doc
}

function Get-PrintPadding { return (New-Object Windows.Thickness 72, 68, 72, 92) }

function Send-GuideToPrinter($Guide, [switch]$Pdf) {
    <# Print (the Print box first), or straight to Microsoft Print to PDF, which asks where to save. #>
    $pd = New-Object Windows.Controls.PrintDialog
    if ($Pdf) {
        try {
            $server = New-Object System.Printing.LocalPrintServer
            $pd.PrintQueue = $server.GetPrintQueue('Microsoft Print to PDF')
        } catch {
            [void](Show-AppMessage "Microsoft Print to PDF isn't on this PC, so the guide can't be saved as a PDF this way. Save it as a Word document instead and save that as a PDF from Word, or print it to any PDF printer with Print..." 'Save as PDF')
            return $false
        }
        $ticket = $pd.PrintTicket
        $ticket.PageMediaSize = if ($Guide.Paper -eq 'Letter') { New-Object System.Printing.PageMediaSize ([System.Printing.PageMediaSizeName]::NorthAmericaLetter) } else { New-Object System.Printing.PageMediaSize ([System.Printing.PageMediaSizeName]::ISOA4) }
        $pd.PrintTicket = $ticket
    } elseif (-not $pd.ShowDialog()) { return $false }
    $w = $pd.PrintableAreaWidth; $h = $pd.PrintableAreaHeight
    if ($Pdf -or $w -lt 100 -or $h -lt 100) { $size = Get-PaperSize $Guide; $w = $size[0]; $h = $size[1] }
    $doc = New-GuideDocument $Guide $w $h (Get-PrintPadding)
    $paginator = ([Windows.Documents.IDocumentPaginatorSource]$doc).DocumentPaginator
    $paginator.PageSize = New-Object Windows.Size $w, $h
    $pages = New-Object HowToGuide.FooterPaginator $paginator, (Get-GuideTitle $Guide), $Guide.Font, 92
    $pd.PrintDocument($pages, (Get-GuideTitle $Guide))
    return $true
}

function ConvertTo-HtmlText([string]$Text) { return [Net.WebUtility]::HtmlEncode("$Text") }

function Get-DataUri([string]$Path) {
    $ext = [IO.Path]::GetExtension($Path).ToLowerInvariant().TrimStart('.')
    $mime = switch ($ext) { 'jpg' { 'image/jpeg' } 'jpeg' { 'image/jpeg' } 'gif' { 'image/gif' } 'bmp' { 'image/bmp' } default { 'image/png' } }
    return "data:$mime;base64,$([Convert]::ToBase64String([IO.File]::ReadAllBytes($Path)))"
}

function ConvertTo-HtmlGuideText([string]$Text, $Guide) {
    $b = New-Object Text.StringBuilder
    $lines = ("$Text" -replace "`r`n", "`n") -split "`n"
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($i) { [void]$b.Append('<br>') }
        foreach ($part in (Split-GuideText $lines[$i])) {
            $little = $null
            if ($part -match '^\[(.+)\]$') { $little = Find-Little $Guide $matches[1] }
            $path = if ($little) { Get-PicturePath $Guide $little.File }
            if ($path) { [void]$b.Append("<img class=""little"" alt=""$(ConvertTo-HtmlText $little.Name)"" src=""$(Get-DataUri $path)"">") }
            else { [void]$b.Append((ConvertTo-HtmlText $part)) }
        }
    }
    return $b.ToString()
}

function Get-HtmlPicture($Guide, $Step, [double]$Room) {
    $path = Get-PicturePath $Guide $Step.Picture
    if (-not $path) { return '' }
    $src = Get-PictureSource $path
    $w = if ($src) { [int](Get-PictureWidth $src $Room $Step.PicSize 700) } else { [int]$Room }
    return "<p class=""pic""><img src=""$(Get-DataUri $path)"" style=""width:$($w)px"" alt=""""></p>"
}

function Export-GuideHtml($Guide, [string]$Path) {
    $pt = Get-PointSize $Guide
    $accent = $script:AccentColour
    $room = 650.0
    $h = New-Object Text.StringBuilder
    $title = ConvertTo-HtmlText (Get-GuideTitle $Guide)
    [void]$h.Append(@"
<!DOCTYPE html>
<html lang="en-GB"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>$title</title>
<style>
  body { font-family: '$($Guide.Font)', Arial, sans-serif; font-size: $($pt)pt; line-height: 1.35; color: $script:PaperInk; background: #fff; margin: 0; }
  main { max-width: 760px; margin: 0 auto; padding: 32px 28px 60px; }
  h1 { color: $accent; font-size: 2em; margin: 0 0 .15em; }
  .sub { color: $script:PaperSoft; font-size: 1.15em; margin: 0 0 .8em; }
  h2 { color: $accent; font-size: 1.45em; border-bottom: 3px solid $accent; padding-bottom: .15em; margin: 1.3em 0 .6em; page-break-after: avoid; }
  h2.newpage { page-break-before: always; }
  .contents-head { color: $accent; font-weight: bold; font-size: 1.1em; margin: .8em 0 .2em; }
  .step { display: flex; gap: .7em; margin: 0 0 .7em; page-break-inside: avoid; }
  .num { flex: none; width: 1.75em; height: 1.75em; border-radius: .4em; background: $accent; color: #fff; font-weight: bold; display: flex; align-items: center; justify-content: center; }
  .step .body { padding-top: .12em; min-width: 0; }
  .step .body p { margin: 0 0 .3em; }
  .note { background: $script:PaperBand; border-left: .3em solid $accent; padding: .5em .8em; margin: .2em 0 .8em; page-break-inside: avoid; }
  .note p { margin: 0 0 .3em; }
  table { border-collapse: collapse; margin: .2em 0 .8em; }
  th, td { border: 1px solid $script:PaperLine; padding: .2em .45em; text-align: left; }
  th { background: $script:PaperBand; }
  .pic { margin: .25em 0 .5em; } .pic img { max-width: 100%; height: auto; }
  img.little { height: 1.5em; vertical-align: middle; margin: 0 .1em; }
  footer { color: $script:PaperSoft; font-size: 11pt; margin-top: 2em; }
  @page { margin: 18mm; }
</style></head><body><main>
<h1>$title</h1>
"@)
    if ($Guide.Subtitle.Trim()) { [void]$h.Append("<p class=""sub"">$(ConvertTo-HtmlGuideText $Guide.Subtitle.Trim() $Guide)</p>`n") }
    foreach ($para in ($Guide.Intro.Trim() -split "(?:`r?`n){2,}" | Where-Object { $_.Trim() })) { [void]$h.Append("<p>$(ConvertTo-HtmlGuideText $para.Trim() $Guide)</p>`n") }
    $named = @($Guide.Sections | Where-Object { $_.Heading.Trim() })
    if ($Guide.Contents -and $named.Count -ge 2) {
        [void]$h.Append("<p class=""contents-head"">In this guide</p><ul>")
        foreach ($s in $named) { [void]$h.Append("<li>$(ConvertTo-HtmlGuideText $s.Heading.Trim() $Guide)</li>") }
        [void]$h.Append("</ul>`n")
    }
    $first = $true
    foreach ($s in $Guide.Sections) {
        if ($s.Heading.Trim()) {
            $cls = if ($Guide.NewPage -and -not $first) { ' class="newpage"' } else { '' }
            [void]$h.Append("<h2$cls>$(ConvertTo-HtmlGuideText $s.Heading.Trim() $Guide)</h2>`n")
        }
        $first = $false
        $n = 0
        foreach ($t in $s.Steps) {
            $words = if ($t.Text.Trim()) { "<p>$(ConvertTo-HtmlGuideText $t.Text.TrimEnd() $Guide)</p>" } else { '' }
            switch ($t.Kind) {
                'Step' { $n++; [void]$h.Append("<div class=""step""><div class=""num"">$n</div><div class=""body"">$words$(Get-HtmlPicture $Guide $t ($room - 60))</div></div>`n") }
                'Note' { [void]$h.Append("<div class=""note"">$words$(Get-HtmlPicture $Guide $t ($room - 40))</div>`n") }
                'Table' {
                    $rows = Split-TableText $t.Text
                    if ($rows.Count) {
                        [void]$h.Append('<table>')
                        for ($r = 0; $r -lt $rows.Count; $r++) {
                            $tag = if ($r -eq 0) { 'th' } else { 'td' }
                            [void]$h.Append('<tr>')
                            foreach ($c in $rows[$r]) { [void]$h.Append("<$tag>$(ConvertTo-HtmlGuideText $c $Guide)</$tag>") }
                            [void]$h.Append('</tr>')
                        }
                        [void]$h.Append("</table>`n")
                    }
                    [void]$h.Append((Get-HtmlPicture $Guide $t $room))
                }
                default { [void]$h.Append("$words$(Get-HtmlPicture $Guide $t $room)`n") }
            }
        }
    }
    if ($Guide.Notes.Trim()) {
        [void]$h.Append("<h2>Notes</h2>`n")
        foreach ($line in ($Guide.Notes.Trim() -split "`r?`n" | Where-Object { $_.Trim() })) { [void]$h.Append("<p>$(ConvertTo-HtmlGuideText $line.Trim() $Guide)</p>`n") }
    }
    [void]$h.Append("<footer>Made with How-To Guide Maker</footer>`n</main></body></html>`n")
    [IO.File]::WriteAllText($Path, $h.ToString(), (New-Object Text.UTF8Encoding $false))
}

function ConvertTo-DocxRuns($Docx, [string]$Text, $Guide, [double]$Pt, [switch]$Bold, [string]$Colour) {
    $b = New-Object Text.StringBuilder
    $lines = ("$Text" -replace "`r`n", "`n") -split "`n"
    $col = if ($Colour) { $Colour.TrimStart('#') } else { $null }
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($i) { [void]$b.Append('<w:r><w:br/></w:r>') }
        foreach ($part in (Split-GuideText $lines[$i])) {
            $little = $null
            if ($part -match '^\[(.+)\]$') { $little = Find-Little $Guide $matches[1] }
            $path = if ($little) { Get-PicturePath $Guide $little.File }
            $pic = if ($path) { $Docx.Picture($path, [int]($Pt * 20 * 6), [int]($Pt * 20 * 1.5)) } else { '' }
            if ($pic) { [void]$b.Append($pic) } else { [void]$b.Append($Docx.Run($part, [bool]$Bold, 0, $col)) }
        }
    }
    return $b.ToString()
}

function Get-DocxPicture($Docx, $Guide, $Step, [int]$Room) {
    $path = Get-PicturePath $Guide $Step.Picture
    if (-not $path) { return '' }
    $src = Get-PictureSource $path
    $wPx = if ($src) { Get-PictureWidth $src ($Room / 15.0) $Step.PicSize (($Docx.PageHeight - 2 * [HowToGuide.Docx]::Margin) * 0.55 / 15.0) } else { $Room / 15.0 }
    $run = $Docx.Picture($path, [int]($wPx * 15), [int](($Docx.PageHeight - 2 * [HowToGuide.Docx]::Margin) * 0.55))
    if (-not $run) { return '' }
    return $Docx.Para($run, $null, $null, $false, $false, 60, 120)
}

function Export-GuideWord($Guide, [string]$Path) {
    $pt = Get-PointSize $Guide
    $d = New-Object HowToGuide.Docx
    $d.Accent = $script:AccentColour.TrimStart('#'); $d.Band = $script:PaperBand.TrimStart('#'); $d.Soft = $script:PaperSoft.TrimStart('#')
    $d.FontName = $Guide.Font; $d.FontSize = $pt; $d.Letter = ($Guide.Paper -eq 'Letter'); $d.Footer = Get-GuideTitle $Guide
    $d.Add($d.Para($d.Run((Get-GuideTitle $Guide)), 'Title'))
    if ($Guide.Subtitle.Trim()) { $d.Add($d.Para((ConvertTo-DocxRuns $d $Guide.Subtitle.Trim() $Guide $pt), 'Subtitle')) }
    foreach ($para in ($Guide.Intro.Trim() -split "(?:`r?`n){2,}" | Where-Object { $_.Trim() })) { $d.Add($d.Para((ConvertTo-DocxRuns $d $para.Trim() $Guide $pt))) }
    $named = @($Guide.Sections | Where-Object { $_.Heading.Trim() })
    if ($Guide.Contents -and $named.Count -ge 2) {
        $d.Add($d.Para($d.Run('In this guide', $true, $pt * 1.1, $d.Accent), $null, $null, $true, $false, 200, 80))
        foreach ($s in $named) { $d.Add($d.Para((ConvertTo-DocxRuns $d "$([char]0x2022)  $($s.Heading.Trim())" $Guide $pt), $null, $null, $false, $false, 0, 60)) }
    }
    $numberWidth = [int]($pt * 20 * 2.4)
    $first = $true
    foreach ($s in $Guide.Sections) {
        if ($s.Heading.Trim()) { $d.Add($d.Para((ConvertTo-DocxRuns $d $s.Heading.Trim() $Guide ($pt * 1.45)), 'Heading1', $null, $true, ($Guide.NewPage -and -not $first))) }
        $first = $false
        $n = 0
        foreach ($t in $s.Steps) {
            $words = if ($t.Text.Trim()) { $d.Para((ConvertTo-DocxRuns $d $t.Text.TrimEnd() $Guide $pt), $null, $null, $false, $false, 0, 60) } else { '' }
            switch ($t.Kind) {
                'Step' { $n++; $d.Add($d.Step($n, $words + (Get-DocxPicture $d $Guide $t ($d.TextWidth - $numberWidth - 200)), $numberWidth)) }
                'Note' { $d.Add($d.Note($words + (Get-DocxPicture $d $Guide $t ($d.TextWidth - 600)))) }
                'Table' {
                    $rows = Split-TableText $t.Text
                    if ($rows.Count) {
                        $cells = New-Object 'System.Collections.Generic.List[string[]]'
                        for ($r = 0; $r -lt $rows.Count; $r++) {
                            $cells.Add([string[]]@($rows[$r] | ForEach-Object { $d.Para((ConvertTo-DocxRuns $d $_ $Guide $pt -Bold:($r -eq 0)), $null, $null, $false, $false, 0, 0) }))
                        }
                        $d.Add($d.Grid($cells, $true))
                    }
                    $d.Add((Get-DocxPicture $d $Guide $t $d.TextWidth))
                }
                default { if ($words) { $d.Add($words) }; $d.Add((Get-DocxPicture $d $Guide $t $d.TextWidth)) }
            }
        }
    }
    if ($Guide.Notes.Trim()) {
        $d.Add($d.Para($d.Run('Notes'), 'Heading1', $null, $true))
        foreach ($line in ($Guide.Notes.Trim() -split "`r?`n" | Where-Object { $_.Trim() })) { $d.Add($d.Para((ConvertTo-DocxRuns $d $line.Trim() $Guide $pt))) }
    }
    $d.Save($Path)
}
#endregion PAGES

#region WORD-IMPORT
# ---------------------------------------------------------------------------
#  Reading a guide typed in Word (.docx; .doc through Word when it's installed).
#  The Word file is only read, never changed.
# ---------------------------------------------------------------------------
function ConvertFrom-OldDoc([string]$Path) {
    <# An old .doc saved as a .docx in a temporary folder by Word itself; the new path, or throws. #>
    $tmp = Join-Path ([IO.Path]::GetTempPath()) "HowToGuide-$(New-Id).docx"
    $word = $null; $doc = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false; $word.DisplayAlerts = 0
        $doc = $word.Documents.Open($Path, $false, $true, $false)
        $doc.SaveAs2([ref]$tmp, [ref]16)
        return $tmp
    } catch {
        throw "Old .doc files need Word to read them, and Word couldn't open this one. Open it in Word or LibreOffice, save it as .docx, then read that in."
    } finally {
        if ($doc) { try { $doc.Close([ref]$false) } catch { Write-Verbose 'already closed' } }
        if ($word) { try { $word.Quit() } catch { Write-Verbose 'already gone' }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    }
}

function Test-WordHeading($Para, [string]$Text, [bool]$HasPicture, $Ns) {
    $style = "$($Para.SelectSingleNode('w:pPr/w:pStyle/@w:val', $Ns).Value)"
    if ($style -match '^(Heading|Title|Kop|berschrift|Titre|Titolo|T.tulo)') { return $true }
    if ($HasPicture -or -not $Text.Trim() -or $Text.Trim().Length -gt 80) { return $false }
    if ($Text.Trim() -match '^How to\b') { return $true }
    $runs = @($Para.SelectNodes('.//w:r[w:t]', $Ns) | Where-Object { $_.InnerText.Trim() })
    if (-not $runs.Count) { return $false }
    foreach ($r in $runs) {
        $b = $r.SelectSingleNode('w:rPr/w:b', $Ns)
        if (-not $b) { return $false }
        $v = "$($b.GetAttribute('val', $Ns.LookupNamespace('w')))"
        if ($v -in '0', 'false') { return $false }
    }
    return (-not $Text.Trim().EndsWith('.'))
}

function Read-WordGuide([string]$Path) {
    <# A new guide (not saved yet) from a Word document, and how much was read: @{ Guide; Pictures; Little }. #>
    $file = $Path; $made = $null
    if ([IO.Path]::GetExtension($Path) -ieq '.doc') { $made = ConvertFrom-OldDoc $Path; $file = $made }
    $zip = $null
    $guide = New-Guide ([IO.Path]::GetFileNameWithoutExtension($Path))
    $result = @{ Guide = $guide; Pictures = 0; Little = 0 }
    try {
        $zip = [IO.Compression.ZipFile]::OpenRead($file)
        $entry = $zip.GetEntry('word/document.xml')
        if (-not $entry) { throw "That file isn't a Word document Word 2007 or later can open (it has no word/document.xml)." }
        $read = { param($e) $sr = New-Object IO.StreamReader $e.Open(); try { $sr.ReadToEnd() } finally { $sr.Close() } }
        $xml = New-Object Xml.XmlDocument; $xml.LoadXml((& $read $entry))
        $ns = New-Object Xml.XmlNamespaceManager $xml.NameTable
        $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        $ns.AddNamespace('v', 'urn:schemas-microsoft-com:vml')
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        # The document's pictures, by their relationship id.
        $media = @{}
        $relEntry = $zip.GetEntry('word/_rels/document.xml.rels')
        if ($relEntry) {
            $rels = New-Object Xml.XmlDocument; $rels.LoadXml((& $read $relEntry))
            foreach ($rel in $rels.DocumentElement.ChildNodes) {
                if ("$($rel.Type)" -notlike '*/image') { continue }
                $target = "$($rel.Target)" -replace '\\', '/'
                $name = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { "word/$target" }
                $media[$rel.Id] = $name
            }
        }
        $saved = @{}   # Word picture -> file name in the guide
        $getPicture = {
            param([string]$RelId)
            if (-not $media.ContainsKey($RelId)) { return $null }
            if ($saved.ContainsKey($RelId)) { return $saved[$RelId] }
            $e = $zip.GetEntry($media[$RelId])
            if (-not $e) { return $null }
            $tmp = Join-Path ([IO.Path]::GetTempPath()) "HowToGuide-$(New-Id)$([IO.Path]::GetExtension($media[$RelId]))"
            try {
                $in = $e.Open(); $out = [IO.File]::Create($tmp)
                try { $in.CopyTo($out) } finally { $out.Close(); $in.Close() }
                $n = Add-PictureFile $guide $tmp
            } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
            $saved[$RelId] = $n
            return $n
        }

        # Paragraphs and tables in order. A table row with just a number on the left is a numbered step, a table of
        # one box is a note, and other tables holding pictures are read as their paragraphs (they're for laying out).
        $blocks = New-Object System.Collections.ArrayList
        $script:WordGroup = 0
        $cellText = { param($Cell) (@($Cell.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join '').Trim() }
        $walk = {
            param($Node, [string]$Kind, [int]$Group)
            foreach ($c in $Node.ChildNodes) {
                switch ($c.LocalName) {
                    'p' { [void]$blocks.Add([pscustomobject]@{ Node = $c; Kind = $Kind; Group = $Group }) }
                    'tbl' {
                        $rows = @($c.SelectNodes('w:tr', $ns))
                        $cells = @($c.SelectNodes('w:tr/w:tc', $ns))
                        $numbered = $rows.Count -and @($rows | Where-Object {
                                $tcs = @($_.SelectNodes('w:tc', $ns))
                                -not ($tcs.Count -eq 2 -and (& $cellText $tcs[0]) -match '^\d{1,3}[.)]?$')
                            }).Count -eq 0
                        if ($numbered) {
                            foreach ($tr in $rows) { $script:WordGroup++; & $walk (@($tr.SelectNodes('w:tc', $ns))[1]) 'Step' $script:WordGroup }
                        } elseif ($cells.Count -eq 1) {
                            $script:WordGroup++; & $walk $cells[0] 'Note' $script:WordGroup
                        } elseif ($c.SelectSingleNode('.//a:blip | .//v:imagedata', $ns)) {
                            foreach ($tc in $cells) { & $walk $tc $Kind 0 }
                        } else { [void]$blocks.Add([pscustomobject]@{ Node = $c; Kind = 'Table'; Group = 0 }) }
                    }
                    'sdt' { $content = $c.SelectSingleNode('w:sdtContent', $ns); if ($content) { & $walk $content $Kind $Group } }
                    'customXml' { & $walk $c $Kind $Group }
                }
            }
        }
        & $walk $xml.SelectSingleNode('/w:document/w:body', $ns) '' 0
        # When the steps are numbered in tables (as this app writes them), other lines are plain text, not steps.
        $tableSteps = [bool]@($blocks | Where-Object { $_.Kind -eq 'Step' -and $_.Group }).Count

        $section = $null
        $titleTaken = $false
        $littleCount = 0
        $inList = $false      # inside a list of the how-tos at the start (left out: the guide makes its own)
        $inNotes = $false     # after a Notes heading: the lines go in the guide's notes
        $lastGroup = 0; $lastStep = $null
        foreach ($blk in $blocks) {
            $b = $blk.Node
            if ($blk.Kind -eq 'Table') {
                $lines = foreach ($tr in $b.SelectNodes('w:tr', $ns)) { (@($tr.SelectNodes('w:tc', $ns) | ForEach-Object { (& $cellText $_) -replace '\|', '/' }) -join ' | ') }
                $lines = @($lines | Where-Object { $_ -replace '[\s|]', '' })
                if (-not $lines.Count) { continue }
                if (-not $section) { $section = New-Section ''; [void]$guide.Sections.Add($section) }
                [void]$section.Steps.Add((New-Step 'Table' ($lines -join "`r`n")))
                $inNotes = $false; $lastStep = $null
                continue
            }
            # The paragraph's words and pictures, in order.
            $bits = New-Object System.Collections.ArrayList
            foreach ($n in $b.SelectNodes('.//w:t | .//w:tab | .//w:br | .//w:cr | .//a:blip | .//v:imagedata', $ns)) {
                switch ($n.LocalName) {
                    't' { [void]$bits.Add(@('t', $n.InnerText)) }
                    'tab' { [void]$bits.Add(@('t', "`t")) }
                    { $_ -in 'br', 'cr' } { if ("$($n.GetAttribute('type', $ns.LookupNamespace('w')))" -ne 'page') { [void]$bits.Add(@('t', "`n")) } }
                    'blip' { $id = $n.GetAttribute('embed', $ns.LookupNamespace('r')); if ($id) { [void]$bits.Add(@('p', $id)) } }
                    'imagedata' { $id = $n.GetAttribute('id', $ns.LookupNamespace('r')); if ($id) { [void]$bits.Add(@('p', $id)) } }
                }
            }
            $plain = (@($bits | Where-Object { $_[0] -eq 't' } | ForEach-Object { $_[1] }) -join '')
            $hasPic = [bool]@($bits | Where-Object { $_[0] -eq 'p' }).Count
            if (-not $plain.Trim() -and -not $hasPic) { continue }
            $style = "$($b.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns).Value)"
            $isList = [bool]$b.SelectSingleNode('w:pPr/w:numPr', $ns) -or $plain.Trim() -match '^[•·\-\*]\s'
            if (-not $blk.Group) {
                if (-not $titleTaken -and $style -match '^Title' -and $plain.Trim()) { $guide.Title = $plain.Trim(); $titleTaken = $true; continue }
                if ($style -match '^Subtitle' -and $plain.Trim() -and -not $guide.Subtitle) { $guide.Subtitle = $plain.Trim(); continue }
                if ($plain.Trim() -match '^(In this guide|Contents)$' -and -not $hasPic) { $inList = $true; continue }
                if ($inList -and $isList -and -not $hasPic) { continue }
                $inList = $false
                if (Test-WordHeading $b $plain $hasPic $ns) {
                    $inNotes = $plain.Trim() -match '^Notes?:?$'
                    if (-not $inNotes) { $section = New-Section ($plain.Trim() -replace '\s+', ' '); [void]$guide.Sections.Add($section) }
                    $lastStep = $null
                    continue
                }
                if ($inNotes -and -not $hasPic) { $guide.Notes = (@($guide.Notes, $plain.Trim()) | Where-Object { $_ }) -join "`r`n"; continue }
                if (-not $section -and -not $hasPic) { $guide.Intro = (@($guide.Intro, $plain.Trim()) | Where-Object { $_ }) -join "`r`n`r`n"; continue }
            }
            # Words with pictures: a picture with words on both sides becomes a little picture in the line;
            # any other picture goes with the step (and a second one makes a step of its own).
            $text = New-Object Text.StringBuilder
            $stepPics = New-Object System.Collections.ArrayList
            for ($i = 0; $i -lt $bits.Count; $i++) {
                $bit = $bits[$i]
                if ($bit[0] -eq 't') { [void]$text.Append($bit[1]); continue }
                $before = $text.ToString().Trim()
                $after = (@($bits | Select-Object -Skip ($i + 1) | Where-Object { $_[0] -eq 't' } | ForEach-Object { $_[1] }) -join '').Trim()
                $name = & $getPicture $bit[1]
                if (-not $name) { continue }
                if ($before -and $after) {
                    $existing = $guide.Little | Where-Object { $_.File -eq $name } | Select-Object -First 1
                    if (-not $existing) {
                        $littleCount++
                        $existing = [pscustomobject]@{ Name = "Picture $littleCount"; File = $name }
                        [void]$guide.Little.Add($existing)
                    }
                    [void]$text.Append(" [$($existing.Name)] ")
                } else { [void]$stepPics.Add($name) }
            }
            $words = ($text.ToString() -replace '[ \t]{2,}', ' ' -replace ' *\n *', "`n" -replace ' +([.,;:!?])', '$1').Trim()
            if (-not $section) { $section = New-Section ''; [void]$guide.Sections.Add($section) }
            if ($blk.Group -and $blk.Group -eq $lastGroup -and $lastStep) {
                # More of the same numbered step or note (another paragraph in its box).
                if ($words) { $lastStep.Text = (@($lastStep.Text, ($words -replace "`n", "`r`n")) | Where-Object { $_ }) -join "`r`n" }
                foreach ($p in $stepPics) { if (-not $lastStep.Picture) { $lastStep.Picture = $p } else { $s2 = New-Step 'Text' ''; $s2.Picture = $p; [void]$section.Steps.Add($s2) } }
                continue
            }
            if (-not $words -and $stepPics.Count -and -not $blk.Group) {
                # A picture on its own goes with the step before it, when that step has no picture yet.
                $last = if ($section.Steps.Count) { $section.Steps[$section.Steps.Count - 1] } else { $null }
                if ($last -and -not $last.Picture) { $last.Picture = $stepPics[0]; $stepPics.RemoveAt(0) }
            }
            if ($words -or $stepPics.Count) {
                $kind = if ($blk.Kind) { $blk.Kind } elseif ($tableSteps -and -not $isList) { 'Text' } else { 'Step' }
                $step = New-Step $kind ($words -replace "`n", "`r`n")
                if ($stepPics.Count) { $step.Picture = $stepPics[0]; $stepPics.RemoveAt(0) }
                [void]$section.Steps.Add($step)
                $lastStep = $step; $lastGroup = $blk.Group
                foreach ($extra in $stepPics) { $s2 = New-Step 'Text' ''; $s2.Picture = $extra; [void]$section.Steps.Add($s2) }
            }
        }
        # Small pictures (such as buttons) go in small; big ones medium.
        foreach ($s in $guide.Sections) {
            foreach ($t in $s.Steps) {
                if (-not $t.Picture) { continue }
                $src = Get-PictureSource (Get-PicturePath $guide $t.Picture)
                if ($src -and $src.PixelWidth -le 200 -and $src.PixelHeight -le 200) { $t.PicSize = 'Small' }
            }
        }
        $result.Pictures = @($saved.Values | Where-Object { $_ }).Count
        $result.Little = $littleCount
        if (-not $guide.Sections.Count) { [void]$guide.Sections.Add((New-Section '')) }
        return $result
    } finally {
        if ($zip) { $zip.Dispose() }
        if ($made) { Remove-Item -LiteralPath $made -Force -ErrorAction SilentlyContinue }
    }
}
#endregion WORD-IMPORT

#region FORMS
# ---------------------------------------------------------------------------
#  Little pictures, Settings, saving files and backups
# ---------------------------------------------------------------------------
function Get-SavePath([string]$Title, [string]$Filter, [string]$Name, [string]$Path) {
    if ($Path) { return $Path }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = $Title; $dlg.Filter = $Filter; $dlg.FileName = ($Name -replace '[\\/:*?"<>|]', '-')
    if ($dlg.ShowDialog($script:Window)) { return $dlg.FileName }
    return $null
}

$script:LittleXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="640" Height="600" MinWidth="520" MinHeight="420" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel Margin="22,16,22,16">
    <TextBlock DockPanel.Dock="Top" TextWrapping="Wrap" LineHeight="20" Foreground="{Soft}">
      Little pictures sit in the middle of a line, such as a remote control's buttons. Give each one a short name, then type the name in square brackets in any step, such as <Run Foreground="{Ink}" FontWeight="SemiBold">Press the [Play] button</Run>.
    </TextBlock>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,14,0,0">
      <Button x:Name="LpClose" DockPanel.Dock="Right" Content="Close" MinWidth="90" Margin="0" IsCancel="True"/>
      <TextBlock x:Name="LpMessage" VerticalAlignment="Center" TextWrapping="Wrap" Margin="0,0,12,0"/>
    </DockPanel>
    <WrapPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
      <Button x:Name="LpAdd" Content="Add from a file..." Style="{StaticResource Accent}"/>
      <Button x:Name="LpPaste" Content="Paste a picture"/>
      <Button x:Name="LpRemove" Content="Remove" IsEnabled="False"/>
    </WrapPanel>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
      <TextBlock Text="Name" VerticalAlignment="Center" Margin="0,0,10,0"/>
      <Button x:Name="LpRename" DockPanel.Dock="Right" Content="Rename" Margin="8,0,0,0" IsEnabled="False"/>
      <TextBox x:Name="LpName" Height="32" IsEnabled="False"/>
    </DockPanel>
    <ListBox x:Name="LpList" Style="{StaticResource MiniList}" Margin="0,14,0,0">
      <ListBox.ItemTemplate><DataTemplate>
        <DockPanel>
          <Border Width="64" Height="44" Background="#FFFFFF" CornerRadius="4" Margin="0,0,14,0" Padding="3">
            <Image Source="{Binding Picture}" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality"/>
          </Border>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="{Binding Token}" FontWeight="SemiBold" FontSize="15"/>
            <TextBlock Text="{Binding Used}" Foreground="{Soft}" FontSize="12"/>
          </StackPanel>
        </DockPanel>
      </DataTemplate></ListBox.ItemTemplate>
    </ListBox>
  </DockPanel>
</Window>
'@

function Get-LittleUse($Guide, [string]$Name) {
    $n = 0
    $rx = [regex]::new('\[' + [regex]::Escape($Name) + '\]', 'IgnoreCase')
    foreach ($s in $Guide.Sections) { $n += $rx.Matches($s.Heading).Count; foreach ($t in $s.Steps) { $n += $rx.Matches($t.Text).Count } }
    foreach ($v in $Guide.Intro, $Guide.Notes, $Guide.Subtitle) { $n += $rx.Matches($v).Count }
    return $n
}

function Get-FreeLittleName($Guide, [string]$Base = 'Picture') {
    for ($i = 1; ; $i++) { $n = "$Base $i"; if (-not (Find-Little $Guide $n)) { return $n } }
}

function Show-LittlePictures {
    <# The guide's little pictures: add, paste, rename (the steps are changed to the new name too) and remove. #>
    $g = $script:Guide
    if (-not $g) { return }
    $w = New-XamlWindow $script:LittleXaml $script:Window
    $w.Title = "Little pictures - $(Get-GuideTitle $g)"
    $f = @{}
    foreach ($n in 'LpList', 'LpName', 'LpRename', 'LpAdd', 'LpPaste', 'LpRemove', 'LpClose', 'LpMessage') { $f[$n] = $w.FindName($n) }
    $script:LpForm = $f
    $show = {
        param([string]$Pick)
        $items = foreach ($l in $g.Little) {
            $u = Get-LittleUse $g $l.Name
            [pscustomobject]@{ Little = $l; Token = "[$($l.Name)]"; Picture = [Windows.Media.ImageSource](Get-PictureSource (Get-PicturePath $g $l.File)); Used = $(if ($u) { "In the guide $(Format-Plural $u 'time')" } else { 'Not in the guide yet' }) }
        }
        $f.LpList.ItemsSource = @($items)
        if ($Pick) { $f.LpList.SelectedItem = @($items | Where-Object { $_.Little.Name -eq $Pick } | Select-Object -First 1)[0] }
    }
    $say = { param([string]$Text, [string]$Tone = 'Good') $f.LpMessage.Foreground = Get-Brush $Tone; $f.LpMessage.Text = $Text }
    $added = {
        param([string]$File)
        if (-not $File) { & $say "That isn't a picture this can read." 'Bad'; return }
        $name = Get-FreeLittleName $g
        [void]$g.Little.Add([pscustomobject]@{ Name = $name; File = $File })
        Save-Guide $g
        & $show $name
        $f.LpName.Focus() | Out-Null; $f.LpName.SelectAll()
        & $say "Added as [$name]. Type a better name, such as Play, and press Rename."
    }
    $f.LpList.Add_SelectionChanged({
            $it = $f.LpList.SelectedItem
            $f.LpName.IsEnabled = [bool]$it; $f.LpRename.IsEnabled = [bool]$it; $f.LpRemove.IsEnabled = [bool]$it
            $f.LpName.Text = if ($it) { $it.Little.Name } else { '' }
        })
    $f.LpAdd.Add_Click({
            foreach ($p in (Select-PictureFile 'Pick little pictures' -Many)) { & $added (Add-PictureFile $g $p) }
        })
    $f.LpPaste.Add_Click({
            if (-not (Test-ClipboardPicture)) { & $say 'There''s no picture copied. Copy one first (or press Windows+Shift+S and drag round part of the screen).' 'Warn'; return }
            & $added (Get-ClipboardPicture $g)
        })
    $f.LpRename.Add_Click({
            $it = $f.LpList.SelectedItem; if (-not $it) { return }
            $new = ($f.LpName.Text -replace '[\[\]\r\n]', '').Trim()
            if (-not $new) { & $say 'Type a name first, such as Play.' 'Bad'; return }
            if ($new.Length -gt 40) { & $say 'Keep the name short: 40 letters at most.' 'Bad'; return }
            $other = Find-Little $g $new
            if ($other -and $other -ne $it.Little) { & $say "There's already a little picture called [$new]." 'Bad'; return }
            $old = $it.Little.Name
            $rx = [regex]::new('\[' + [regex]::Escape($old) + '\]', 'IgnoreCase')
            $count = 0
            foreach ($s in $g.Sections) {
                $count += $rx.Matches($s.Heading).Count; $s.Heading = $rx.Replace($s.Heading, "[$new]")
                foreach ($t in $s.Steps) { $count += $rx.Matches($t.Text).Count; $t.Text = $rx.Replace($t.Text, "[$new]") }
            }
            foreach ($p in 'Intro', 'Notes', 'Subtitle') { $count += $rx.Matches($g.$p).Count; $g.$p = $rx.Replace($g.$p, "[$new]") }
            $it.Little.Name = $new
            Save-Guide $g
            & $show $new
            & $say $(if ($count) { "Renamed to [$new], and changed in the guide $(Format-Plural $count 'time')." } else { "Renamed to [$new]." })
            $script:LittleChanged = $true
        })
    $f.LpName.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; $f.LpRename.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Button]::ClickEvent))) } })
    $f.LpRemove.Add_Click({
            $it = $f.LpList.SelectedItem; if (-not $it) { return }
            $u = Get-LittleUse $g $it.Little.Name
            if ($u -and -not (Show-AppMessage "[$($it.Little.Name)] is in the guide $(Format-Plural $u 'time'). Remove it? Those places will show [$($it.Little.Name)] as words." 'Remove a little picture' 'Remove' 'Cancel' $w)) { return }
            [void]$g.Little.Remove($it.Little)
            Save-Guide $g
            & $show
            & $say "Removed [$($it.Little.Name)]."
        })
    $f.LpClose.Add_Click({ $w.Close() })
    & $show
    $script:LittleChanged = $true
    [void]$w.ShowDialog()
}

$script:SettingsXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="540" SizeToContent="Height" ResizeMode="NoResize" ShowInTaskbar="False" WindowStartupLocation="CenterOwner"
        FontFamily="Segoe UI" FontSize="14" Background="{Card}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <StackPanel Margin="22,8,22,16">
    <TextBlock Text="Look" Style="{StaticResource Section}"/>
    <StackPanel Orientation="Horizontal">
      <RadioButton x:Name="StLight" Content="Light" GroupName="Look" Margin="0,4,22,0"/>
      <RadioButton x:Name="StDark" Content="Dark" GroupName="Look" Margin="0,4,22,0"/>
      <RadioButton x:Name="StSystem" Content="The same as Windows" GroupName="Look" Margin="0,4,0,0"/>
    </StackPanel>
    <TextBlock Text="The look is used the next time the app starts. Printed guides are always black on white." Foreground="{Soft}" FontSize="12" Margin="0,10,0,0" TextWrapping="Wrap"/>
    <TextBlock Text="Your guides" Style="{StaticResource Section}"/>
    <TextBlock x:Name="StWhere" TextWrapping="Wrap" Foreground="{Soft}"/>
    <WrapPanel Margin="0,10,0,0"><Button x:Name="StOpen" Content="Open the guides folder" Style="{StaticResource Small}"/></WrapPanel>
    <DockPanel Margin="0,18,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="BtnSave" Content="Save" Style="{StaticResource Accent}" MinWidth="90" IsDefault="True"/>
        <Button x:Name="BtnClose" Content="Close" MinWidth="90" Margin="0" IsCancel="True"/>
      </StackPanel>
      <TextBlock x:Name="StMessage" VerticalAlignment="Center" TextWrapping="Wrap" Margin="0,0,12,0"/>
    </DockPanel>
  </StackPanel>
</Window>
'@

function Show-Settings {
    <# Settings: stays open after Save (house rule); Close shuts it. #>
    $w = New-XamlWindow $script:SettingsXaml $script:Window
    $w.Title = 'Settings'
    $f = @{}
    foreach ($n in 'StLight', 'StDark', 'StSystem', 'StWhere', 'StOpen', 'StMessage', 'BtnSave', 'BtnClose') { $f[$n] = $w.FindName($n) }
    switch ($script:Settings.Look) { 'Dark' { $f.StDark.IsChecked = $true } 'System' { $f.StSystem.IsChecked = $true } default { $f.StLight.IsChecked = $true } }
    $f.StWhere.Text = "Each guide is a folder of its own (its words and pictures) in $script:GuidesDir"
    foreach ($b in $f.StLight, $f.StDark, $f.StSystem) { $b.Add_Click({ $f.StMessage.Text = '' }) }
    $f.StOpen.Add_Click({ Start-Process explorer.exe -ArgumentList "`"$script:GuidesDir`"" })
    $f.BtnClose.Add_Click({ $w.Close() })
    $f.BtnSave.Add_Click({
            $script:Settings.Look = if ($f.StDark.IsChecked) { 'Dark' } elseif ($f.StSystem.IsChecked) { 'System' } else { 'Light' }
            Save-AppSetting
            $f.StMessage.Foreground = Get-Brush 'Good'
            $f.StMessage.Text = if ($script:Settings.Look -ne $script:StartLook) { 'Saved. The new look is used the next time the app starts.' } else { 'Saved.' }
        })
    [void]$w.ShowDialog()
}

function Save-GuideAs([string]$Kind, [string]$Path) {
    <# Word, PDF or web page. #>
    $g = $script:Guide
    if (-not $g) { return }
    Save-Guide $g
    $name = Get-GuideTitle $g
    switch ($Kind) {
        'Word' {
            $file = Get-SavePath 'Save the guide as a Word document' 'Word document (*.docx)|*.docx' "$name.docx" $Path
            if (-not $file) { return }
            Export-GuideWord $g $file
            Set-Status "Saved as a Word document: $file" 'Good'
            if (-not $Path) { Show-SavedFile $file }
        }
        'Html' {
            $file = Get-SavePath 'Save the guide as a web page' 'Web page (*.html)|*.html' "$name.html" $Path
            if (-not $file) { return }
            Export-GuideHtml $g $file
            Set-Status "Saved as a web page: $file" 'Good'
            if (-not $Path) { Show-SavedFile $file }
        }
        'Pdf' {
            if (Send-GuideToPrinter $g -Pdf) { Set-Status 'Sent to Microsoft Print to PDF: Windows asks where to save it.' 'Good' }
        }
    }
}

function Show-SavedFile([string]$File) {
    if (Show-AppMessage "Saved:`n$File" 'Saved' 'Open it' 'Close') { Start-Process -FilePath $File }
}

function New-BackupZip([string]$Path) {
    if ($script:Guide) { Save-Guide $script:Guide }
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($file in @(Get-ChildItem -LiteralPath $script:GuidesDir -File -Recurse)) {
            $rel = 'Guides/' + $file.FullName.Substring($script:GuidesDir.Length).TrimStart('\').Replace('\', '/')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $file.FullName, $rel)
        }
        if (Test-Path -LiteralPath $script:SettingsPath) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $script:SettingsPath, 'settings.json') }
    } finally { $zip.Dispose() }
}

function Save-Backup([string]$Path) {
    $file = Get-SavePath 'Save a backup' 'Backup (zip)|*.zip' "$script:AppName backup $((Get-Date).ToString('yyyy-MM-dd')).zip" $Path
    if (-not $file) { return }
    New-BackupZip $file
    Set-Status "Backup saved: $file ($(Format-Plural $script:Guides.Count 'guide'))." 'Good'
}

function Restore-Backup([string]$Path, [switch]$Yes) {
    $file = $Path
    if (-not $file) {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Restore a backup'; $dlg.Filter = 'Backup (zip)|*.zip'
        if (-not $dlg.ShowDialog($script:Window)) { return }
        $file = $dlg.FileName
    }
    $zip = $null
    try {
        $zip = [IO.Compression.ZipFile]::OpenRead($file)
        $entries = @($zip.Entries | Where-Object { $_.FullName -like 'Guides/*' -and $_.Name })
        $count = @($entries | Where-Object { $_.Name -eq 'guide.json' }).Count
        if (-not $count) { [void](Show-AppMessage "That zip isn't a $script:AppName backup (it has no guides in it)." 'Restore'); return }
        if (-not $Yes -and -not (Show-AppMessage "Put back the $(Format-Plural $count 'guide') in this backup? What you have now ($(Format-Plural $script:Guides.Count 'guide')) is replaced, but it's saved first in the Backups folder, just in case." 'Restore' 'Restore' 'Cancel')) { return }
        if (-not (Test-Path -LiteralPath $script:BackupsDir)) { New-Item -ItemType Directory -Path $script:BackupsDir -Force | Out-Null }
        $before = Join-Path $script:BackupsDir "Before restore $((Get-Date).ToString('yyyy-MM-dd HHmmss')).zip"
        New-BackupZip $before
        Get-ChildItem -LiteralPath $script:GuidesDir -Force | Remove-Item -Recurse -Force
        foreach ($e in $entries) {
            $rel = $e.FullName.Substring(7).Replace('/', '\')
            if ($rel -match '(^|\\)\.\.(\\|$)' -or [IO.Path]::IsPathRooted($rel)) { continue }   # never outside the guides folder
            $to = Join-Path $script:GuidesDir $rel
            $dir = Split-Path -Parent $to
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            [IO.Compression.ZipFileExtensions]::ExtractToFile($e, $to, $true)
        }
    } finally { if ($zip) { $zip.Dispose() } }
    $script:Guide = $null
    Read-Guides
    Show-Guides
    Set-Status "Restored $(Format-Plural $script:Guides.Count 'guide'). What you had before is in $before." 'Good'
}
#endregion FORMS

#region MAIN-WINDOW
# ---------------------------------------------------------------------------
#  Main window: guides and their how-tos on the left, the editor in the
#  middle, the guide as it will print on the right
# ---------------------------------------------------------------------------
$mainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1600" Height="900" MinWidth="1180" MinHeight="660" WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="14" Background="{Page}" Foreground="{Ink}">
  <Window.Resources>
STYLES
  </Window.Resources>
  <DockPanel x:Name="Root" Background="{Page}">
    <Border DockPanel.Dock="Top" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,0,0,1" Padding="18,12">
      <DockPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="BtnImport" Content="Read a Word guide..." ToolTip="Make a new guide from one typed in Word (.docx or .doc)"/>
          <Button x:Name="BtnLittle" Content="Little pictures..." ToolTip="Pictures in the middle of a line, such as a remote's buttons: type [Name] in a step"/>
          <Button x:Name="BtnPrint" Content="Print..." ToolTip="Print the guide (Ctrl+P)"/>
          <Button x:Name="BtnSaveAs" Content="Save as..." ToolTip="A Word document, a PDF or a web page"/>
          <Button x:Name="BtnBackup" Content="Backup..." ToolTip="Save or restore every guide"/>
          <Button x:Name="BtnCancelNew" Content="Cancel new guide" Visibility="Collapsed" ToolTip="Changed your mind? Throw away the guide you've just started and go back"/>
          <Button x:Name="BtnNew" Style="{StaticResource Accent}" Margin="0" ToolTip="Start a new guide">
            <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE710;" FontFamily="Segoe MDL2 Assets" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="New guide"/></StackPanel>
          </Button>
        </StackPanel>
        <StackPanel Orientation="Horizontal">
          <Image x:Name="ImgLogo" Width="34" Height="34" Margin="0,0,12,0" RenderOptions.BitmapScalingMode="HighQuality"/>
          <StackPanel VerticalAlignment="Center">
            <TextBlock Text="How-To Guide Maker" FontSize="20" FontWeight="SemiBold"/>
            <TextBlock x:Name="TxtSummary" Foreground="{Soft}" FontSize="12"/>
          </StackPanel>
        </StackPanel>
      </DockPanel>
    </Border>
    <Border DockPanel.Dock="Bottom" Background="{Card}" BorderBrush="{Line}" BorderThickness="0,1,0,0" Padding="18,10">
      <DockPanel VerticalAlignment="Center">
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="BtnSettings" Content="Settings" Style="{StaticResource Small}"/>
          <Button x:Name="BtnHelp" Content="Help" Style="{StaticResource Small}"/>
          <Button x:Name="BtnAbout" Content="About" Style="{StaticResource Small}" Margin="0"/>
        </StackPanel>
        <TextBlock x:Name="TxtStatus" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="{Soft}" Margin="0,0,16,0"/>
      </DockPanel>
    </Border>
    <Grid Margin="16,14,16,14">
      <Grid.ColumnDefinitions><ColumnDefinition Width="330"/><ColumnDefinition Width="14"/><ColumnDefinition Width="*" MinWidth="420"/><ColumnDefinition Width="14"/><ColumnDefinition Width="0.85*" MinWidth="380"/></Grid.ColumnDefinitions>

      <!-- Guides, and the parts of the guide open -->
      <Grid>
        <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="14"/><RowDefinition Height="1.15*"/></Grid.RowDefinitions>
        <Border Style="{StaticResource Card}" Padding="12">
          <DockPanel>
            <DockPanel DockPanel.Dock="Top" Margin="2,0,0,8">
              <Button x:Name="BtnMore" DockPanel.Dock="Right" Content="More..." Style="{StaticResource Small}" Margin="0" ToolTip="Copy or remove the guide picked"/>
              <TextBlock Text="Guides" Style="{StaticResource Head}" VerticalAlignment="Center"/>
            </DockPanel>
            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
              <Button x:Name="BtnClearFind" DockPanel.Dock="Right" Content="Clear" Style="{StaticResource Small}" Margin="8,0,0,0" VerticalAlignment="Center" IsEnabled="False" ToolTip="Empty the find box"/>
              <Grid>
                <TextBox x:Name="TxtFind" Height="32" ToolTip="Show only guides with all these words (Ctrl+F)"/>
                <StackPanel x:Name="TxtFindHint" Orientation="Horizontal" Margin="11,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False">
                  <TextBlock Text="&#xE721;" FontFamily="Segoe MDL2 Assets" FontSize="12" Foreground="{Soft}" VerticalAlignment="Center" Margin="0,1,8,0"/>
                  <TextBlock Text="Find" Foreground="{Soft}" VerticalAlignment="Center"/>
                </StackPanel>
              </Grid>
            </DockPanel>
            <TextBlock x:Name="TxtNoGuides" DockPanel.Dock="Top" Foreground="{Soft}" TextWrapping="Wrap" Margin="4,6,4,0" Visibility="Collapsed"/>
            <ListBox x:Name="LstGuides" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
          </DockPanel>
        </Border>
        <Border Grid.Row="2" Style="{StaticResource Card}" Padding="12">
          <DockPanel>
            <TextBlock DockPanel.Dock="Top" Text="In this guide" Style="{StaticResource Head}" Margin="2,0,0,8"/>
            <WrapPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
              <Button x:Name="BtnAddPart" Content="Add a how-to" Style="{StaticResource Accent}" Padding="12,5" ToolTip="A new heading and its steps"/>
              <Button x:Name="BtnCancelPart" Content="Cancel" Padding="12,5" Visibility="Collapsed" ToolTip="Changed your mind? Take away the how-to you've just added"/>
              <Button x:Name="BtnPartUp" Content="&#xE70E;" Style="{StaticResource Icon}" ToolTip="Move up"/>
              <Button x:Name="BtnPartDown" Content="&#xE70D;" Style="{StaticResource Icon}" ToolTip="Move down"/>
              <Button x:Name="BtnPartRemove" Content="&#xE74D;" Style="{StaticResource Icon}" ToolTip="Remove this how-to"/>
            </WrapPanel>
            <ListBox x:Name="LstParts" BorderThickness="0" Background="Transparent" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
          </DockPanel>
        </Border>
      </Grid>

      <!-- The editor -->
      <Border Grid.Column="2" Style="{StaticResource Card}">
        <ScrollViewer x:Name="EditScroll" VerticalScrollBarVisibility="Auto" Padding="22,16,14,18">
          <StackPanel x:Name="EditPanel" Margin="0,0,8,0"/>
        </ScrollViewer>
      </Border>

      <!-- As it will print -->
      <Border Grid.Column="4" Style="{StaticResource Card}">
        <DockPanel>
          <DockPanel DockPanel.Dock="Top" Margin="16,12,12,8">
            <TextBlock x:Name="TxtPaper" DockPanel.Dock="Right" Foreground="{Soft}" FontSize="12" VerticalAlignment="Center"/>
            <TextBlock Text="As it will print" Style="{StaticResource Head}"/>
          </DockPanel>
          <Border Background="{Line}" CornerRadius="0,0,8,8" Padding="0">
            <FlowDocumentScrollViewer x:Name="Preview" IsToolBarVisible="False" IsSelectionEnabled="False" MinZoom="20" MaxZoom="200"
                                      VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"/>
          </Border>
        </DockPanel>
      </Border>
    </Grid>
  </DockPanel>
</Window>
'@

# Pieces of the editor, loaded on their own (DynamicResource: the window's styles are found once they're in it).
$script:NS = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
$script:WelcomeXaml = @'
<StackPanel NS Margin="0,6,0,0" MaxWidth="620" HorizontalAlignment="Left">
  <TextBlock Text="Make a how-to guide" FontSize="22" FontWeight="SemiBold"/>
  <TextBlock TextWrapping="Wrap" LineHeight="22" Margin="0,10,0,0" Foreground="{Soft}">Step-by-step guides in big, clear print, with pictures: how to use the TV remote, how to make a video call, how to set the heating. Type the steps, add pictures or screenshots, and print it or save it as a Word document.</TextBlock>
  <WrapPanel Margin="0,18,0,0">
    <Button x:Name="WNew" Content="Start a guide" Style="{DynamicResource Accent}"/>
    <Button x:Name="WImport" Content="Read a Word guide..."/>
  </WrapPanel>
</StackPanel>
'@

$script:FrontXaml = @'
<StackPanel NS>
  <DockPanel>
    <Button x:Name="FCancel" DockPanel.Dock="Right" Content="Cancel this guide" Margin="0" Padding="12,5" VerticalAlignment="Center" Visibility="Collapsed" ToolTip="Don't want to carry on? Throw this new guide away and go back"/>
    <TextBlock Text="Front page" FontSize="20" FontWeight="SemiBold" VerticalAlignment="Center"/>
  </DockPanel>
  <TextBlock Text="The title, the words before the how-tos, notes for the end, and how it prints." Foreground="{Soft}" Margin="0,2,0,0" TextWrapping="Wrap"/>
  <TextBlock Text="Title" Style="{DynamicResource Label}" Margin="0,16,0,4"/>
  <TextBox x:Name="FTitle" Height="40" FontSize="18" FontWeight="SemiBold" ToolTip="Such as: Using the TV"/>
  <TextBlock Text="Under the title (who it's for, or what it's about)" Style="{DynamicResource Label}"/>
  <TextBox x:Name="FSub" Height="34" ToolTip="Such as: For Mum, or: Sky Q and the Sony TV"/>
  <TextBlock Text="A few words to start with" Style="{DynamicResource Label}"/>
  <TextBox x:Name="FIntro" AcceptsReturn="True" TextWrapping="Wrap" MinHeight="90" MaxHeight="260" VerticalContentAlignment="Top" Padding="8,6" VerticalScrollBarVisibility="Auto" FontSize="15"/>
  <TextBlock Text="Notes at the end (a line each)" Style="{DynamicResource Label}"/>
  <TextBox x:Name="FNotes" AcceptsReturn="True" TextWrapping="Wrap" MinHeight="70" MaxHeight="220" VerticalContentAlignment="Top" Padding="8,6" VerticalScrollBarVisibility="Auto" FontSize="15"/>
  <TextBlock Text="How it prints" Style="{DynamicResource Section}"/>
  <WrapPanel>
    <StackPanel Margin="0,0,22,8"><TextBlock Text="Text size" Foreground="{Soft}"/><ComboBox x:Name="FSize" Width="170"/></StackPanel>
    <StackPanel Margin="0,0,22,8"><TextBlock Text="Font" Foreground="{Soft}"/><ComboBox x:Name="FFont" Width="200"/></StackPanel>
    <StackPanel Margin="0,0,0,8"><TextBlock Text="Paper" Foreground="{Soft}"/><ComboBox x:Name="FPaper" Width="150"/></StackPanel>
  </WrapPanel>
  <CheckBox x:Name="FContents" Content="List the how-tos at the start (when there are two or more)"/>
  <CheckBox x:Name="FNewPage" Content="Start each how-to on a new page"/>
</StackPanel>
'@

$script:SectionXaml = @'
<StackPanel NS>
  <TextBlock x:Name="SWhich" Foreground="{Soft}" FontSize="12"/>
  <TextBlock Text="Heading" Style="{DynamicResource Label}" Margin="0,6,0,4"/>
  <TextBox x:Name="SHead" Height="40" FontSize="18" FontWeight="SemiBold" ToolTip="Such as: How to watch a recorded programme"/>
  <DockPanel Margin="0,18,0,8">
    <TextBlock x:Name="SCount" DockPanel.Dock="Right" Foreground="{Soft}" FontSize="12" VerticalAlignment="Bottom"/>
    <TextBlock Text="Steps" FontSize="15" FontWeight="SemiBold" Foreground="{Accent}"/>
  </DockPanel>
  <TextBlock x:Name="SEmpty" Text="No steps yet. Add a step, then type what to do." Foreground="{Soft}" Margin="0,0,0,10" TextWrapping="Wrap"/>
  <StackPanel x:Name="SSteps"/>
  <WrapPanel Margin="0,4,0,0">
    <Button x:Name="SAdd" Style="{DynamicResource Accent}" ToolTip="Ctrl+N">
      <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE710;" FontFamily="Segoe MDL2 Assets" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBlock Text="Add a step"/></StackPanel>
    </Button>
    <Button x:Name="SAddPic" Content="Add a step with a picture..."/>
    <Button x:Name="SAddPaste" Content="Add a step with a pasted picture"/>
  </WrapPanel>
</StackPanel>
'@

$script:StepXaml = @'
<Border NS Background="{Page}" BorderBrush="{Line}" BorderThickness="1" CornerRadius="8" Padding="12,10,12,12" Margin="0,0,0,10" AllowDrop="True">
  <StackPanel>
    <DockPanel>
      <Border x:Name="Num" Width="30" Height="30" CornerRadius="7" Background="{Fill}" Margin="0,0,10,0" VerticalAlignment="Center">
        <TextBlock x:Name="NumText" Foreground="{AccentInk}" FontWeight="Bold" FontSize="15" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
        <Button x:Name="BUp" Style="{DynamicResource Icon}" Content="&#xE70E;" ToolTip="Move this step up"/>
        <Button x:Name="BDown" Style="{DynamicResource Icon}" Content="&#xE70D;" ToolTip="Move this step down"/>
        <Button x:Name="BDel" Style="{DynamicResource Icon}" Content="&#xE74D;" ToolTip="Remove this step" Margin="0"/>
      </StackPanel>
      <ComboBox x:Name="Kind" Width="170" HorizontalAlignment="Left" Margin="0" ToolTip="What kind of step: a numbered step, plain words, a note in a box, or a table"/>
    </DockPanel>
    <TextBox x:Name="Words" AcceptsReturn="True" TextWrapping="Wrap" MinHeight="64" MaxHeight="320" FontSize="16" Padding="8,6" VerticalContentAlignment="Top" Margin="0,10,0,0" VerticalScrollBarVisibility="Auto" SpellCheck.IsEnabled="True"/>
    <TextBlock x:Name="TableHint" Text="One row a line; put a | between the boxes, such as Speed | Presses. The first line is the headings." Foreground="{Soft}" FontSize="12" Margin="2,6,0,0" TextWrapping="Wrap" Visibility="Collapsed"/>
    <WrapPanel Margin="0,10,0,0">
      <Button x:Name="BPic" Content="Picture..." Style="{DynamicResource Small}" ToolTip="A picture from a file (or drag one onto the step)"/>
      <Button x:Name="BPaste" Content="Paste picture" Style="{DynamicResource Small}" ToolTip="A picture you've copied, such as a screenshot (Windows+Shift+S)"/>
      <Button x:Name="BLittle" Content="Little picture in the words..." Style="{DynamicResource Small}" ToolTip="Put a little picture, such as a button, where you're typing"/>
    </WrapPanel>
    <DockPanel x:Name="PicRow" Margin="0,10,0,0" Visibility="Collapsed">
      <Border Background="#FFFFFF" BorderBrush="{Line}" BorderThickness="1" CornerRadius="6" Padding="4" VerticalAlignment="Top">
        <Image x:Name="Pic" MaxHeight="150" MaxWidth="260" Stretch="Uniform" RenderOptions.BitmapScalingMode="HighQuality"/>
      </Border>
      <StackPanel Margin="14,0,0,0">
        <TextBlock Text="Picture size" Foreground="{Soft}"/>
        <ComboBox x:Name="PicSize" Width="150" HorizontalAlignment="Left"/>
        <Button x:Name="BPicDel" Content="Remove picture" Style="{DynamicResource Small}" HorizontalAlignment="Left" Margin="0,10,0,0"/>
      </StackPanel>
    </DockPanel>
  </StackPanel>
</Border>
'@

function New-Piece([string]$Xaml) {
    return [Windows.Markup.XamlReader]::Parse((Expand-Xaml ($Xaml.Replace('<StackPanel NS', "<StackPanel $script:NS").Replace('<Border NS', "<Border $script:NS"))))
}

function Set-Status([string]$Text, [string]$Tone = 'Soft') {
    $ui = $script:UI
    if (-not $ui) { return }
    $ui.TxtStatus.Text = $Text
    $ui.TxtStatus.Foreground = Get-Brush $Tone
}

function Invoke-Safely([scriptblock]$Action) {
    try { & $Action }
    catch {
        Write-AppLog "Error: $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"
        [void](Show-AppMessage "Something went wrong:`n`n$($_.Exception.Message)")
    }
}

# ---------------------------------------------------------------------------
#  Saving as you go, and the preview
# ---------------------------------------------------------------------------
$script:SaveTimer = New-Object Windows.Threading.DispatcherTimer
$script:SaveTimer.Interval = [TimeSpan]::FromMilliseconds(650)
$script:SaveTimer.Add_Tick({
        $script:SaveTimer.Stop()
        Invoke-Safely {
            if ($script:Guide) { Save-Guide $script:Guide; Update-GuideItem $script:Guide }
            Update-Preview
        }
    })
function Request-Change { $script:SaveTimer.Stop(); $script:SaveTimer.Start() }
function Save-Now {
    $script:SaveTimer.Stop()
    if ($script:Guide) { Save-Guide $script:Guide; Update-GuideItem $script:Guide }
    Update-Preview
}

function Get-PreviewScroller {
    $v = $script:UI.Preview
    if (-not $v.Template) { return $null }
    return $v.Template.FindName('PART_ContentHost', $v)
}

function Update-PreviewZoom {
    $ui = $script:UI
    if (-not $script:Guide) { return }
    $w = (Get-PaperSize $script:Guide)[0]
    $room = $ui.Preview.ActualWidth - 34
    if ($room -gt 50) { $ui.Preview.Zoom = [Math]::Max(20, [Math]::Min(150, [Math]::Floor($room / $w * 100))) }
}

function Update-Preview {
    <# The guide as it will print, kept where it was scrolled to (or showing the how-to just picked). #>
    $ui = $script:UI
    $g = $script:Guide
    if (-not $g) { $ui.Preview.Document = $null; $ui.TxtPaper.Text = ''; return }
    $size = Get-PaperSize $g
    $sc = Get-PreviewScroller
    $at = if ($sc) { $sc.VerticalOffset } else { 0 }
    $doc = New-GuideDocument $g $size[0] 0 (New-Object Windows.Thickness 72, 60, 72, 60)
    $ui.Preview.Document = $doc
    Update-PreviewZoom
    $ui.TxtPaper.Text = "$($g.Paper) paper, $($g.TextSize.ToLower()) print"
    $script:PvTarget = $script:ShowPart; $script:PvAt = $at; $script:ShowPart = $null
    $null = $ui.Preview.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            try {
                $s2 = Get-PreviewScroller
                $target = $script:PvTarget
                if ($target -and $script:FlowHeads.ContainsKey($target) -and $s2) {
                    # Where the how-to's heading is on the page, at the preview's size, a little below the top.
                    $script:UI.Preview.UpdateLayout()
                    $r = $script:FlowHeads[$target].ContentStart.GetCharacterRect('Forward')
                    if (-not $r.IsEmpty) { $s2.ScrollToVerticalOffset([Math]::Max(0, $s2.VerticalOffset + $r.Top - 40)) }
                }
                elseif ($target -eq 'Front' -and $s2) { $s2.ScrollToTop() }
                elseif ($s2) { $s2.ScrollToVerticalOffset($script:PvAt) }
            } catch { Write-Verbose 'preview scroll' }
        })
}

# ---------------------------------------------------------------------------
#  The guides list and the parts of the guide
# ---------------------------------------------------------------------------
function New-TwoLineItem([string]$Top, [string]$Bottom, $Tag) {
    $sp = New-Object Windows.Controls.StackPanel
    $t1 = New-Object Windows.Controls.TextBlock; $t1.Text = $Top; $t1.FontWeight = 'SemiBold'; $t1.TextTrimming = 'CharacterEllipsis'
    $t2 = New-Object Windows.Controls.TextBlock; $t2.Text = $Bottom; $t2.FontSize = 12; $t2.Foreground = Get-Brush 'Soft'; $t2.TextTrimming = 'CharacterEllipsis'; $t2.Margin = '0,2,0,0'
    [void]$sp.Children.Add($t1); [void]$sp.Children.Add($t2)
    $it = New-Object Windows.Controls.ListBoxItem
    $it.Content = $sp; $it.Tag = $Tag
    return $it
}

function Get-GuideLine($Guide) {
    $when = ''
    try { $when = ([datetime]::Parse($Guide.Changed, $script:UK)).ToString('d MMM yyyy', $script:UK) } catch { $when = '' }
    $bits = @((Format-Plural $Guide.Sections.Count 'how-to'), (Format-Plural (Get-StepCount $Guide) 'step'))
    if ($when) { $bits += "changed $when" }
    return ($bits -join '  ·  ')
}

function Update-GuideItem($Guide) {
    foreach ($it in $script:UI.LstGuides.Items) {
        if ($it.Tag -eq $Guide) {
            $sp = $it.Content
            $sp.Children[0].Text = Get-GuideTitle $Guide
            $sp.Children[1].Text = Get-GuideLine $Guide
        }
    }
    Update-Summary
}

function Update-Summary {
    $n = $script:Guides.Count
    $script:UI.TxtSummary.Text = if ($n) { "$(Format-Plural $n 'guide')" } else { 'No guides yet' }
}

function Show-Guides {
    <# The guides, newest changed first, only those with every word in the Find box. #>
    $ui = $script:UI
    $words = @($ui.TxtFind.Text.ToLowerInvariant() -split '\s+' | Where-Object { $_ })
    $script:GuidesLoading = $true
    try {
        $ui.LstGuides.Items.Clear()
        $pick = $null
        foreach ($g in @($script:Guides | Sort-Object Changed -Descending)) {
            if ($words.Count) { $all = Get-GuideWords $g; $ok = $true; foreach ($w in $words) { if (-not $all.Contains($w)) { $ok = $false; break } }; if (-not $ok) { continue } }
            $it = New-TwoLineItem (Get-GuideTitle $g) (Get-GuideLine $g) $g
            [void]$ui.LstGuides.Items.Add($it)
            if ($g -eq $script:Guide) { $pick = $it }
        }
        if ($pick) { $ui.LstGuides.SelectedItem = $pick }
        $ui.TxtNoGuides.Visibility = if ($ui.LstGuides.Items.Count) { 'Collapsed' } else { 'Visible' }
        $ui.TxtNoGuides.Text = if ($script:Guides.Count) { 'No guide has all those words.' } else { 'No guides yet. New guide starts one.' }
    } finally { $script:GuidesLoading = $false }
    Update-Summary
    if (-not $script:Guide -and $script:Guides.Count -and -not $words.Count) {
        $want = $script:Guides | Where-Object { $_.Id -eq $script:Settings.Guide } | Select-Object -First 1
        if (-not $want) { $want = @($script:Guides | Sort-Object Changed -Descending)[0] }
        Open-Guide $want
        return
    }
    if (-not $script:Guide) { Show-Parts; Show-Editor; Update-Preview }
}

function Open-Guide($Guide, [string]$Part = 'Front') {
    if ($script:Guide -and $script:Guide -ne $Guide) { Save-Now; Clear-UnusedPictures $script:Guide }
    $script:Guide = $Guide
    $script:Part = $Part
    $script:ShowPart = $Part
    $script:Settings.Guide = if ($Guide) { $Guide.Id } else { '' }
    $ui = $script:UI
    $script:GuidesLoading = $true
    try { foreach ($it in $ui.LstGuides.Items) { if ($it.Tag -eq $Guide) { $ui.LstGuides.SelectedItem = $it; $ui.LstGuides.ScrollIntoView($it) } } } finally { $script:GuidesLoading = $false }
    # The Cancel new guide button is only for the guide just started, until another guide is opened.
    if (-not $Guide -or $Guide.Id -ne $script:NewGuideId) { $script:NewGuideId = '' }
    $ui.BtnCancelNew.Visibility = if ($script:NewGuideId -or ($Guide -and (Test-GuideBlank $Guide))) { 'Visible' } else { 'Collapsed' }
    Show-Parts
    Show-Editor
    Update-Preview
}

function Get-PartLine($Section) {
    $pics = @($Section.Steps | Where-Object { $_.Picture }).Count
    $line = Format-Plural $Section.Steps.Count 'step'
    if ($pics) { $line += "  ·  $(Format-Plural $pics 'picture')" }
    return $line
}

function Show-Parts {
    $ui = $script:UI
    $g = $script:Guide
    $script:PartsLoading = $true
    try {
        $ui.LstParts.Items.Clear()
        if ($g) {
            [void]$ui.LstParts.Items.Add((New-TwoLineItem 'Front page' 'Title, notes, print size' 'Front'))
            $i = 0
            foreach ($s in $g.Sections) {
                $i++
                $head = if ($s.Heading.Trim()) { $s.Heading.Trim() } else { '(no heading yet)' }
                [void]$ui.LstParts.Items.Add((New-TwoLineItem "$i.  $head" (Get-PartLine $s) $s))
            }
            foreach ($it in $ui.LstParts.Items) {
                if (($script:Part -eq 'Front' -and $it.Tag -eq 'Front') -or ($it.Tag -isnot [string] -and $it.Tag.Id -eq $script:Part)) { $ui.LstParts.SelectedItem = $it; $ui.LstParts.ScrollIntoView($it) }
            }
        }
        foreach ($b in $ui.BtnAddPart, $ui.BtnLittle, $ui.BtnPrint, $ui.BtnSaveAs) { $b.IsEnabled = [bool]$g }
        $sec = Get-CurrentSection
        $ui.BtnPartRemove.IsEnabled = [bool]$sec
        # Cancel is only for the how-to just added, while it's the one open.
        if (-not $sec -or $sec.Id -ne $script:NewPartId) { $script:NewPartId = '' }
        $ui.BtnCancelPart.Visibility = if ($script:NewPartId) { 'Visible' } else { 'Collapsed' }
        $ui.BtnPartUp.IsEnabled = $sec -and $g.Sections.IndexOf($sec) -gt 0
        $ui.BtnPartDown.IsEnabled = $sec -and $g.Sections.IndexOf($sec) -lt $g.Sections.Count - 1
    } finally { $script:PartsLoading = $false }
}

function Update-PartItem($Section) {
    foreach ($it in $script:UI.LstParts.Items) {
        if ($it.Tag -eq $Section) {
            $i = $script:Guide.Sections.IndexOf($Section) + 1
            $head = if ($Section.Heading.Trim()) { $Section.Heading.Trim() } else { '(no heading yet)' }
            $it.Content.Children[0].Text = "$i.  $head"
            $it.Content.Children[1].Text = Get-PartLine $Section
        }
    }
}

function Get-CurrentSection {
    if (-not $script:Guide -or $script:Part -eq 'Front') { return $null }
    return ($script:Guide.Sections | Where-Object { $_.Id -eq $script:Part } | Select-Object -First 1)
}

# ---------------------------------------------------------------------------
#  The editor
# ---------------------------------------------------------------------------
function Show-Editor([string]$FocusStep, [switch]$FocusHeading) {
    $ui = $script:UI
    $panel = $ui.EditPanel
    $panel.Children.Clear()
    $g = $script:Guide
    if (-not $g) {
        $p = New-Piece $script:WelcomeXaml
        $p.FindName('WNew').Add_Click({ Invoke-Safely { New-GuideNow } })
        $p.FindName('WImport').Add_Click({ Invoke-Safely { Import-WordGuide } })
        [void]$panel.Children.Add($p)
        return
    }
    $sec = Get-CurrentSection
    if (-not $sec) { Show-FrontEditor; return }

    $p = New-Piece $script:SectionXaml
    [void]$panel.Children.Add($p)
    $f = @{}
    foreach ($n in 'SWhich', 'SHead', 'SCount', 'SEmpty', 'SSteps', 'SAdd', 'SAddPic', 'SAddPaste') { $f[$n] = $p.FindName($n) }
    $script:SectionForm = $f
    $f.SWhich.Text = "How-to $($g.Sections.IndexOf($sec) + 1) of $($g.Sections.Count)"
    $f.SHead.Text = $sec.Heading
    $f.SHead.Tag = $sec
    $f.SHead.Add_TextChanged({ $this.Tag.Heading = $this.Text; Update-PartItem $this.Tag; Request-Change })
    $f.SAdd.Add_Click({ Invoke-Safely { Add-Step } })
    $f.SAddPic.Add_Click({ Invoke-Safely { Add-Step -Picture } })
    $f.SAddPaste.Add_Click({ Invoke-Safely { Add-Step -Paste } })
    $i = 0
    foreach ($t in $sec.Steps) { [void]$f.SSteps.Children.Add((New-StepCard $t)); $i++ }
    Update-StepNumbers
    if ($FocusHeading) { $script:FocusBox = $f.SHead; $script:FocusAll = $true }
    if ($FocusStep) {
        foreach ($card in $f.SSteps.Children) {
            if ($card.Tag.Step.Id -eq $FocusStep) {
                $script:FocusBox = $card.Tag.Words; $script:FocusAll = $false
            }
        }
    }
    Set-FocusLater
}

function Set-FocusLater {
    <# Puts the cursor in $script:FocusBox once the editor has been drawn. #>
    if (-not $script:FocusBox) { return }
    $null = $script:FocusBox.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{
            $b = $script:FocusBox; $script:FocusBox = $null
            if (-not $b) { return }
            $b.Focus() | Out-Null
            if ($script:FocusAll) { $b.SelectAll() } else { $b.CaretIndex = $b.Text.Length }
            $b.BringIntoView()
        })
}

function Update-StepNumbers {
    $f = $script:SectionForm
    if (-not $f) { return }
    $n = 0
    foreach ($card in $f.SSteps.Children) {
        $c = $card.Tag
        $isStep = $c.Step.Kind -eq 'Step'
        if ($isStep) { $n++ }
        $c.NumText.Text = if ($isStep) { "$n" } else { switch ($c.Step.Kind) { 'Note' { [string][char]0xE946 } 'Table' { [string][char]0xE80A } default { [string][char]0xE8D2 } } }
        $c.NumText.FontFamily = if ($isStep) { New-Object Windows.Media.FontFamily 'Segoe UI' } else { New-Object Windows.Media.FontFamily 'Segoe MDL2 Assets' }
        $c.NumText.FontSize = if ($isStep) { 15 } else { 13 }
        $c.TableHint.Visibility = if ($c.Step.Kind -eq 'Table') { 'Visible' } else { 'Collapsed' }
    }
    $sec = Get-CurrentSection
    if ($sec) {
        $f.SCount.Text = if ($sec.Steps.Count) { Format-Plural $sec.Steps.Count 'step' } else { '' }
        $f.SEmpty.Visibility = if ($sec.Steps.Count) { 'Collapsed' } else { 'Visible' }
        Update-PartItem $sec
    }
}

function Set-CardPicture($Card) {
    $c = $Card.Tag
    $path = Get-PicturePath $script:Guide $c.Step.Picture
    if ($path) {
        $c.Pic.Source = Get-PictureSource $path
        $c.PicRow.Visibility = 'Visible'
    } else {
        $c.Pic.Source = $null
        $c.PicRow.Visibility = 'Collapsed'
    }
}

function New-StepCard($Step) {
    $card = New-Piece $script:StepXaml
    $c = @{ Step = $Step; Card = $card }
    foreach ($n in 'Num', 'NumText', 'BUp', 'BDown', 'BDel', 'Kind', 'Words', 'TableHint', 'BPic', 'BPaste', 'BLittle', 'PicRow', 'Pic', 'PicSize', 'BPicDel') { $c[$n] = $card.FindName($n) }
    $card.Tag = $c
    foreach ($k in $script:Kinds.Keys) { [void]$c.Kind.Items.Add($script:Kinds[$k]) }
    $c.Kind.SelectedItem = $script:Kinds[$Step.Kind]
    foreach ($k in $script:PicSizes.Keys) { [void]$c.PicSize.Items.Add($k) }
    $c.PicSize.SelectedItem = $Step.PicSize
    $c.Words.Text = $Step.Text
    foreach ($n in 'Kind', 'Words', 'BUp', 'BDown', 'BDel', 'BPic', 'BPaste', 'BLittle', 'PicSize', 'BPicDel') { $c[$n].Tag = $card }
    Set-CardPicture $card

    $c.Words.Add_TextChanged({ $this.Tag.Tag.Step.Text = $this.Text; Request-Change })
    $c.Words.Add_PreviewKeyDown({
            param($s, $e)
            # Ctrl+V with a picture copied (and no words): the picture goes with the step.
            if ($e.Key -eq 'V' -and ([Windows.Input.Keyboard]::Modifiers -eq [Windows.Input.ModifierKeys]::Control)) {
                if (-not [Windows.Clipboard]::ContainsText() -and (Test-ClipboardPicture)) { $e.Handled = $true; $card = $s.Tag; Invoke-Safely { Set-StepPicture $card -Paste } }
            }
        })
    $c.Kind.Add_SelectionChanged({
            $card = $this.Tag
            $k = @($script:Kinds.Keys | Where-Object { $script:Kinds[$_] -eq $this.SelectedItem })[0]
            if ($k -and $card.Tag.Step.Kind -ne $k) { $card.Tag.Step.Kind = $k; Update-StepNumbers; Request-Change }
        })
    $c.PicSize.Add_SelectionChanged({ $card = $this.Tag; if ($this.SelectedItem) { $card.Tag.Step.PicSize = [string]$this.SelectedItem; Request-Change } })
    $c.BUp.Add_Click({ $st = $this.Tag.Tag.Step; Invoke-Safely { Move-Step $st -1 } })
    $c.BDown.Add_Click({ $st = $this.Tag.Tag.Step; Invoke-Safely { Move-Step $st 1 } })
    $c.BDel.Add_Click({ $st = $this.Tag.Tag.Step; Invoke-Safely { Remove-Step $st } })
    $c.BPic.Add_Click({ $card = $this.Tag; Invoke-Safely { Set-StepPicture $card } })
    $c.BPaste.Add_Click({ $card = $this.Tag; Invoke-Safely { Set-StepPicture $card -Paste } })
    $c.BPicDel.Add_Click({ $card = $this.Tag; $card.Tag.Step.Picture = ''; Set-CardPicture $card; Update-PartItem (Get-CurrentSection); Request-Change })
    $c.BLittle.Add_Click({ $card = $this.Tag; Invoke-Safely { Show-LittleMenu $card } })
    # A picture file dropped on the step goes with it.
    $card.Add_PreviewDragOver({
            param($s, $e)
            if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { $e.Effects = 'Copy'; $e.Handled = $true }
        })
    $card.Add_PreviewDrop({
            param($s, $e)
            if (-not $e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { return }
            $e.Handled = $true
            $files = @($e.Data.GetData([Windows.DataFormats]::FileDrop))
            $card = $s
            Invoke-Safely { Set-StepPicture $card -File $files[0] }
        })
    return $card
}

function Set-StepPicture($Card, [switch]$Paste, [string]$File) {
    $g = $script:Guide
    $c = $Card.Tag
    $name = $null
    if ($Paste) {
        if (-not (Test-ClipboardPicture)) { Set-Status 'There''s no picture copied. Copy one first, or press Windows+Shift+S and drag round part of the screen.' 'Warn'; return }
        $name = Get-ClipboardPicture $g
    } elseif ($File) { $name = Add-PictureFile $g $File }
    else {
        $pick = @(Select-PictureFile)
        if (-not $pick.Count) { return }
        $name = Add-PictureFile $g $pick[0]
    }
    if (-not $name) { Set-Status 'That picture couldn''t be read. Try saving it as a PNG or JPG first.' 'Bad'; return }
    $c.Step.Picture = $name
    $src = Get-PictureSource (Get-PicturePath $g $name)
    if ($src -and $src.PixelWidth -le 200 -and $src.PixelHeight -le 200 -and $c.Step.PicSize -eq 'Medium') { $c.Step.PicSize = 'Small'; $c.PicSize.SelectedItem = 'Small' }
    Set-CardPicture $Card
    Update-PartItem (Get-CurrentSection)
    Save-Now
    Set-Status 'Picture added.' 'Good'
}

function Show-LittleMenu($Card) {
    $g = $script:Guide
    $box = $Card.Tag.Words
    $items = @()
    foreach ($l in $g.Little) { $items += @("[$($l.Name)]", ([scriptblock]::Create("Add-LittleToken '$($l.Name.Replace("'", "''"))'"))) }
    if (-not $items.Count) { $items += @('No little pictures yet', $null) }
    $items += @('Add or change little pictures...', { Show-LittlePicturesAndRefresh })
    $script:LittleBox = $box
    Show-MenuOn $Card.Tag.BLittle $items
}

function Add-LittleToken([string]$Name) {
    $box = $script:LittleBox
    if (-not $box) { return }
    $at = $box.CaretIndex
    $before = if ($at -gt 0) { $box.Text.Substring(0, $at) } else { '' }
    $lead = if ($before -and $before -notmatch '\s$') { ' ' } else { '' }
    $token = "$lead[$Name] "
    $box.Text = $box.Text.Insert($at, $token)
    $box.CaretIndex = $at + $token.Length
    $box.Focus() | Out-Null
}

function Show-LittlePicturesAndRefresh {
    $script:LittleChanged = $false
    Show-LittlePictures
    if ($script:LittleChanged) {
        $script:PicCache = @{}
        Show-Editor
        Update-Preview
    }
}

function Add-Step([switch]$Picture, [switch]$Paste) {
    $sec = Get-CurrentSection
    if (-not $sec) { return }
    $step = New-Step 'Step'
    [void]$sec.Steps.Add($step)
    Show-Editor -FocusStep $step.Id
    if ($Picture -or $Paste) {
        foreach ($card in $script:SectionForm.SSteps.Children) { if ($card.Tag.Step -eq $step) { Set-StepPicture $card -Paste:$Paste } }
    }
    Save-Now
}

function Move-Step($Step, [int]$By) {
    $sec = Get-CurrentSection
    $i = $sec.Steps.IndexOf($Step)
    $j = $i + $By
    if ($i -lt 0 -or $j -lt 0 -or $j -ge $sec.Steps.Count) { return }
    $sec.Steps.RemoveAt($i); $sec.Steps.Insert($j, $Step)
    $sc = $script:UI.EditScroll.VerticalOffset
    Show-Editor
    $script:UI.EditScroll.ScrollToVerticalOffset($sc)
    Save-Now
}

function Remove-Step($Step) {
    $sec = Get-CurrentSection
    if ($Step.Text.Trim() -or $Step.Picture) {
        $what = if ($Step.Text.Trim()) { "`"$((($Step.Text.Trim() -split "`r?`n")[0]).Substring(0, [Math]::Min(60, (($Step.Text.Trim() -split "`r?`n")[0]).Length)))`"" } else { 'this picture step' }
        if (-not (Show-AppMessage "Remove the step $what?" 'Remove a step' 'Remove' 'Cancel')) { return }
    }
    [void]$sec.Steps.Remove($Step)
    $sc = $script:UI.EditScroll.VerticalOffset
    Show-Editor
    $script:UI.EditScroll.ScrollToVerticalOffset($sc)
    Save-Now
    Set-Status 'Step removed.'
}

function Show-FrontEditor {
    $g = $script:Guide
    $p = New-Piece $script:FrontXaml
    [void]$script:UI.EditPanel.Children.Add($p)
    $f = @{}
    foreach ($n in 'FCancel', 'FTitle', 'FSub', 'FIntro', 'FNotes', 'FSize', 'FFont', 'FPaper', 'FContents', 'FNewPage') { $f[$n] = $p.FindName($n) }
    if ($g.Id -eq $script:NewGuideId -or (Test-GuideBlank $g)) { $f.FCancel.Visibility = 'Visible' }
    $f.FCancel.Add_Click({ Invoke-Safely { Undo-NewGuide } })
    $script:FrontForm = $f
    $f.FTitle.Text = $g.Title; $f.FSub.Text = $g.Subtitle; $f.FIntro.Text = $g.Intro; $f.FNotes.Text = $g.Notes
    foreach ($k in $script:TextSizes.Keys) { [void]$f.FSize.Items.Add($k) }
    $f.FSize.SelectedItem = $g.TextSize
    foreach ($fn in $script:Fonts) {
        $ci = New-Object Windows.Controls.ComboBoxItem; $ci.Content = $fn; $ci.FontFamily = New-Object Windows.Media.FontFamily $fn
        [void]$f.FFont.Items.Add($ci)
        if ($fn -eq $g.Font) { $f.FFont.SelectedItem = $ci }
    }
    if (-not $f.FFont.SelectedItem) { $f.FFont.SelectedIndex = 0 }
    foreach ($k in 'A4', 'Letter') { [void]$f.FPaper.Items.Add($k) }
    $f.FPaper.SelectedItem = $g.Paper
    $f.FContents.IsChecked = $g.Contents; $f.FNewPage.IsChecked = $g.NewPage
    $f.FTitle.Add_TextChanged({ $script:Guide.Title = $this.Text; Update-GuideItem $script:Guide; Request-Change })
    $f.FSub.Add_TextChanged({ $script:Guide.Subtitle = $this.Text; Request-Change })
    $f.FIntro.Add_TextChanged({ $script:Guide.Intro = $this.Text; Request-Change })
    $f.FNotes.Add_TextChanged({ $script:Guide.Notes = $this.Text; Request-Change })
    $f.FSize.Add_SelectionChanged({ if ($this.SelectedItem) { $script:Guide.TextSize = [string]$this.SelectedItem; Save-Now } })
    $f.FFont.Add_SelectionChanged({ if ($this.SelectedItem) { $script:Guide.Font = [string]$this.SelectedItem.Content; Save-Now } })
    $f.FPaper.Add_SelectionChanged({ if ($this.SelectedItem) { $script:Guide.Paper = [string]$this.SelectedItem; Save-Now } })
    $f.FContents.Add_Click({ $script:Guide.Contents = [bool]$this.IsChecked; Save-Now })
    $f.FNewPage.Add_Click({ $script:Guide.NewPage = [bool]$this.IsChecked; Save-Now })
    if (-not $g.Title) { $script:FocusBox = $f.FTitle; $script:FocusAll = $false; Set-FocusLater }
}

# ---------------------------------------------------------------------------
#  Guides and how-tos: new, copy, remove, move
# ---------------------------------------------------------------------------
function New-GuideNow {
    $script:BeforeNewId = if ($script:Guide) { $script:Guide.Id } else { '' }
    $g = New-Guide
    [void]$g.Sections.Add((New-Section ''))
    Save-Guide $g
    [void]$script:Guides.Add($g)
    $script:UI.TxtFind.Text = ''
    $script:Guide = $null
    Show-Guides
    $script:NewGuideId = $g.Id
    Open-Guide $g
    Set-Status 'New guide started: give it a title, then add the steps in the how-to on the left. Changed your mind? Cancel new guide throws it away.' 'Good'
}

function Test-GuideBlank($Guide) {
    <# True when nothing has been typed or added in a guide yet. #>
    if ("$($Guide.Title)$($Guide.Subtitle)$($Guide.Intro)$($Guide.Notes)".Trim() -or $Guide.Little.Count) { return $false }
    return -not @($Guide.Sections | Where-Object { $_.Heading.Trim() -or @($_.Steps | Where-Object { $_.Text.Trim() -or $_.Picture }).Count }).Count
}

function Undo-NewGuide {
    <# Throw away the guide just started, or one with nothing in it yet (asks first if anything has been typed), and go back to the one before. #>
    $g = $script:Guide
    if (-not $g -or ($g.Id -ne $script:NewGuideId -and -not (Test-GuideBlank $g))) { $script:UI.BtnCancelNew.Visibility = 'Collapsed'; return }
    $typed = -not (Test-GuideBlank $g)
    if ($typed -and -not (Show-AppMessage "Throw away the new guide `"$(Get-GuideTitle $g)`"? What you've typed in it goes to the Recycle Bin." 'Cancel new guide' 'Throw it away' 'Keep it')) { return }
    $script:SaveTimer.Stop()
    $dir = Get-GuideDir $g
    if (Test-Path -LiteralPath $dir) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($dir, 'OnlyErrorDialogs', 'SendToRecycleBin') }
    [void]$script:Guides.Remove($g)
    $script:Guide = $null; $script:NewGuideId = ''
    Show-Guides
    $back = @($script:Guides | Where-Object { $_.Id -eq $script:BeforeNewId })[0]
    if (-not $back -and $script:Guides.Count) { $back = $script:Guides[0] }
    Open-Guide $back
    Set-Status 'New guide cancelled.' 'Good'
}

function Copy-Guide {
    $src = $script:Guide
    if (-not $src) { return }
    Save-Now
    $g = ConvertTo-Guide (Get-Content -LiteralPath (Join-Path (Get-GuideDir $src) 'guide.json') -Raw -Encoding UTF8 | ConvertFrom-Json)
    $g.Id = New-Id
    $g.Title = "$(Get-GuideTitle $src) (copy)"
    $g.Created = (Get-Date).ToString('s')
    $from = Get-PictureDir $src
    if (Test-Path -LiteralPath $from) { $to = Get-PictureDir $g; New-Item -ItemType Directory -Path $to -Force | Out-Null; Copy-Item -Path (Join-Path $from '*') -Destination $to -Force }
    Save-Guide $g
    [void]$script:Guides.Add($g)
    $script:Guide = $null
    Show-Guides
    Open-Guide $g
    Set-Status "Made a copy: $(Get-GuideTitle $g). Change its title on the Front page." 'Good'
}

function Remove-Guide {
    $g = $script:Guide
    if (-not $g) { return }
    if (-not (Show-AppMessage "Remove the guide `"$(Get-GuideTitle $g)`" ($(Format-Plural (Get-StepCount $g) 'step'))? It goes to the Recycle Bin, with its pictures." 'Remove a guide' 'Remove' 'Cancel')) { return }
    $script:SaveTimer.Stop()
    $dir = Get-GuideDir $g
    if (Test-Path -LiteralPath $dir) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($dir, 'OnlyErrorDialogs', 'SendToRecycleBin') }
    [void]$script:Guides.Remove($g)
    $script:Guide = $null
    Show-Guides
    Set-Status "Removed `"$(Get-GuideTitle $g)`" (it's in the Recycle Bin)." 'Good'
}

function Add-Part {
    $g = $script:Guide
    if (-not $g) { return }
    $sec = New-Section ''
    $cur = Get-CurrentSection
    $at = if ($cur) { $g.Sections.IndexOf($cur) + 1 } else { $g.Sections.Count }
    $g.Sections.Insert($at, $sec)
    [void]$sec.Steps.Add((New-Step 'Step'))
    $script:BeforePartId = $script:Part
    $script:NewPartId = $sec.Id
    $script:Part = $sec.Id; $script:ShowPart = $sec.Id
    Show-Parts
    Show-Editor -FocusHeading
    Save-Now
    Set-Status 'New how-to added: type its heading, then its steps. Changed your mind? Cancel (by Add a how-to) takes it away.' 'Good'
}

function Undo-NewPart {
    <# Take away the how-to just added (asks first if anything has been typed in it) and go back to where you were. #>
    $g = $script:Guide; $sec = Get-CurrentSection
    if (-not $g -or -not $sec -or $sec.Id -ne $script:NewPartId) { $script:UI.BtnCancelPart.Visibility = 'Collapsed'; return }
    $typed = $sec.Heading.Trim() -or @($sec.Steps | Where-Object { $_.Text.Trim() -or $_.Picture }).Count
    $name = if ($sec.Heading.Trim()) { "the new how-to `"$($sec.Heading.Trim())`"" } else { 'the new how-to' }
    if ($typed -and -not (Show-AppMessage "Take away $name and what you've typed in it?" 'Cancel new how-to' 'Take it away' 'Keep it')) { return }
    [void]$g.Sections.Remove($sec)
    $script:NewPartId = ''
    $back = $script:BeforePartId
    if ($back -ne 'Front' -and -not @($g.Sections | Where-Object { $_.Id -eq $back }).Count) { $back = 'Front' }
    if ($back -eq 'Front' -and -not $g.Sections.Count) { [void]$g.Sections.Add((New-Section '')) }
    $script:Part = $back; $script:ShowPart = $back
    Show-Parts
    Show-Editor
    Save-Now
    Set-Status 'New how-to cancelled.' 'Good'
}

function Move-Part([int]$By) {
    $g = $script:Guide; $sec = Get-CurrentSection
    if (-not $sec) { return }
    $i = $g.Sections.IndexOf($sec); $j = $i + $By
    if ($j -lt 0 -or $j -ge $g.Sections.Count) { return }
    $g.Sections.RemoveAt($i); $g.Sections.Insert($j, $sec)
    $script:ShowPart = $sec.Id
    Show-Parts
    Show-Editor
    Save-Now
}

function Remove-Part {
    $g = $script:Guide; $sec = Get-CurrentSection
    if (-not $sec) { return }
    $name = if ($sec.Heading.Trim()) { "`"$($sec.Heading.Trim())`"" } else { 'this how-to' }
    if ($sec.Steps.Count -and -not (Show-AppMessage "Remove $name and its $(Format-Plural $sec.Steps.Count 'step')?" 'Remove a how-to' 'Remove' 'Cancel')) { return }
    $i = $g.Sections.IndexOf($sec)
    [void]$g.Sections.Remove($sec)
    $script:Part = if ($g.Sections.Count) { $g.Sections[[Math]::Min($i, $g.Sections.Count - 1)].Id } else { 'Front' }
    $script:ShowPart = $script:Part
    Show-Parts
    Show-Editor
    Save-Now
    Set-Status "Removed $name."
}

function Import-WordGuide([string]$Path) {
    $file = $Path
    if (-not $file) {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Read a guide typed in Word'; $dlg.Filter = 'Word documents (*.docx, *.doc)|*.docx;*.doc'
        if (-not $dlg.ShowDialog($script:Window)) { return }
        $file = $dlg.FileName
    }
    Set-Status "Reading $([IO.Path]::GetFileName($file))..."
    $script:Window.Cursor = [Windows.Input.Cursors]::Wait
    $r = $null
    try { $r = Read-WordGuide $file }
    finally { $script:Window.Cursor = $null }
    $g = $r.Guide
    Save-Guide $g
    [void]$script:Guides.Add($g)
    $script:UI.TxtFind.Text = ''
    $script:Guide = $null
    Show-Guides
    Open-Guide $g
    $bits = @((Format-Plural $g.Sections.Count 'how-to'), (Format-Plural (Get-StepCount $g) 'step'))
    if ($r.Pictures) { $bits += Format-Plural $r.Pictures 'picture' }
    if ($r.Little) { $bits += "$(Format-Plural $r.Little 'little picture') in the words" }
    Set-Status "Read $([IO.Path]::GetFileName($file)): $($bits -join ', '). Look it over: some steps may be better as plain text." 'Good'
}
#endregion MAIN-WINDOW

# ---------------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------------
$script:StartLook = $script:Settings.Look
$script:Part = 'Front'
try {
    Read-Guides
    $window = New-XamlWindow $mainXaml
    $script:Window = $window
    $window.Title = "$script:AppName v$script:AppVersion"   # name and version, so the title bar always shows which build is running
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width  = [Math]::Min($area.Width, [Math]::Max(1600, $area.Width * 0.85))
    $window.Height = [Math]::Min($area.Height, [Math]::Max(900, $area.Height * 0.88))
    $saved = @("$($script:Settings.Window)" -split ',' | Where-Object { $_ -ne '' })
    if ($saved.Count -ge 4) {
        $l = [double]$saved[0]; $tp = [double]$saved[1]; $wd = [double]$saved[2]; $ht = [double]$saved[3]
        $vs = [Windows.SystemParameters]::VirtualScreenWidth; $vh = [Windows.SystemParameters]::VirtualScreenHeight
        $vl = [Windows.SystemParameters]::VirtualScreenLeft; $vt = [Windows.SystemParameters]::VirtualScreenTop
        if ($wd -ge 1000 -and $ht -ge 600 -and $l -ge $vl - 50 -and $tp -ge $vt - 50 -and $l + 200 -le $vl + $vs -and $tp + 100 -le $vt + $vh) {
            $window.WindowStartupLocation = 'Manual'; $window.Left = $l; $window.Top = $tp; $window.Width = $wd; $window.Height = $ht
            if ($saved.Count -ge 5 -and $saved[4] -eq '1') { $window.WindowState = 'Maximized' }
        }
    }
    $zoom = [Math]::Max(1.0, [Math]::Min(1.3, $area.Width / 1900.0))
    if ($zoom -gt 1.01) { $window.FindName('Root').LayoutTransform = New-Object Windows.Media.ScaleTransform $zoom, $zoom }
    if ($script:AppIcon) { $window.Icon = $script:AppIcon }
    $ui = @{}
    foreach ($n in 'Root', 'ImgLogo', 'TxtSummary', 'BtnImport', 'BtnLittle', 'BtnPrint', 'BtnSaveAs', 'BtnBackup', 'BtnCancelNew', 'BtnNew', 'BtnSettings', 'BtnHelp', 'BtnAbout', 'TxtStatus',
        'BtnMore', 'BtnClearFind', 'TxtFind', 'TxtFindHint', 'TxtNoGuides', 'LstGuides', 'BtnAddPart', 'BtnCancelPart', 'BtnPartUp', 'BtnPartDown', 'BtnPartRemove', 'LstParts',
        'EditScroll', 'EditPanel', 'TxtPaper', 'Preview') { $ui[$n] = $window.FindName($n) }
    $script:UI = $ui
    $ui.ImgLogo.Source = Get-AssetImage 'How-To-Guide-Maker.png'

    $ui.BtnSettings.Add_Click({ Invoke-Safely { Show-Settings } })
    $ui.BtnHelp.Add_Click({ Show-Help })
    $ui.BtnAbout.Add_Click({ Show-About -Owner $window })
    $ui.BtnNew.Add_Click({ Invoke-Safely { New-GuideNow } })
    $ui.BtnCancelNew.Add_Click({ Invoke-Safely { Undo-NewGuide } })
    $ui.BtnImport.Add_Click({ Invoke-Safely { Import-WordGuide } })
    $ui.BtnLittle.Add_Click({ Invoke-Safely { Show-LittlePicturesAndRefresh } })
    $ui.BtnPrint.Add_Click({ Invoke-Safely { Save-Now; if (Send-GuideToPrinter $script:Guide) { Set-Status 'Sent to the printer.' 'Good' } } })
    $ui.BtnSaveAs.Add_Click({ Show-MenuOn $ui.BtnSaveAs @('A Word document (.docx)...', { Save-GuideAs 'Word' }, 'A PDF...', { Save-GuideAs 'Pdf' }, 'A web page (.html)...', { Save-GuideAs 'Html' }) })
    $ui.BtnBackup.Add_Click({ Show-MenuOn $ui.BtnBackup @('Save a backup (zip)...', { Save-Backup }, 'Restore a backup...', { Restore-Backup }) })
    $ui.BtnMore.Add_Click({
            if (-not $script:Guide) { Show-MenuOn $ui.BtnMore @('Pick a guide first', $null); return }
            Show-MenuOn $ui.BtnMore @("Make a copy of `"$(Get-GuideTitle $script:Guide)`"", { Copy-Guide }, "Remove `"$(Get-GuideTitle $script:Guide)`"...", { Remove-Guide })
        })
    $ui.BtnClearFind.Add_Click({ $ui.TxtFind.Text = ''; $ui.TxtFind.Focus() | Out-Null })
    $ui.TxtFind.Add_TextChanged({ $ui.BtnClearFind.IsEnabled = [bool]$ui.TxtFind.Text; $ui.TxtFindHint.Visibility = if ($ui.TxtFind.Text) { 'Collapsed' } else { 'Visible' }; Invoke-Safely { Show-Guides } })
    $ui.LstGuides.Add_SelectionChanged({
            if ($script:GuidesLoading -or -not $ui.LstGuides.SelectedItem) { return }
            $g = $ui.LstGuides.SelectedItem.Tag
            if ($g -ne $script:Guide) { Invoke-Safely { Open-Guide $g } }
        })
    $ui.LstParts.Add_SelectionChanged({
            if ($script:PartsLoading -or -not $ui.LstParts.SelectedItem) { return }
            $t = $ui.LstParts.SelectedItem.Tag
            $script:Part = if ($t -is [string]) { 'Front' } else { $t.Id }
            $script:ShowPart = $script:Part
            Invoke-Safely { Save-Now; Show-Parts; Show-Editor; $ui.EditScroll.ScrollToTop() }
        })
    $ui.BtnAddPart.Add_Click({ Invoke-Safely { Add-Part } })
    $ui.BtnCancelPart.Add_Click({ Invoke-Safely { Undo-NewPart } })
    $ui.BtnPartUp.Add_Click({ Invoke-Safely { Move-Part -1 } })
    $ui.BtnPartDown.Add_Click({ Invoke-Safely { Move-Part 1 } })
    $ui.BtnPartRemove.Add_Click({ Invoke-Safely { Remove-Part } })
    $ui.Preview.Add_SizeChanged({ Update-PreviewZoom })
    $window.Add_PreviewKeyDown({
            param($s, $e)
            $ctrl = [Windows.Input.Keyboard]::Modifiers -eq [Windows.Input.ModifierKeys]::Control
            if ($ctrl -and $e.Key -eq 'N') { $e.Handled = $true; Invoke-Safely { if (Get-CurrentSection) { Add-Step } else { Add-Part } } }
            elseif ($ctrl -and $e.Key -eq 'P' -and $script:Guide) { $e.Handled = $true; Invoke-Safely { Save-Now; if (Send-GuideToPrinter $script:Guide) { Set-Status 'Sent to the printer.' 'Good' } } }
            elseif ($ctrl -and $e.Key -eq 'F') { $e.Handled = $true; $ui.TxtFind.Focus() | Out-Null; $ui.TxtFind.SelectAll() }
            elseif ($e.Key -eq 'F1') { $e.Handled = $true; Show-Help }
        })

    $window.Add_ContentRendered({
            Invoke-Safely {
                Show-Guides
                if ($env:HTG_TEST_HOOK) { . $env:HTG_TEST_HOOK }
            }
        })
    $window.Add_Closing({
            try { Save-Now; Clear-UnusedPictures $script:Guide } catch { Write-AppLog "Saving on close: $($_.Exception.Message)" }
            $b = $window.RestoreBounds
            if ($b.Width -gt 0 -and $b.Height -gt 0) {
                $script:Settings.Window = '{0},{1},{2},{3},{4}' -f [int]$b.Left, [int]$b.Top, [int]$b.Width, [int]$b.Height, $(if ($window.WindowState -eq 'Maximized') { 1 } else { 0 })
            }
            Save-AppSetting
        })
    Write-AppLog "Started v$script:AppVersion from $script:ProgramDir"
    [void]$window.ShowDialog()
} catch {
    $inner = $_.Exception.InnerException
    $where = if ($inner -and $inner.ErrorRecord) { $inner.ErrorRecord.InvocationInfo.PositionMessage + ' ' + $inner.ErrorRecord.ScriptStackTrace } else { $_.InvocationInfo.PositionMessage }
    Write-AppLog "Error: $($_.Exception.Message) $where"
    [void][Windows.MessageBox]::Show("$script:AppName couldn't start:`n`n$($_.Exception.Message)`n`nDetails are in $script:LogPath", $script:AppName, 'OK', 'Error')
    exit 1
}
