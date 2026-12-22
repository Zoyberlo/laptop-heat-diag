#requires -Version 5.1
<#
.SYNOPSIS
    Вікно для heat-diag.ps1 (WPF): налаштування, хід перевірки, результат і відправка звіту поштою.
.DESCRIPTION
    Саме вікно працює без прав адміністратора. Діагностику воно запускає окремим процесом
    з правами адміністратора (запит UAC) і стежить за нею через файл статусу.
    Пошту надсилає теж вікно: Outlook не приймає команди від процесу з правами адміністратора.
#>
param(
    [string]$MailTo = '',            # empty: from defaults.local.json next to this file, if there is one
    [int]$Minutes = 15,
    [int]$StressMinutes = 8,
    [int]$CoolMinutes = 3,
    [switch]$NoStress,
    [switch]$NoScan,
    [switch]$SkipEnergy,
    [switch]$AutoStart      # press Start as soon as the window opens
)

$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xml
# A zip downloaded from mail or a messenger and unpacked in Explorer marks every file as "from the internet":
# .NET then refuses the sensor DLLs and Windows asks about every .exe. These are the program's own files: clear the mark.
try { Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue } catch { }
# The address is not built into the (public) program: a local copy may carry defaults.local.json to pre-fill it.
if (-not $MailTo) {
    try { $MailTo = [string]((Get-Content -LiteralPath (Join-Path $PSScriptRoot 'defaults.local.json') -Raw -ErrorAction Stop | ConvertFrom-Json).mailTo) } catch { }
}

# run.cmd starts this window without a console: a startup error would be invisible, so report it. Cmdlets only here:
# in ConstrainedLanguage mode (Smart App Control / App Control policy) .NET method calls fail too.
trap {
    $ErrFile = Join-Path $env:TEMP 'heat-diag-ui-error.txt'
    $where = if ($_.InvocationInfo) { 'рядок {0}: {1}' -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.Line.Trim() } else { '' }
    $msg = $_.Exception.Message + "`r`n" + $where
    $mode = $ExecutionContext.SessionState.LanguageMode
    if ("$mode" -ne 'FullLanguage') {
        $msg = 'Windows обмежує PowerShell на цьому компʼютері (режим ' + $mode + '). Так буває, коли увімкнено Smart App Control (Безпека Windows → Керування програмами та браузером) або політику App Control. У такому режимі програма працювати не може.' + "`r`n`r`n" + $msg
    }
    try { @((Get-Date -Format 's'), $msg, $_.ScriptStackTrace) | Set-Content -LiteralPath $ErrFile -Encoding UTF8 } catch { }
    $shown = $false
    try { [void][System.Windows.MessageBox]::Show(('Вікно не вдалося відкрити.' + "`r`n`r`n" + $msg + "`r`n`r`n" + 'Подробиці: ' + $ErrFile), 'Діагностика ноутбука', 'OK', 'Error'); $shown = $true } catch { }
    if (-not $shown) { try { Start-Process -FilePath "$env:WINDIR\System32\notepad.exe" -ArgumentList ('"{0}"' -f $ErrFile) } catch { } }
    exit 1
}
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Uk = [Globalization.CultureInfo]::GetCultureInfo('uk-UA')

. (Join-Path $PSScriptRoot 'mailer.ps1')   # shared: settings, mail, which laptop this is
$OldWin = Get-OldWindowsText ([Environment]::OSVersion.Version.Build)
if ($OldWin) { [void][System.Windows.MessageBox]::Show($OldWin, 'Діагностика ноутбука', 'OK', 'Warning'); exit 1 }

$Engine = Join-Path $PSScriptRoot 'heat-diag.ps1'
$ReportsDir = Join-Path $PSScriptRoot 'reports'
$StatusPath = Join-Path $env:TEMP ('heat-diag-status-{0}.json' -f [guid]::NewGuid().ToString('N').Substring(0, 8))
$Proc = $null
$CanWatch = $true
$Running = $false
$Finished = $false
$Status = $null
$StopArmedAt = $null
$StopSent = $false

# Simple MAPI: hands a message with an attachment to whatever mail program is registered (Outlook, Thunderbird...).
$MapiSource = @'
using System;
using System.Runtime.InteropServices;

namespace HeatDiagUi
{
    public static class Mapi
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private class Message
        {
            public int Reserved; public string Subject; public string NoteText; public string MessageType;
            public string DateReceived; public string ConversationId; public int Flags; public IntPtr Originator;
            public int RecipCount; public IntPtr Recips; public int FileCount; public IntPtr Files;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct Recip { public int Reserved; public int RecipClass; public string Name; public string Address; public int EidSize; public IntPtr EntryId; }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct FileDesc { public int Reserved; public int Flags; public int Position; public string PathName; public string FileName; public IntPtr FileType; }

        [DllImport("mapi32.dll", CharSet = CharSet.Unicode)]
        private static extern int MAPISendMailW(IntPtr session, IntPtr hwnd, Message message, int flags, int reserved);

        // 0 = handed to the mail program, 1 = cancelled by the user, anything else = no usable mail program.
        public static int Send(IntPtr hwnd, string to, string subject, string body, string file)
        {
            Recip r = new Recip(); r.RecipClass = 1; r.Name = to; r.Address = "SMTP:" + to;
            FileDesc f = new FileDesc(); f.Position = -1; f.PathName = file; f.FileName = System.IO.Path.GetFileName(file);
            IntPtr pr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(Recip)));
            IntPtr pf = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(FileDesc)));
            Marshal.StructureToPtr(r, pr, false);
            Marshal.StructureToPtr(f, pf, false);
            try
            {
                Message m = new Message();
                m.Subject = subject; m.NoteText = body;
                m.RecipCount = 1; m.Recips = pr; m.FileCount = 1; m.Files = pf;
                return MAPISendMailW(IntPtr.Zero, hwnd, m, 0x1 | 0x8, 0); // MAPI_LOGON_UI | MAPI_DIALOG
            }
            catch (DllNotFoundException) { return -1; }
            catch (EntryPointNotFoundException) { return -1; }
            finally
            {
                Marshal.DestroyStructure(pr, typeof(Recip)); Marshal.FreeHGlobal(pr);
                Marshal.DestroyStructure(pf, typeof(FileDesc)); Marshal.FreeHGlobal(pf);
            }
        }
    }
}
'@
$MapiOk = $true
try { if (-not ('HeatDiagUi.Mapi' -as [type])) { Add-Type -TypeDefinition $MapiSource -ErrorAction Stop } } catch { $MapiOk = $false }

# ------------------------------------------------------------------ window layout
$XamlText = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Діагностика ноутбука" Width="800" Height="720" ResizeMode="CanMinimize"
        WindowStartupLocation="CenterScreen" Background="#F3F3F3"
        FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="14" Foreground="#1A1A1A"
        UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <SolidColorBrush x:Key="Accent" Color="#0067C0"/>
    <SolidColorBrush x:Key="Muted" Color="#5F5F5F"/>

    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#E5E5E5"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="20"/>
    </Style>
    <Style x:Key="Hint" TargetType="TextBlock">
      <Setter Property="Foreground" Value="#5F5F5F"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="Margin" Value="0,2,0,0"/>
    </Style>
    <Style x:Key="RowTitle" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="SemiBold"/>
    </Style>
    <Style x:Key="Sep" TargetType="Border">
      <Setter Property="Height" Value="1"/>
      <Setter Property="Background" Value="#EBEBEB"/>
    </Style>

    <Style x:Key="Primary" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="Background" Value="#0067C0"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="22,0"/>
      <Setter Property="MinHeight" Value="36"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#1975C5"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="#3183CA"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Background" Value="#C5C5C5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Secondary" TargetType="Button">
      <Setter Property="Foreground" Value="#1A1A1A"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="Padding" Value="16,0"/>
      <Setter Property="MinHeight" Value="36"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F6F6F6"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="#EDEDED"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="#A0A0A0"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="StepBtn" TargetType="RepeatButton">
      <Setter Property="Width" Value="32"/>
      <Setter Property="Height" Value="30"/>
      <Setter Property="FontSize" Value="16"/>
      <Setter Property="Foreground" Value="#1A1A1A"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Delay" Value="400"/>
      <Setter Property="Interval" Value="80"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RepeatButton">
            <Border x:Name="Bd" Background="Transparent" CornerRadius="5">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F0F0F0"/></Trigger>
              <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="#E3E3E3"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="#B5B5B5"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Switch" TargetType="ToggleButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ToggleButton">
            <Grid Width="40" Height="20" Background="Transparent">
              <Border x:Name="Track" CornerRadius="10" Background="White" BorderBrush="#8A8A8A" BorderThickness="1"/>
              <Ellipse x:Name="Thumb" Width="12" Height="12" Fill="#5F5F5F" HorizontalAlignment="Left" Margin="4,0,0,0"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Track" Property="Background" Value="#0067C0"/>
                <Setter TargetName="Track" Property="BorderBrush" Value="#0067C0"/>
                <Setter TargetName="Thumb" Property="Fill" Value="White"/>
                <Setter TargetName="Thumb" Property="HorizontalAlignment" Value="Right"/>
                <Setter TargetName="Thumb" Property="Margin" Value="0,0,4,0"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Field" TargetType="TextBox">
      <Setter Property="Height" Value="36"/>
      <Setter Property="Padding" Value="10,0"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Border x:Name="Bd" Background="White" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0067C0"/>
                <Setter TargetName="Bd" Property="BorderThickness" Value="1,1,1,2"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="PassField" TargetType="PasswordBox">
      <Setter Property="Height" Value="36"/>
      <Setter Property="Padding" Value="10,0"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="PasswordBox">
            <Border x:Name="Bd" Background="White" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6">
              <ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0067C0"/>
                <Setter TargetName="Bd" Property="BorderThickness" Value="1,1,1,2"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Tab" TargetType="RadioButton">
      <Setter Property="Foreground" Value="#5F5F5F"/>
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Margin" Value="0,0,28,0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Grid Background="Transparent">
              <Grid.RowDefinitions><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
              <Grid>
                <TextBlock Text="{TemplateBinding Content}" FontWeight="SemiBold" Visibility="Hidden"/>
                <ContentPresenter x:Name="Text" HorizontalAlignment="Center" Margin="0,2,0,7"/>
              </Grid>
              <Border x:Name="Line" Grid.Row="1" Height="3" Width="20" CornerRadius="1.5" Background="#0067C0" Visibility="Hidden"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="#1A1A1A"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter Property="Foreground" Value="#1A1A1A"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
                <Setter TargetName="Line" Property="Visibility" Value="Visible"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <ControlTemplate x:Key="ThumbT" TargetType="Thumb">
      <Border x:Name="T" Background="#C2C2C2" CornerRadius="3"/>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="T" Property="Background" Value="#959595"/></Trigger>
        <Trigger Property="IsDragging" Value="True"><Setter TargetName="T" Property="Background" Value="#7A7A7A"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>
    <Style x:Key="PageBtn" TargetType="RepeatButton">
      <Setter Property="Focusable" Value="False"/>
      <Setter Property="IsTabStop" Value="False"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="12"/>
      <Setter Property="MinWidth" Value="12"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Track x:Name="PART_Track" IsDirectionReversed="True" Margin="5,2,1,2">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource PageBtn}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
              <Track.Thumb><Thumb Template="{StaticResource ThumbT}" MinHeight="30"/></Track.Thumb>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource PageBtn}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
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
                <Track x:Name="PART_Track" Margin="2,5,2,1">
                  <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource PageBtn}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                  <Track.Thumb><Thumb Template="{StaticResource ThumbT}" MinWidth="30"/></Track.Thumb>
                  <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource PageBtn}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
                </Track>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="Bar" TargetType="ProgressBar">
      <Setter Property="Height" Value="6"/>
      <Setter Property="Maximum" Value="100"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ProgressBar">
            <Grid ClipToBounds="True">
              <Border x:Name="PART_Track" CornerRadius="3" Background="#E6E6E6"/>
              <Border x:Name="PART_Indicator" CornerRadius="3" Background="#0067C0" HorizontalAlignment="Left"/>
              <Border x:Name="Runner" CornerRadius="3" Background="#0067C0" Width="110" HorizontalAlignment="Left" Visibility="Collapsed">
                <Border.RenderTransform><TranslateTransform X="-110"/></Border.RenderTransform>
              </Border>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsIndeterminate" Value="True">
                <Setter TargetName="PART_Indicator" Property="Visibility" Value="Collapsed"/>
                <Setter TargetName="Runner" Property="Visibility" Value="Visible"/>
                <Trigger.EnterActions>
                  <BeginStoryboard x:Name="RunSb">
                    <Storyboard RepeatBehavior="Forever">
                      <DoubleAnimation Storyboard.TargetName="Runner" Storyboard.TargetProperty="(UIElement.RenderTransform).(TranslateTransform.X)" From="-110" To="440" Duration="0:0:1.5"/>
                    </Storyboard>
                  </BeginStoryboard>
                </Trigger.EnterActions>
                <Trigger.ExitActions><StopStoryboard BeginStoryboardName="RunSb"/></Trigger.ExitActions>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Tile" TargetType="Border">
      <Setter Property="Background" Value="#F7F7F7"/>
      <Setter Property="CornerRadius" Value="6"/>
      <Setter Property="Padding" Value="12,9"/>
      <Setter Property="Margin" Value="0,0,8,8"/>
    </Style>
    <Style x:Key="TileLabel" TargetType="TextBlock">
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Foreground" Value="#5F5F5F"/>
      <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    </Style>
    <Style x:Key="TileValue" TargetType="TextBlock">
      <Setter Property="FontSize" Value="20"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,2,0,0"/>
      <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    </Style>
  </Window.Resources>

  <Grid Margin="28,20,28,14">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <Grid>
      <StackPanel>
        <TextBlock Text="Діагностика ноутбука" FontSize="26" FontWeight="SemiBold"/>
        <TextBlock Text="Нагрів, зависання, активатори й майнери." Style="{StaticResource Hint}" FontSize="14" Margin="0,4,0,0"/>
      </StackPanel>
      <Border x:Name="Pill" HorizontalAlignment="Right" VerticalAlignment="Top" Margin="0,6,0,0" CornerRadius="13" Padding="12,4" Background="#EBEBEB">
        <StackPanel Orientation="Horizontal">
          <Ellipse x:Name="PillDot" Width="8" Height="8" Fill="#8A8A8A" VerticalAlignment="Center"/>
          <TextBlock x:Name="PillText" Text="Готово до запуску" Margin="8,0,0,0" FontSize="13"/>
        </StackPanel>
      </Border>
    </Grid>

    <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,14,0,0">
      <RadioButton x:Name="TabCheck" GroupName="Tabs" Style="{StaticResource Tab}" Content="Разова перевірка" IsChecked="True"/>
      <RadioButton x:Name="TabMon" GroupName="Tabs" Style="{StaticResource Tab}" Content="Фоновий моніторинг"/>
    </StackPanel>

    <!-- 1. settings -->
    <ScrollViewer x:Name="SetupView" Grid.Row="2" Margin="0,14,0,0" VerticalScrollBarVisibility="Auto">
    <StackPanel>
      <Border Style="{StaticResource Card}" Padding="20,4">
        <StackPanel>
          <!-- right column: [stepper][хв][switch]; rows without a switch keep a 56 px spacer so steppers and switches line up -->
          <Grid Margin="0,9">
            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
              <TextBlock Text="Спостереження" Style="{StaticResource RowTitle}"/>
              <TextBlock Text="Звичайна робота, потім спокій: деякі майнери вмикаються лише тоді." Style="{StaticResource Hint}"/>
            </StackPanel>
            <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
              <Border x:Name="ObsStep" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6" Background="White">
                <StackPanel Orientation="Horizontal">
                  <RepeatButton x:Name="ObsMinus" Style="{StaticResource StepBtn}" Content="−"/>
                  <TextBlock x:Name="ObsVal" Width="40" TextAlignment="Center" VerticalAlignment="Center" FontWeight="SemiBold"/>
                  <RepeatButton x:Name="ObsPlus" Style="{StaticResource StepBtn}" Content="+"/>
                </StackPanel>
              </Border>
              <TextBlock Text="хв" Width="24" Margin="8,0,0,0" VerticalAlignment="Center" Foreground="#5F5F5F"/>
              <Border Width="56"/>
            </StackPanel>
          </Grid>
          <Border Style="{StaticResource Sep}"/>
          <Grid Margin="0,9">
            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
              <TextBlock Text="Стрес-тест процесора й памʼяті" Style="{StaticResource RowTitle}"/>
              <TextBlock Text="Процесор на 100% і перевірка RAM. Вентилятор шумітиме: це нормально." Style="{StaticResource Hint}"/>
            </StackPanel>
            <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
              <Border x:Name="StressStep" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6" Background="White">
                <StackPanel Orientation="Horizontal">
                  <RepeatButton x:Name="StressMinus" Style="{StaticResource StepBtn}" Content="−"/>
                  <TextBlock x:Name="StressVal" Width="40" TextAlignment="Center" VerticalAlignment="Center" FontWeight="SemiBold"/>
                  <RepeatButton x:Name="StressPlus" Style="{StaticResource StepBtn}" Content="+"/>
                </StackPanel>
              </Border>
              <TextBlock Text="хв" Width="24" Margin="8,0,0,0" VerticalAlignment="Center" Foreground="#5F5F5F"/>
              <ToggleButton x:Name="StressSw" Style="{StaticResource Switch}" Margin="16,0,0,0"/>
            </StackPanel>
          </Grid>
          <Border Style="{StaticResource Sep}"/>
          <Grid Margin="0,9">
            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
              <TextBlock Text="Охолодження після тесту" Style="{StaticResource RowTitle}"/>
              <TextBlock Text="Як швидко ноутбук остигає після навантаження." Style="{StaticResource Hint}"/>
            </StackPanel>
            <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
              <Border x:Name="CoolStep" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6" Background="White">
                <StackPanel Orientation="Horizontal">
                  <RepeatButton x:Name="CoolMinus" Style="{StaticResource StepBtn}" Content="−"/>
                  <TextBlock x:Name="CoolVal" Width="40" TextAlignment="Center" VerticalAlignment="Center" FontWeight="SemiBold"/>
                  <RepeatButton x:Name="CoolPlus" Style="{StaticResource StepBtn}" Content="+"/>
                </StackPanel>
              </Border>
              <TextBlock Text="хв" Width="24" Margin="8,0,0,0" VerticalAlignment="Center" Foreground="#5F5F5F"/>
              <Border Width="56"/>
            </StackPanel>
          </Grid>
          <Border Style="{StaticResource Sep}"/>
          <Grid Margin="0,9">
            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
              <TextBlock Text="Перевірка Microsoft Defender" Style="{StaticResource RowTitle}"/>
              <TextBlock Text="5–15 хв. Знайдене Defender обробить сам; активатор Windows може зникнути разом з активацією." Style="{StaticResource Hint}"/>
            </StackPanel>
            <ToggleButton x:Name="ScanSw" Grid.Column="1" Style="{StaticResource Switch}"/>
          </Grid>
          <Border Style="{StaticResource Sep}"/>
          <Grid Margin="0,9">
            <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
              <TextBlock Text="Звіт енергоспоживання" Style="{StaticResource RowTitle}"/>
              <TextBlock Text="Хвилинне трасування Windows: драйвери й програми, що не дають процесору відпочивати." Style="{StaticResource Hint}"/>
            </StackPanel>
            <ToggleButton x:Name="EnergySw" Grid.Column="1" Style="{StaticResource Switch}"/>
          </Grid>
        </StackPanel>
      </Border>

      <Border Background="#EFF6FC" BorderBrush="#CFE4F7" BorderThickness="1" CornerRadius="8" Padding="16,10" Margin="0,12,0,0">
        <TextBlock TextWrapping="Wrap" FontSize="13">Підʼєднайте зарядку й не закривайте кришку. Програма попросить права адміністратора: без них частина перевірок не працюватиме.</TextBlock>
      </Border>
      <Border x:Name="NoSensorBox" Visibility="Collapsed" Background="#FFF4CE" BorderBrush="#F2DC9B" BorderThickness="1" CornerRadius="8" Padding="16,8" Margin="0,10,0,0">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <TextBlock TextWrapping="Wrap" FontSize="13" VerticalAlignment="Center" Margin="0,0,12,0">Датчики не встановлено: справжньої температури процесора перевірка не побачить. Краще встановити їх до початку.</TextBlock>
          <Button x:Name="NoSensorBtn" Grid.Column="1" Style="{StaticResource Secondary}" VerticalAlignment="Center" Content="До датчиків"/>
        </Grid>
      </Border>
      <Border x:Name="NoAdminBox" Visibility="Collapsed" Background="#FFF4CE" BorderBrush="#F2DC9B" BorderThickness="1" CornerRadius="8" Padding="16,11" Margin="0,10,0,0">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <TextBlock x:Name="NoAdminText" TextWrapping="Wrap" FontSize="13" VerticalAlignment="Center" Margin="0,0,12,0">Права адміністратора не надано. Без них не буде SMART-деталей, звіту енергоспоживання, історії запуску програм і винятків Defender.</TextBlock>
          <Button x:Name="NoAdminBtn" Grid.Column="1" Style="{StaticResource Secondary}" Content="Запустити без них"/>
        </Grid>
      </Border>
      <Grid Margin="0,14,0,2">
        <TextBlock x:Name="Estimate" VerticalAlignment="Center" Foreground="#5F5F5F"/>
        <Button x:Name="StartBtn" Style="{StaticResource Primary}" HorizontalAlignment="Right" Content="Почати перевірку"/>
      </Grid>
    </StackPanel>
    </ScrollViewer>

    <!-- 2. progress -->
    <ScrollViewer x:Name="RunView" Grid.Row="2" Margin="0,14,0,0" Visibility="Collapsed" VerticalScrollBarVisibility="Auto">
    <Grid VerticalAlignment="Top">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="240"/>
        <ColumnDefinition Width="16"/>
        <ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>
      <Border Style="{StaticResource Card}" Padding="18,16">
        <StackPanel>
          <TextBlock Text="Етапи" FontSize="12" Foreground="#5F5F5F" Margin="0,0,0,10"/>
          <StackPanel x:Name="StageList"/>
        </StackPanel>
      </Border>
      <Border Grid.Column="2" Style="{StaticResource Card}">
        <StackPanel>
          <TextBlock x:Name="PhaseTitle" FontSize="20" FontWeight="SemiBold" Text="Огляд системи"/>
          <TextBlock x:Name="PhaseHint" Style="{StaticResource Hint}" FontSize="14" Margin="0,6,0,0" MinHeight="58"/>
          <Grid Margin="0,14,0,8">
            <TextBlock x:Name="PhaseLeft" FontSize="13" Foreground="#5F5F5F"/>
            <TextBlock x:Name="PhaseElapsed" FontSize="13" Foreground="#5F5F5F" HorizontalAlignment="Right"/>
          </Grid>
          <ProgressBar x:Name="Bar" Style="{StaticResource Bar}"/>
          <UniformGrid Columns="3" Margin="0,20,-8,0">
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T1L" Style="{StaticResource TileLabel}" Text="Процесор"/><TextBlock x:Name="T1V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T2L" Style="{StaticResource TileLabel}" Text="Частота"/><TextBlock x:Name="T2V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T3L" Style="{StaticResource TileLabel}" Text="Потужність CPU"/><TextBlock x:Name="T3V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T7L" Style="{StaticResource TileLabel}" Text="Вбудоване відео"/><TextBlock x:Name="T7V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T8L" Style="{StaticResource TileLabel}" Text="Дискретне відео"/><TextBlock x:Name="T8V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T4L" Style="{StaticResource TileLabel}" Text="SSD"/><TextBlock x:Name="T4V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T5L" Style="{StaticResource TileLabel}" Text="Вільна памʼять"/><TextBlock x:Name="T5V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T6L" Style="{StaticResource TileLabel}" Text="Ноутбук не чіпали"/><TextBlock x:Name="T6V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border Style="{StaticResource Tile}"><StackPanel><TextBlock x:Name="T9L" Style="{StaticResource TileLabel}" Text="Температура (ACPI)"/><TextBlock x:Name="T9V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
            <Border x:Name="T10B" Style="{StaticResource Tile}" Visibility="Collapsed"><StackPanel><TextBlock x:Name="T10L" Style="{StaticResource TileLabel}" Text="Вентилятор"/><TextBlock x:Name="T10V" Style="{StaticResource TileValue}" Text="—"/></StackPanel></Border>
          </UniformGrid>
          <TextBlock x:Name="TempHint" Style="{StaticResource Hint}" FontSize="12" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0" Visibility="Collapsed"/>
          <TextBlock x:Name="StepText" FontSize="12" Foreground="#8A8A8A" TextTrimming="CharacterEllipsis" Margin="0,6,0,0"/>
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="SkipBtn" Style="{StaticResource Secondary}" Content="Завершити фазу"/>
            <Button x:Name="StopBtn" Style="{StaticResource Secondary}" Content="Зупинити" Margin="8,0,0,0"/>
          </StackPanel>
        </StackPanel>
      </Border>
    </Grid>
    </ScrollViewer>

    <!-- 3. result -->
    <Grid x:Name="DoneView" Grid.Row="2" Margin="0,14,0,0" Visibility="Collapsed">
      <Grid.RowDefinitions>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>
      <Border Style="{StaticResource Card}" Padding="0">
        <Grid>
          <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
          </Grid.RowDefinitions>
          <StackPanel Margin="20,16,20,8">
            <TextBlock x:Name="DoneTitle" FontSize="20" FontWeight="SemiBold" Text="Перевірку завершено"/>
            <TextBlock x:Name="DoneCounts" Style="{StaticResource Hint}" FontSize="14" Margin="0,4,0,0"/>
          </StackPanel>
          <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Padding="20,4,14,14">
            <StackPanel x:Name="FindingsList"/>
          </ScrollViewer>
        </Grid>
      </Border>
      <Border Grid.Row="1" Style="{StaticResource Card}" Margin="0,14,0,0" Padding="20,16">
        <StackPanel>
          <TextBlock Text="Надіслати звіт" Style="{StaticResource RowTitle}"/>
          <TextBlock x:Name="ZipText" Style="{StaticResource Hint}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,10"/>
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="MailBox" Style="{StaticResource Field}"/>
            <Button x:Name="SendBtn" Grid.Column="1" Style="{StaticResource Primary}" Content="Надіслати" Margin="10,0,0,0"/>
            <Button x:Name="FolderBtn" Grid.Column="2" Style="{StaticResource Secondary}" Content="Відкрити папку" Margin="8,0,0,0"/>
          </Grid>
          <TextBlock x:Name="SendStatus" TextWrapping="Wrap" FontSize="13" Margin="0,10,0,0" Visibility="Collapsed"/>
        </StackPanel>
      </Border>
    </Grid>

    <!-- 4. background monitor -->
    <ScrollViewer x:Name="MonView" Grid.Row="2" Margin="0,14,0,0" VerticalScrollBarVisibility="Auto" Visibility="Collapsed">
      <StackPanel>
        <Border Style="{StaticResource Card}" Padding="20,16">
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
            <Ellipse x:Name="MonDot" Width="12" Height="12" Fill="#8A8A8A" VerticalAlignment="Top" Margin="0,8,14,0"/>
            <StackPanel Grid.Column="1">
              <TextBlock x:Name="MonTitle" FontSize="18" FontWeight="SemiBold" Text="Моніторинг вимкнено"/>
              <TextBlock x:Name="MonInfo" Style="{StaticResource Hint}" FontSize="13.5" Margin="0,4,0,0"/>
              <TextBlock x:Name="MonInfo2" Style="{StaticResource Hint}" FontSize="13.5" Margin="0,3,0,0" Visibility="Collapsed"/>
            </StackPanel>
          </Grid>
        </Border>
        <TextBlock Text="Підготовка" FontSize="14" FontWeight="SemiBold" Margin="2,18,0,8"/>
        <Border Style="{StaticResource Card}" Padding="20,2">
          <StackPanel>
            <Grid Margin="0,11">
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <Border x:Name="ChkAppIcon" Width="22" Height="22" CornerRadius="11" Background="#EDEDED" VerticalAlignment="Top" Margin="0,0,12,0">
                <TextBlock x:Name="ChkAppGlyph" Text="…" FontFamily="Segoe UI Symbol" FontSize="12" FontWeight="Bold" Foreground="#5F5F5F" HorizontalAlignment="Center" VerticalAlignment="Center"/>
              </Border>
              <StackPanel Grid.Column="1" VerticalAlignment="Center">
                <TextBlock Text="Програма" Style="{StaticResource RowTitle}"/>
                <TextBlock x:Name="ChkAppText" Style="{StaticResource Hint}"/>
              </StackPanel>
            </Grid>            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,11">
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <Border x:Name="ChkNetIcon" Width="22" Height="22" CornerRadius="11" Background="#EDEDED" VerticalAlignment="Top" Margin="0,0,12,0">
                <TextBlock x:Name="ChkNetGlyph" Text="…" FontFamily="Segoe UI Symbol" FontSize="12" FontWeight="Bold" Foreground="#5F5F5F" HorizontalAlignment="Center" VerticalAlignment="Center"/>
              </Border>
              <StackPanel Grid.Column="1" VerticalAlignment="Center">
                <TextBlock Text="Звʼязок із поштою" Style="{StaticResource RowTitle}"/>
                <TextBlock x:Name="ChkNetText" Style="{StaticResource Hint}"/>
              </StackPanel>
              <Button x:Name="ChkNetBtn" Grid.Column="2" Style="{StaticResource Secondary}" VerticalAlignment="Center" Margin="12,0,0,0" Visibility="Collapsed"/>
            </Grid>            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,11">
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <Border x:Name="ChkHwIcon" Width="22" Height="22" CornerRadius="11" Background="#EDEDED" VerticalAlignment="Top" Margin="0,0,12,0">
                <TextBlock x:Name="ChkHwGlyph" Text="…" FontFamily="Segoe UI Symbol" FontSize="12" FontWeight="Bold" Foreground="#5F5F5F" HorizontalAlignment="Center" VerticalAlignment="Center"/>
              </Border>
              <StackPanel Grid.Column="1" VerticalAlignment="Center">
                <TextBlock Text="Температура процесора й вентилятор (необовʼязково)" Style="{StaticResource RowTitle}"/>
                <TextBlock x:Name="ChkHwText" Style="{StaticResource Hint}"/>
              </StackPanel>
              <Button x:Name="ChkHwBtn" Grid.Column="2" Style="{StaticResource Secondary}" VerticalAlignment="Center" Margin="12,0,0,0" Visibility="Collapsed"/>
            </Grid>          </StackPanel>
        </Border>
        <TextBlock Text="Пошта для звітів" FontSize="14" FontWeight="SemiBold" Margin="2,18,0,8"/>
        <Border Style="{StaticResource Card}" Padding="20,4">          <StackPanel>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="280"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Куди надсилати звіти" Style="{StaticResource RowTitle}"/>
              </StackPanel>
              <TextBox x:Name="MonTo" Grid.Column="1" Style="{StaticResource Field}"/>
            </Grid>
            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="280"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Скринька Gmail, з якої надсилати" Style="{StaticResource RowTitle}"/>
                <TextBlock Text="Можна ту саму, що й отримувач." Style="{StaticResource Hint}"/>
              </StackPanel>
              <TextBox x:Name="MonFrom" Grid.Column="1" Style="{StaticResource Field}"/>
            </Grid>
            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="280"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Пароль застосунку Gmail" Style="{StaticResource RowTitle}"/>
                <TextBlock x:Name="MonPassHint" Style="{StaticResource Hint}">Не звичайний пароль, а код із 16 літер зі сторінки <Hyperlink x:Name="MonPassLink" NavigateUri="https://myaccount.google.com/apppasswords" Foreground="#0067C0">паролів застосунків</Hyperlink>. Як його отримати, описано нижче.</TextBlock>
              </StackPanel>
              <StackPanel Grid.Column="1" VerticalAlignment="Center">
                <PasswordBox x:Name="MonPass" Style="{StaticResource PassField}"/>
                <TextBlock x:Name="MonPassSaved" Text="✓ Пароль збережено. Вводьте, лише щоб змінити." FontSize="12" Foreground="#0F7B0F" Margin="2,5,0,0" TextWrapping="Wrap" Visibility="Collapsed"/>
              </StackPanel>
            </Grid>
            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Щоденний звіт" Style="{StaticResource RowTitle}"/>
                <TextBlock Text="Якщо в цей час ноутбук вимкнений, звіт прийде після ввімкнення." Style="{StaticResource Hint}"/>
              </StackPanel>
              <Border Grid.Column="1" BorderBrush="#D1D1D1" BorderThickness="1" CornerRadius="6" Background="White" VerticalAlignment="Center">
                <StackPanel Orientation="Horizontal">
                  <RepeatButton x:Name="MonHourMinus" Style="{StaticResource StepBtn}" Content="−"/>
                  <TextBlock x:Name="MonHourVal" Width="56" TextAlignment="Center" VerticalAlignment="Center" FontWeight="SemiBold"/>
                  <RepeatButton x:Name="MonHourPlus" Style="{StaticResource StepBtn}" Content="+"/>
                </StackPanel>
              </Border>
            </Grid>
          </StackPanel>
        </Border>
        <TextBlock Text="Що ще робить монітор" FontSize="14" FontWeight="SemiBold" Margin="2,18,0,8"/>
        <Border Style="{StaticResource Card}" Padding="20,4">
          <StackPanel>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Термінові листи" Style="{StaticResource RowTitle}"/>
                <TextBlock Text="Одразу, не чекаючи щоденного звіту: аварійне вимкнення, процесор на межі перегріву понад хвилину, вентилятор стоїть при гарячому процесорі, повне зависання системи, програма пише на диск 2+ ГБ на годину (чи сам диск отримує 50+ ГБ) пів години поспіль, нові помилки диска чи сильний знос SSD, на диску C: менше 5 ГБ. Не частіше разу на 6 год для кожного виду й не більше 4 на день." Style="{StaticResource Hint}"/>
              </StackPanel>
              <ToggleButton x:Name="MonAlerts" Grid.Column="1" Style="{StaticResource Switch}" VerticalAlignment="Center"/>
            </Grid>
            <Border Style="{StaticResource Sep}"/>
            <Grid Margin="0,10">
              <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Тест охолодження раз на тиждень" Style="{StaticResource RowTitle}"/>
                <TextBlock Text="3 хв повного навантаження, коли ноутбук від мережі й ним 20 хв не користуються (з 8:00 до 22:00). Зупиняється, щойно хтось торкнеться миші чи клавіатури. Результат і порівняння з минулими тижнями — у щоденному звіті." Style="{StaticResource Hint}"/>
              </StackPanel>
              <ToggleButton x:Name="MonWeekly" Grid.Column="1" Style="{StaticResource Switch}" VerticalAlignment="Center"/>
            </Grid>
          </StackPanel>
        </Border>
        <TextBlock x:Name="MonMsg" TextWrapping="Wrap" FontSize="13" Margin="0,12,0,0" Visibility="Collapsed"/>
        <Grid Margin="0,14,0,0">
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Left">
            <Button x:Name="MonNow" Style="{StaticResource Secondary}" Content="Надіслати звіт зараз"/>
            <Button x:Name="MonOpen" Style="{StaticResource Secondary}" Content="Відкрити дані" Margin="8,0,0,0"/>
            <Button x:Name="MonOff" Style="{StaticResource Secondary}" Content="Вимкнути" Margin="8,0,0,0"/>
          </StackPanel>
          <Button x:Name="MonOn" Style="{StaticResource Primary}" HorizontalAlignment="Right" Content="Увімкнути моніторинг"/>
        </Grid>
        <Border Style="{StaticResource Card}" Padding="20,12" Margin="0,12,0,0">
          <StackPanel>
            <ToggleButton x:Name="HelpToggle" Cursor="Hand" HorizontalAlignment="Left">
              <ToggleButton.Template>
                <ControlTemplate TargetType="ToggleButton">
                  <StackPanel Orientation="Horizontal" Background="Transparent">
                    <TextBlock Text="Як отримати пароль застосунку: покроково" FontWeight="SemiBold" Foreground="#0067C0"/>
                    <TextBlock x:Name="Arrow" Text="  ▾" Foreground="#0067C0"/>
                  </StackPanel>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsChecked" Value="True"><Setter TargetName="Arrow" Property="Text" Value="  ▴"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
              </ToggleButton.Template>
            </ToggleButton>
            <StackPanel x:Name="HelpBody" Visibility="Collapsed" Margin="0,10,0,0">
              <TextBlock TextWrapping="Wrap" FontSize="13" Margin="0,0,0,8"><Run FontWeight="SemiBold">1.</Run>  На телефоні чи будь-якому компʼютері увійдіть у скриньку Gmail, з якої надсилатимуться звіти. Можна заздалегідь, не на цьому ноутбуці.</TextBlock>
              <TextBlock TextWrapping="Wrap" FontSize="13" Margin="0,0,0,8"><Run FontWeight="SemiBold">2.</Run>  Увімкніть <Hyperlink x:Name="Help2sv" NavigateUri="https://myaccount.google.com/signinoptions/twosv" Foreground="#0067C0">двоетапну перевірку</Hyperlink>, якщо її ще нема: Google попросить номер телефону.</TextBlock>
              <TextBlock TextWrapping="Wrap" FontSize="13" Margin="0,0,0,8"><Run FontWeight="SemiBold">3.</Run>  Відкрийте <Hyperlink x:Name="HelpApp" NavigateUri="https://myaccount.google.com/apppasswords" Foreground="#0067C0">myaccount.google.com/apppasswords</Hyperlink>, введіть будь-яку назву (наприклад, «laptop-diag») і натисніть «Створити». Google один раз покаже код із 16 літер: перепишіть або скопіюйте його.</TextBlock>
              <TextBlock TextWrapping="Wrap" FontSize="13" Margin="0,0,0,8"><Run FontWeight="SemiBold">4.</Run>  Тут, на цьому ноутбуці, впишіть код у поле «Пароль застосунку» (пробіли не заважають) і натисніть «Увімкнути моніторинг». Прийде тестовий лист; якщо його нема у «Вхідних», перегляньте «Спам».</TextBlock>
              <TextBlock TextWrapping="Wrap" FontSize="12.5" Foreground="#5F5F5F">Якщо Google пише, що паролі застосунків недоступні: не ввімкнена двоетапна перевірка, або це робоча скринька, де адміністратор їх заборонив (тоді візьміть звичайну @gmail.com). Після зміни пароля від Google-акаунта коди застосунків перестають діяти: створіть новий і натисніть тут «Зберегти зміни».</TextBlock>
            </StackPanel>
          </StackPanel>
        </Border>
        <Border Background="#EFF6FC" BorderBrush="#CFE4F7" BorderThickness="1" CornerRadius="8" Padding="16,11" Margin="0,12,0,0">
          <TextBlock TextWrapping="Wrap" FontSize="13">Працює непомітно, без вікна: показники кожні 10 секунд з низьким пріоритетом і в режимі ефективності Windows. Запускається сам після входу в Windows. Пароль зберігається зашифрованим: прочитати його може лише ваш обліковий запис Windows на цьому ноутбуці.</TextBlock>
        </Border>
      </StackPanel>
    </ScrollViewer>

    <TextBlock x:Name="Links" Grid.Row="3" FontSize="12" Foreground="#5F5F5F" Margin="0,14,0,0" TextWrapping="Wrap"/>
  </Grid>
</Window>
'@

$win = [Windows.Markup.XamlReader]::Parse($XamlText)
# Release number (version.txt comes with every GitHub release; a copy without it is not from a release).
$AppVer = ''
try { $vf = Join-Path $PSScriptRoot 'version.txt'; if (Test-Path -LiteralPath $vf) { $AppVer = ([IO.File]::ReadAllText($vf)).Trim() } } catch { }
if ($AppVer) { $win.Title = 'Діагностика ноутбука · версія ' + $AppVer }
$WorkH = [Windows.SystemParameters]::WorkArea.Height
if ($WorkH -gt 0 -and $WorkH - 20 -lt $win.Height) { $win.Height = [math]::Max(540, $WorkH - 20) }
$ui = @{}
foreach ($m in [regex]::Matches($XamlText, 'x:Name="(\w+)"')) {
    $el = $win.FindName($m.Groups[1].Value)
    if ($el) { $ui[$m.Groups[1].Value] = $el }
}

foreach ($v in 'SetupView', 'RunView', 'DoneView', 'MonView') { if ($ui[$v]) { $ui[$v].FocusVisualStyle = $null } }
function New-Brush([string]$Hex) {
    $b = New-Object Windows.Media.SolidColorBrush ([Windows.Media.ColorConverter]::ConvertFromString($Hex))
    $b.Freeze(); $b
}
$C = @{
    Accent = New-Brush '#0067C0'; Text = New-Brush '#1A1A1A'; Muted = New-Brush '#5F5F5F'; Faint = New-Brush '#9A9A9A'
    Green = New-Brush '#0F7B0F'; Red = New-Brush '#C42B1C'; Line = New-Brush '#C8C8C8'; White = New-Brush '#FFFFFF'
}

# ------------------------------------------------------------------ settings screen
$Vals = @{ Obs = $Minutes; Stress = $StressMinutes; Cool = $CoolMinutes }
$Limits = @{ Obs = @(1, 600); Stress = @(1, 60); Cool = @(0, 30) }

function Get-EstimateMin {
    $m = 3 + $Vals.Obs + 2
    if ($ui.StressSw.IsChecked) { $m += $Vals.Stress + $Vals.Cool }
    if ($ui.EnergySw.IsChecked) { $m += 1 }
    if ($ui.ScanSw.IsChecked) { $m += 10 }
    $m
}
function Update-Estimate {
    $m = Get-EstimateMin
    $ui.Estimate.Text = if ($m -ge 60) { 'Займе близько {0} год {1} хв' -f [math]::Floor($m / 60), ($m % 60) } else { 'Займе близько {0} хв' -f $m }
}
function Set-Val([string]$Key, [int]$Value) {
    $Vals[$Key] = [math]::Max($Limits[$Key][0], [math]::Min($Limits[$Key][1], $Value))
    $ui[$Key + 'Val'].Text = [string]$Vals[$Key]
    Update-Estimate
}
foreach ($k in 'Obs', 'Stress', 'Cool') {
    $ui[$k + 'Minus'].Tag = $k
    $ui[$k + 'Plus'].Tag = $k
    $ui[$k + 'Minus'].Add_Click({ param($s) $key = [string]$s.Tag; Set-Val $key ($Vals[$key] - $(if ($key -eq 'Obs' -and $Vals[$key] -gt 30) { 5 } else { 1 })) })
    $ui[$k + 'Plus'].Add_Click({ param($s) $key = [string]$s.Tag; Set-Val $key ($Vals[$key] + $(if ($key -eq 'Obs' -and $Vals[$key] -ge 30) { 5 } else { 1 })) })
}
$ui.StressSw.IsChecked = -not $NoStress
$ui.ScanSw.IsChecked = -not $NoScan
$ui.EnergySw.IsChecked = -not $SkipEnergy
function Update-StressRow { $on = [bool]$ui.StressSw.IsChecked; $ui.StressStep.IsEnabled = $on; $ui.CoolStep.IsEnabled = $on; $ui.StressStep.Opacity = $(if ($on) { 1 } else { 0.45 }); $ui.CoolStep.Opacity = $ui.StressStep.Opacity; Update-Estimate }
foreach ($sw in $ui.StressSw, $ui.ScanSw, $ui.EnergySw) { $sw.Add_Click({ Update-StressRow }) }
foreach ($k in 'Obs', 'Stress', 'Cool') { Set-Val $k $Vals[$k] }
Update-StressRow
$ui.MailBox.Text = $MailTo

$LinkDefs = [ordered]@{
    'HWiNFO'           = 'https://www.hwinfo.com/download/'
    'Process Explorer' = 'https://download.sysinternals.com/files/ProcessExplorer.zip'
    'Autoruns'         = 'https://download.sysinternals.com/files/Autoruns.zip'
    'Safety Scanner'   = 'https://learn.microsoft.com/en-us/defender-endpoint/safety-scanner-download'
}
# the maker's page for this very laptop (Lenovo: by the machine type; HP, Asus, Acer: their search page)
$Laptop = Get-LaptopHelp (Get-LaptopId)
if ($Laptop.Drivers) { $LinkDefs[$(if ($Laptop.Bios) { 'Драйвери ' + $Laptop.Brand } else { 'Драйвери й BIOS ' + $Laptop.Brand })] = $Laptop.Drivers }
if ($Laptop.Bios) { $LinkDefs['BIOS ' + $Laptop.Brand] = $Laptop.Bios }
if ($Laptop.AppUrl) { $LinkDefs[$Laptop.App] = $Laptop.AppUrl }
[void]$ui.Links.Inlines.Add((New-Object Windows.Documents.Run 'Ще інструменти:   '))
$first = $true
foreach ($k in $LinkDefs.Keys) {
    if (-not $first) { [void]$ui.Links.Inlines.Add((New-Object Windows.Documents.Run '   ·   ')) }
    $first = $false
    $h = New-Object Windows.Documents.Hyperlink (New-Object Windows.Documents.Run $k)
    $h.Tag = $LinkDefs[$k]
    $h.Foreground = $C.Accent
    $h.TextDecorations = $null
    $h.Cursor = [Windows.Input.Cursors]::Hand
    $h.Add_Click({ param($s) try { Start-Process ([string]$s.Tag) } catch { } })
    [void]$ui.Links.Inlines.Add($h)
}

function Set-Pill([string]$Text, [string]$Dot, [string]$Back) {
    $ui.PillText.Text = $Text
    $ui.PillDot.Fill = New-Brush $Dot
    $ui.Pill.Background = New-Brush $Back
}
$CheckView = 'setup'
function Update-Tabs {
    $mon = [bool]$ui.TabMon.IsChecked
    $ui.SetupView.Visibility = $(if (-not $mon -and $script:CheckView -eq 'setup') { 'Visible' } else { 'Collapsed' })
    $ui.RunView.Visibility = $(if (-not $mon -and $script:CheckView -eq 'run') { 'Visible' } else { 'Collapsed' })
    $ui.DoneView.Visibility = $(if (-not $mon -and $script:CheckView -eq 'done') { 'Visible' } else { 'Collapsed' })
    $ui.MonView.Visibility = $(if ($mon) { 'Visible' } else { 'Collapsed' })
    $ui.Pill.Visibility = $(if ($mon) { 'Hidden' } else { 'Visible' })
    if (-not $mon -and $script:CheckView -eq 'setup') { $ui.NoSensorBox.Visibility = $(if (Test-SensorDriver) { 'Collapsed' } else { 'Visible' }) }
    # Switch the tab at once; the status (task lookup, state file) fills in right after the frame is drawn.
    if ($mon) { [void]$win.Dispatcher.BeginInvoke([Action] { Update-MonInstalled; Update-MonView; Update-MonChecks }, [Windows.Threading.DispatcherPriority]::Background); $monTimer.Start() }
}
function Show-View([string]$Name) {
    $script:CheckView = $Name
    if ($Name -ne 'setup' -and -not $ui.TabCheck.IsChecked) { $ui.TabCheck.IsChecked = $true }
    Update-Tabs
}

# ------------------------------------------------------------------ progress screen
$StageDefs = [ordered]@{
    snapshot = @{ Name = 'Огляд системи'; Sub = '2–4 хв' }
    observe  = @{ Name = 'Спостереження'; Sub = '' }
    stress   = @{ Name = 'Стрес-тест'; Sub = '' }
    cool     = @{ Name = 'Охолодження'; Sub = '' }
    reports  = @{ Name = 'Звіти Windows'; Sub = '1–2 хв' }
    scan     = @{ Name = 'Перевірка Defender'; Sub = '5–15 хв' }
    summary  = @{ Name = 'Підсумок і архів'; Sub = 'до хвилини' }
}
$Hints = @{
    snapshot = 'Збираю дані про залізо, драйвери, журнали подій, активацію й автозапуск. Можна працювати як зазвичай.'
    observe  = 'Попрацюйте кілька хвилин як зазвичай, потім залиште ноутбук у спокої з відкритою кришкою: деякі майнери вмикаються лише тоді, коли компʼютер ніхто не чіпає.'
    stress   = 'Процесор на 100% і перевірка памʼяті. Вентилятор шумітиме, ноутбук нагріється: так і має бути. Не користуйтеся ним до кінця тесту.'
    cool     = 'Ноутбук остигає після навантаження. Не чіпайте його.'
    reports  = 'Windows складає звіти про енергоспоживання і сон. Залиште ноутбук як є.'
    scan     = 'Microsoft Defender перевіряє систему. Знайдене він обробить за своїми налаштуваннями.'
    summary  = 'Складаю підсумок і пакую архів.'
}
$StageRows = @{}
$ActiveStages = @()

function Get-ActiveStages {
    $keys = @('snapshot', 'observe')
    if ($ui.StressSw.IsChecked) { $keys += 'stress'; if ($Vals.Cool -gt 0) { $keys += 'cool' } }
    $keys += 'reports'
    if ($ui.ScanSw.IsChecked) { $keys += 'scan' }
    $keys + 'summary'
}

function Build-Stages {
    $script:ActiveStages = @(Get-ActiveStages)
    $ui.StageList.Children.Clear()
    $StageRows.Clear()
    foreach ($k in $ActiveStages) {
        $sub = $StageDefs[$k].Sub
        if ($k -eq 'observe') { $sub = '{0} хв' -f $Vals.Obs }
        if ($k -eq 'stress') { $sub = '{0} хв' -f $Vals.Stress }
        if ($k -eq 'cool') { $sub = '{0} хв' -f $Vals.Cool }
        $row = New-Object Windows.Controls.Grid
        $row.Margin = '0,0,0,14'
        $c0 = New-Object Windows.Controls.ColumnDefinition; $c0.Width = '34'
        $c1 = New-Object Windows.Controls.ColumnDefinition
        $row.ColumnDefinitions.Add($c0); $row.ColumnDefinitions.Add($c1)
        $marker = New-Object Windows.Controls.Grid
        $marker.Width = 22; $marker.Height = 22; $marker.VerticalAlignment = 'Top'; $marker.Margin = '0,1,0,0'
        $dot = New-Object Windows.Shapes.Ellipse
        $inner = New-Object Windows.Shapes.Ellipse
        $inner.Width = 8; $inner.Height = 8; $inner.Fill = $C.White
        $check = New-Object Windows.Controls.TextBlock
        $check.Text = [string][char]0x2713; $check.Foreground = $C.White; $check.FontSize = 13; $check.FontWeight = 'Bold'
        $check.HorizontalAlignment = 'Center'; $check.VerticalAlignment = 'Center'
        [void]$marker.Children.Add($dot); [void]$marker.Children.Add($inner); [void]$marker.Children.Add($check)
        $texts = New-Object Windows.Controls.StackPanel
        [Windows.Controls.Grid]::SetColumn($texts, 1)
        $name = New-Object Windows.Controls.TextBlock
        $name.Text = $StageDefs[$k].Name
        $subT = New-Object Windows.Controls.TextBlock
        $subT.Text = $sub; $subT.FontSize = 12; $subT.Foreground = $C.Faint
        [void]$texts.Children.Add($name); [void]$texts.Children.Add($subT)
        [void]$row.Children.Add($marker); [void]$row.Children.Add($texts)
        [void]$ui.StageList.Children.Add($row)
        $StageRows[$k] = @{ Dot = $dot; Inner = $inner; Check = $check; Name = $name }
    }
}

function Set-Stages([string]$Current) {
    $cur = if ($Current -eq 'done') { $ActiveStages.Count } else { [array]::IndexOf($ActiveStages, $Current) }
    for ($i = 0; $i -lt $ActiveStages.Count; $i++) {
        $r = $StageRows[$ActiveStages[$i]]
        if ($i -lt $cur) {
            $r.Dot.Fill = $C.Green; $r.Dot.Stroke = $null; $r.Inner.Visibility = 'Collapsed'; $r.Check.Visibility = 'Visible'
            $r.Name.Foreground = $C.Text; $r.Name.FontWeight = 'Normal'
        } elseif ($i -eq $cur) {
            $r.Dot.Fill = $C.Accent; $r.Dot.Stroke = $null; $r.Inner.Visibility = 'Visible'; $r.Check.Visibility = 'Collapsed'
            $r.Name.Foreground = $C.Text; $r.Name.FontWeight = 'SemiBold'
        } else {
            $r.Dot.Fill = $C.White; $r.Dot.Stroke = $C.Line; $r.Dot.StrokeThickness = 1.5; $r.Inner.Visibility = 'Collapsed'; $r.Check.Visibility = 'Collapsed'
            $r.Name.Foreground = $C.Muted; $r.Name.FontWeight = 'Normal'
        }
    }
}

function Get-Num($V) {
    if ($null -eq $V -or "$V" -eq '') { return $null }
    $d = 0.0
    if ([double]::TryParse([string]$V, [Globalization.NumberStyles]::Float, $Inv, [ref]$d)) { return $d }
    $null
}
function Format-Clock([double]$Sec) { '{0}:{1:00}' -f [math]::Floor($Sec / 60), [math]::Floor($Sec % 60) }

# The check reads the CPU sensor only when the PawnIO driver was there at its start, and only with admin rights.
function Test-SensorDriver { Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PawnIO' }
$TempSeen = ''            # what this run has shown so far: 'cpu' (real sensor), 'zone' (ACPI) or nothing
$RunDriver = $false
$RunElevated = $false
# Why there is no real CPU temperature and what to press. Line: under the tiles, one line only (a second one would push
# the buttons out of the window). Full: the whole explanation, on hover.
function Get-TempHint([string]$Seen, [bool]$Driver, [bool]$Elevated) {
    if ($Seen -eq 'cpu') { return $null }
    $zone = $Seen -eq 'zone'
    $what = if ($zone) { 'ACPI — це температура від материнської плати, а не датчик процесора. На багатьох ноутбуках вона несправжня.' }
        else { 'Windows на цьому компʼютері не віддає температуру. Це не поломка, решта перевірки працює.' }
    if (-not $Driver) {
        $line = if ($zone) { 'Це плата, не процесор. Точніше: «Фоновий моніторинг» → «Встановити»' } else { 'Щоб її бачити: «Фоновий моніторинг» → «Підготовка» → «Встановити»' }
        $do = 'Щоб бачити температуру процесора: «Фоновий моніторинг» → «Підготовка» → «Встановити», потім почніть перевірку знову.'
    } elseif (-not $Elevated) {
        $line = 'Датчики читаються лише з правами адміністратора: почніть знову'
        $do = 'Датчики встановлено, але без прав адміністратора вони не читаються: почніть перевірку знову й погодьтеся на запит Windows.'
    } else {
        $line = 'Датчик не відповів: див. «Фоновий моніторинг» → «Підготовка»'
        $do = 'Датчики встановлено, але процесор температури не віддав: подивіться рядок про температуру у «Фоновий моніторинг» → «Підготовка».'
    }
    @{ Line = $line; Full = $what + "`r`n" + $do }
}

function Update-View($St) {
    $stage = [string]$St.stage
    if (-not $stage) { return }
    Set-Stages $stage
    if ($StageDefs.Contains($stage)) { $ui.PhaseTitle.Text = $StageDefs[$stage].Name; $ui.PhaseHint.Text = $Hints[$stage] }
    $timed = $stage -in 'observe', 'stress', 'cool' -and $St.phaseTotal -gt 0
    if ($timed) {
        $ui.Bar.IsIndeterminate = $false
        $ui.Bar.Value = [math]::Min(100, [math]::Max(0, $St.phaseSec / $St.phaseTotal * 100))
        $ui.PhaseLeft.Text = 'Цей етап: ще {0} з {1}' -f (Format-Clock ([math]::Max(0, $St.phaseTotal - $St.phaseSec))), (Format-Clock $St.phaseTotal)
        $ui.SkipBtn.IsEnabled = $true
    } else {
        $ui.Bar.IsIndeterminate = $true
        $ui.PhaseLeft.Text = if ($StageDefs.Contains($stage) -and $StageDefs[$stage].Sub) { 'Зазвичай ' + $StageDefs[$stage].Sub } else { '' }
        $ui.SkipBtn.IsEnabled = $false
    }
    if ($script:StartedAt) { $ui.PhaseElapsed.Text = 'Від початку перевірки ' + (Format-Clock ((Get-Date) - $script:StartedAt).TotalSeconds) }
    $ui.StepText.Text = [string]$St.step

    $lv = $St.live
    $cpu = Get-Num $lv.cpu; $mhz = Get-Num $lv.mhz; $w = Get-Num $lv.w; $ssd = Get-Num $lv.ssd; $free = Get-Num $lv.freeMB; $idle = Get-Num $lv.idle
    $ui.T1V.Text = $(if ($null -ne $cpu) { '{0}%' -f [math]::Round($cpu) } else { '—' })
    $ui.T2V.Text = $(if ($mhz) { ([math]::Round($mhz / 1000, 2)).ToString('0.00', $Uk) + ' ГГц' } else { '—' })
    $ui.T3V.Text = $(if ($w) { ([math]::Round($w, 1)).ToString('0.#', $Uk) + ' Вт' } else { '—' })
    $ui.T4V.Text = $(if ($ssd) { '{0} °C' -f [math]::Round($ssd) } else { '—' })
    # Video: integrated and discrete separately; "немає" tells at once that the laptop has no such GPU.
    $gI = Get-Num $lv.gpuI; $gD = Get-Num $lv.gpuD; $gDC = Get-Num $lv.gpuDC; $zone = Get-Num $lv.zone
    $ui.T7V.Text = $(if ($null -ne $gI) { '{0}%' -f [math]::Round($gI) } elseif ($lv -and $lv.PSObject.Properties['hasI'] -and -not $lv.hasI) { 'немає' } else { '—' })
    $ui.T8V.Text = $(if ($null -ne $gD) { '{0}%' -f [math]::Round($gD) } elseif ($lv -and $lv.PSObject.Properties['hasD'] -and -not $lv.hasD) { 'немає' } else { '—' })
    $ui.T8L.Text = $(if ($null -ne $gDC) { 'Дискретне · {0} °C' -f [math]::Round($gDC) } else { 'Дискретне відео' })
    # Real CPU temperature from LibreHardwareMonitor when the PawnIO driver is there, else the ACPI zone.
    $cpuC = Get-Num $lv.cpuC; $fan = Get-Num $lv.fan
    # Without either the tile says so in words, and a line under the tiles tells what to press. One missed reading of a
    # sensor that did answer in this run is only a dash.
    if ($null -ne $cpuC) { $script:TempSeen = 'cpu' } elseif ($zone -and $script:TempSeen -ne 'cpu') { $script:TempSeen = 'zone' }
    $sampled = [bool]($lv -and $lv.PSObject.Properties['cpu'])
    if ($script:TempSeen -eq 'cpu') { $ui.T9L.Text = 'Процесор (датчик)'; $ui.T9V.Text = $(if ($null -ne $cpuC) { '{0} °C' -f [math]::Round($cpuC) } else { '—' }) }
    elseif ($script:TempSeen -eq 'zone') { $ui.T9L.Text = 'Температура (ACPI)'; $ui.T9V.Text = $(if ($zone) { '{0} °C' -f [math]::Round($zone) } else { '—' }) }
    else { $ui.T9L.Text = 'Температура CPU'; $ui.T9V.Text = $(if (-not $sampled) { '—' } elseif ($script:RunDriver) { 'немає даних' } else { 'немає датчика' }) }
    $ui.T9V.FontSize = $(if ($sampled -and -not $script:TempSeen) { 15 } else { 20 })   # words have to fit into the tile
    $hint = $(if ($sampled) { Get-TempHint $script:TempSeen $script:RunDriver $script:RunElevated } else { $null })
    if ($hint) { $ui.TempHint.Text = $hint.Line; $ui.TempHint.ToolTip = $hint.Full; $ui.T9V.ToolTip = $hint.Full; $ui.TempHint.Visibility = 'Visible' }
    else { $ui.TempHint.Text = ''; $ui.T9V.ToolTip = $null; $ui.TempHint.Visibility = 'Collapsed' }
    # Fan (where the laptop gives it): in the "discrete GPU" tile when there is no discrete GPU (T14s AMD), else in a tile of its own.
    if ($null -ne $fan) {
        $fanText = $(if ($fan -eq 0) { 'стоїть' } else { '{0} об/хв' -f [math]::Round($fan) })
        if ([string]$lv.hasD -eq 'False' -or $lv.hasD -eq $false) { $ui.T8L.Text = 'Вентилятор'; $ui.T8V.Text = $fanText; $ui.T10B.Visibility = 'Collapsed' }
        else { $ui.T10B.Visibility = 'Visible'; $ui.T10V.Text = $fanText }
    }
    if ($stage -eq 'stress') {
        $work = Get-Num $lv.work; $ram = Get-Num $lv.ramMB; $err = Get-Num $lv.ramErr
        $ui.T5L.Text = 'Швидкість роботи'
        $ui.T5V.Text = $(if ($null -ne $work) { '{0}%' -f [math]::Round($work) } else { '—' })
        $blk = Get-Num $lv.ramBlk
        $blkText = if ($blk) { ' ' + ([math]::Round($blk / 1024, 1)).ToString('0.#', $Uk) + ' ГБ' } else { '' }
        $ui.T6L.Text = 'RAM: помилок {0}' -f $(if ($err -gt 0) { $err } else { 0 })
        if ($null -ne $ram -and $blk) {
            $n = [int][math]::Floor($ram / $blk)
            $ui.T6V.Text = '{0} {1}' -f $n, $(if ($n % 10 -eq 1 -and $n % 100 -ne 11) { 'прохід' } elseif ($n % 10 -ge 2 -and $n % 10 -le 4 -and ($n % 100 -lt 12 -or $n % 100 -gt 14)) { 'проходи' } else { 'проходів' })
        } else { $ui.T6V.Text = $(if ($null -ne $ram) { ([math]::Round($ram / 1024, 1)).ToString('0.#', $Uk) + ' ГБ' } else { '—' }) }
        $ui.T6V.Foreground = $(if ($err -gt 0) { $C.Red } else { $C.Text })
    } else {
        $ui.T5L.Text = 'Вільна памʼять'
        $ui.T5V.Text = $(if ($free) { ([math]::Round($free / 1024, 1)).ToString('0.#', $Uk) + ' ГБ' } else { '—' })
        $ui.T6L.Text = 'Ноутбук не чіпали'
        $ui.T6V.Text = $(if ($null -ne $idle) { Format-Clock $idle } else { '—' })
        $ui.T6V.Foreground = $C.Text
    }
}

# ------------------------------------------------------------------ result screen
function Add-Finding([string]$Badge, [string]$Fg, [string]$Bg, [string]$Title, [string]$Detail) {
    $row = New-Object Windows.Controls.Grid
    $row.Margin = '0,0,0,12'
    $c0 = New-Object Windows.Controls.ColumnDefinition; $c0.Width = '92'
    $c1 = New-Object Windows.Controls.ColumnDefinition
    $row.ColumnDefinitions.Add($c0); $row.ColumnDefinitions.Add($c1)
    $b = New-Object Windows.Controls.Border
    $b.Background = New-Brush $Bg; $b.CornerRadius = '4'; $b.Padding = '7,2'; $b.HorizontalAlignment = 'Left'; $b.VerticalAlignment = 'Top'; $b.Margin = '0,1,0,0'
    $bt = New-Object Windows.Controls.TextBlock
    $bt.Text = $Badge; $bt.FontSize = 12; $bt.FontWeight = 'SemiBold'; $bt.Foreground = New-Brush $Fg
    $b.Child = $bt
    $tx = New-Object Windows.Controls.StackPanel
    [Windows.Controls.Grid]::SetColumn($tx, 1)
    $t1 = New-Object Windows.Controls.TextBlock
    $t1.Text = $Title; $t1.TextWrapping = 'Wrap'
    [void]$tx.Children.Add($t1)
    if ($Detail) {
        $t2 = New-Object Windows.Controls.TextBlock
        $t2.Text = $Detail; $t2.TextWrapping = 'Wrap'; $t2.FontSize = 12; $t2.Foreground = $C.Muted; $t2.Margin = '0,2,0,0'
        [void]$tx.Children.Add($t2)
    }
    [void]$row.Children.Add($b); [void]$row.Children.Add($tx)
    [void]$ui.FindingsList.Children.Add($row)
}

function Show-Findings {
    $ui.FindingsList.Children.Clear()
    $high = @(); $act = @(); $warn = @(); $info = @()
    foreach ($x in @($Status.security | Where-Object { $_ })) {
        $s = [string]$x
        if ($s -match '^\[(HIGH|ACTIVATOR)\]\s*(.*)$') {
            $parts = $Matches[2] -split ' \| ', 3
            $o = @{ Title = ('{0}: {1}' -f $parts[0], $(if ($parts.Count -gt 1) { $parts[1] } else { '' })).TrimEnd(': '); Detail = $(if ($parts.Count -gt 2) { $parts[2] } else { '' }) }
            if ($o.Detail.Length -gt 260) { $o.Detail = $o.Detail.Substring(0, 260) + '…' }
            if ($Matches[1] -eq 'HIGH') { $high += $o } else { $act += $o }
        }
    }
    foreach ($x in @($Status.findings | Where-Object { $_ })) {
        $s = [string]$x
        if ($s.StartsWith('[!]')) { $warn += $s.Substring(3).Trim() } else { $info += ($s -replace '^\[i\]\s*', '') }
    }
    foreach ($o in $high) { Add-Finding 'Загроза' '#C42B1C' '#FDE7E9' $o.Title $o.Detail }
    $n = 0
    foreach ($t in @($Status.steps | Where-Object { $_ })) { $n++; Add-Finding ('Крок {0}' -f $n) '#0F548C' '#DEECF9' ([string]$t) '' }
    foreach ($o in $act) { Add-Finding 'Активатор' '#8A5300' '#FFF4CE' $o.Title $o.Detail }
    foreach ($t in $warn) { Add-Finding 'Увага' '#9D3D00' '#FEECDC' $t '' }
    foreach ($t in $info) { Add-Finding 'Довідка' '#5F5F5F' '#F0F0F0' $t '' }
    $parts = @()
    if ($high.Count) { $parts += 'загроз: {0}' -f $high.Count }
    if ($act.Count) { $parts += 'слідів активатора: {0}' -f $act.Count }
    $parts += 'варто уваги: {0}' -f $warn.Count
    $parts += 'довідкових: {0}' -f $info.Count
    $ui.DoneCounts.Text = ($parts -join ' · ') + '. Деталі в summary.txt усередині архіву.'
}

function Open-Folder {
    $zip = if ($Status) { [string]$Status.zip } else { '' }
    if ($zip -and (Test-Path -LiteralPath $zip)) { Start-Process explorer.exe ('/select,"{0}"' -f $zip); return }
    $dir = if ($Status -and $Status.run -and (Test-Path -LiteralPath ([string]$Status.run))) { [string]$Status.run } else { $ReportsDir }
    if (Test-Path -LiteralPath $dir) { Start-Process explorer.exe ('"{0}"' -f $dir) }
}

function Set-SendStatus([string]$Text, [bool]$Ok = $true) {
    $ui.SendStatus.Text = $Text
    $ui.SendStatus.Foreground = $(if ($Ok) { $C.Green } else { $C.Red })
    $ui.SendStatus.Visibility = 'Visible'
}

function Get-MailBody {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(('Звіт діагностики ноутбука {0} у вкладенні: {1}' -f $env:COMPUTERNAME, [IO.Path]::GetFileName([string]$Status.zip)))
    $lines.Add('')
    foreach ($x in @($Status.findings)) { if ($x) { $lines.Add([string]$x) } }
    $sec = @($Status.security | Where-Object { $_ })
    if ($sec.Count) { $lines.Add(''); $lines.Add('Активатори, шкідливе ПЗ, майнери:'); foreach ($x in $sec) { $lines.Add([string]$x) } }
    $steps = @($Status.steps | Where-Object { $_ })
    if ($steps.Count) { $lines.Add(''); $lines.Add('Що робити далі:'); for ($i = 0; $i -lt $steps.Count; $i++) { $lines.Add(('{0}. {1}' -f ($i + 1), $steps[$i])) } }
    $lines -join "`r`n"
}

function Send-Report {
    $zip = if ($Status) { [string]$Status.zip } else { '' }
    $to = $ui.MailBox.Text.Trim()
    if (-not $zip -or -not (Test-Path -LiteralPath $zip)) { Set-SendStatus 'Архів звіту не знайдено. Відкрийте папку reports поруч із програмою.' $false; return }
    if ($to -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Set-SendStatus 'Перевірте адресу пошти.' $false; return }
    $mb = (Get-Item -LiteralPath $zip).Length / 1MB
    if ($mb -gt 24) {
        Set-SendStatus ('Архів займає {0:N1} МБ, а Gmail приймає до 25 МБ. Завантажте його на Google Drive і надішліть посилання.' -f $mb) $false
        Open-Folder; return
    }
    $subject = 'Ноутбук {0}: разова перевірка {1}' -f $env:COMPUTERNAME, (Get-Date -Format 'dd.MM HH:mm')
    $body = Get-MailBody

    # 0. Gmail settings from the background-monitor tab: sends straight away, no mail program needed.
    if ((Test-GmailReady) -and -not $script:MonJob) {
        $bf = Join-Path $env:TEMP ('heat-diag-mail-{0}.txt' -f $PID)
        [IO.File]::WriteAllText($bf, $body, (New-Object Text.UTF8Encoding $false))
        $extra = @('-To', ('"{0}"' -f $to), '-Subject', ('"{0}"' -f $subject), '-BodyFile', ('"{0}"' -f $bf), '-Attach', ('"{0}"' -f $zip))
        if (Start-MonJob 'oneshot' $extra) {
            $script:MonJob.Mail = @{ Zip = $zip; To = $to; Subject = $subject; Body = $body }
            $ui.SendBtn.IsEnabled = $false
            Set-SendStatus 'Надсилаю через Gmail…'
            return
        }
    }
    Send-ReportViaClient $zip $to $subject $body
}

function Send-ReportViaClient([string]$zip, [string]$to, [string]$subject, [string]$body) {
    # 1. Classic Outlook: a ready letter with the archive attached; the user presses Send.
    try {
        $ol = New-Object -ComObject Outlook.Application -ErrorAction Stop
        $mail = $ol.CreateItem(0)
        $mail.To = $to
        $mail.Subject = $subject
        $mail.Body = $body
        [void]$mail.Attachments.Add($zip)
        $mail.Display($false)
        Set-SendStatus 'Лист з архівом відкрито в Outlook. Перевірте його й натисніть «Надіслати».'
        return
    } catch { }

    # 2. Any mail program registered for Simple MAPI (Thunderbird, Outlook and others).
    $r = -1
    if ($MapiOk) {
        $hwnd = (New-Object Windows.Interop.WindowInteropHelper $win).Handle
        try { $r = [HeatDiagUi.Mapi]::Send($hwnd, $to, $subject, $body, $zip) } catch { $r = -1 }
    }
    if ($r -eq 0) { Set-SendStatus 'Лист з архівом передано поштовій програмі.'; return }
    if ($r -eq 1) { Set-SendStatus 'Надсилання скасовано.' $false; return }

    # 3. The default mail handler (Gmail in the browser, Mail...) cannot take attachments: open the letter and the folder.
    $short = if ($body.Length -gt 1200) { $body.Substring(0, 1200) + '...' } else { $body }
    $text = "Додайте до листа файл {0} з папки, яка щойно відкрилась.`r`n`r`n{1}" -f [IO.Path]::GetFileName($zip), $short
    $url = 'mailto:{0}?subject={1}&body={2}' -f $to, [uri]::EscapeDataString($subject), [uri]::EscapeDataString($text)
    $opened = $true
    try { Start-Process $url -ErrorAction Stop } catch { $opened = $false }
    Open-Folder
    if ($opened) { Set-SendStatus ('Відкрито новий лист і папку з архівом. Перетягніть {0} у лист і надішліть.' -f [IO.Path]::GetFileName($zip)) }
    else {
        Set-Clipboard -Value $to -ErrorAction SilentlyContinue
        Set-SendStatus ('Поштової програми не знайдено. Адресу {0} скопійовано: надішліть архів із відкритої папки з будь-якої пошти.' -f $to) $false
    }
}

function Complete-Run([bool]$Ok) {
    $timer.Stop()
    $script:Running = $false
    $script:Finished = $true
    [System.Media.SystemSounds]::Asterisk.Play()
    if ($Ok) {
        Set-Pill 'Готово' '#0F7B0F' '#DFF6DD'
        $ui.DoneTitle.Text = 'Перевірку завершено'
        Show-Findings
        $ui.ZipText.Text = 'Архів: ' + [string]$Status.zip
        $ui.SendBtn.IsEnabled = [bool]$Status.zip
    } else {
        Set-Pill 'Перервано' '#C42B1C' '#FDE7E9'
        $ui.DoneTitle.Text = 'Перевірку перервано'
        $ui.DoneCounts.Text = 'Діагностика завершилась несподівано. У папці reports є console.log останнього запуску: надішліть його або архів, якщо він встиг скластися.'
        $ui.ZipText.Text = 'Папка: ' + $ReportsDir
        $ui.SendBtn.IsEnabled = [bool]($Status -and $Status.zip)
    }
    Show-View 'done'
    try { $win.Activate() | Out-Null } catch { }
}

function Read-Status {
    try { if (Test-Path -LiteralPath $StatusPath) { return ([IO.File]::ReadAllText($StatusPath) | ConvertFrom-Json) } } catch { }
    $null
}

$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromSeconds(1)
$timer.Add_Tick({
    $st = Read-Status
    if ($st) { $script:Status = $st; Update-View $st }
    elseif ($script:StartedAt) { $ui.PhaseElapsed.Text = 'Від початку перевірки ' + (Format-Clock ((Get-Date) - $script:StartedAt).TotalSeconds) }
    if ($script:StopArmedAt -and -not $script:StopSent -and ((Get-Date) - $script:StopArmedAt).TotalSeconds -gt 4) {
        $script:StopArmedAt = $null; $ui.StopBtn.Content = 'Зупинити'
    }
    if ($st -and $st.stage -eq 'done') { Complete-Run $true; return }
    if ($script:Proc -and $script:CanWatch) {
        $exited = $false
        try { $exited = $script:Proc.HasExited } catch { $script:CanWatch = $false }
        if ($exited) {
            Start-Sleep -Milliseconds 500
            $st = Read-Status
            if ($st) { $script:Status = $st }
            Complete-Run ([bool]($st -and $st.stage -eq 'done'))
        }
    }
})

# ------------------------------------------------------------------ background monitor tab
# Not under AppData: a window started from a packaged (MSIX) app would write AppData into a private copy
# that Task Scheduler never sees. The user profile folder is the same for everyone.
$MonBase = Join-Path $env:USERPROFILE 'HeatDiagMonitor'
$OldMonBase = Join-Path $env:LOCALAPPDATA 'HeatDiagMonitor'
if (-not (Test-Path -LiteralPath (Join-Path $MonBase 'secret.bin')) -and (Test-Path -LiteralPath (Join-Path $OldMonBase 'secret.bin'))) {
    New-Item -ItemType Directory -Force -Path $MonBase | Out-Null
    foreach ($f in 'config.json', 'secret.bin') { Copy-Item -LiteralPath (Join-Path $OldMonBase $f) -Destination (Join-Path $MonBase $f) -Force -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $OldMonBase -Recurse -Force -ErrorAction SilentlyContinue
}
$MonApp = Join-Path $MonBase 'app'
$MonTask = 'HeatDiag Monitor'
$MonCfgPath = Join-Path $MonBase 'config.json'
$MonSecret = Join-Path $MonBase 'secret.bin'
$MonStatePath = Join-Path $MonBase 'state.json'
$MonLink = Join-Path ([Environment]::GetFolderPath('Startup')) 'HeatDiag Monitor.lnk'
$MonJob = $null
$MonWait = $null
$MonInstalled = $false
$MonOffArmed = $null
$MonTick = 0

$mc = Read-MonitorConfig $MonCfgPath
if (-not (Test-Path -LiteralPath $MonCfgPath)) { $mc.mailTo = $MailTo; $mc.smtpUser = $MailTo }
$ui.MonTo.Text = [string]$mc.mailTo
$ui.MonFrom.Text = [string]$mc.smtpUser
$MonHour = [int]$mc.reportHour
function Set-MonHour([int]$H) { $script:MonHour = ($H + 24) % 24; $ui.MonHourVal.Text = '{0:00}:00' -f $script:MonHour }
Set-MonHour $MonHour
$ui.MonAlerts.IsChecked = $mc.alerts -ne $false
$ui.MonWeekly.IsChecked = $mc.weeklyTest -ne $false
# a switch takes effect at once for a monitor that is set up (it rereads its settings every 5 min)
foreach ($sw in $ui.MonAlerts, $ui.MonWeekly) {
    $sw.Add_Click({
        if (-not (Test-Path -LiteralPath $MonCfgPath)) { return }
        try {
            $c = Read-MonitorConfig $MonCfgPath
            $c.alerts = [bool]$ui.MonAlerts.IsChecked; $c.weeklyTest = [bool]$ui.MonWeekly.IsChecked
            Save-MonitorConfig $MonCfgPath $c
            Set-MonMsg 'Збережено. Монітор підхопить це за кілька хвилин.'
        } catch { Set-MonMsg ('Не вдалося зберегти налаштування: ' + $_.Exception.Message) 'err' }
    })
}
$ui.MonHourMinus.Add_Click({ Set-MonHour ($script:MonHour - 1) })
$ui.MonHourPlus.Add_Click({ Set-MonHour ($script:MonHour + 1) })
foreach ($h in $ui.MonPassLink, $ui.Help2sv, $ui.HelpApp) {
    $h.Cursor = [Windows.Input.Cursors]::Hand
    # Google pages open in the sender's account (?authuser=), not in whichever account Chrome uses by default.
    $h.Add_RequestNavigate({
        param($s, $e)
        $url = $e.Uri.AbsoluteUri
        $acc = $ui.MonFrom.Text.Trim()
        if ($url -match 'myaccount\.google\.com' -and $acc -match '@') { $url += $(if ($url.Contains('?')) { '&' } else { '?' }) + 'authuser=' + [uri]::EscapeDataString($acc) }
        try { Start-Process $url } catch { }
        $e.Handled = $true
    })
}
$ui.HelpToggle.Add_Checked({ $ui.HelpBody.Visibility = 'Visible' })
$ui.HelpToggle.Add_Unchecked({ $ui.HelpBody.Visibility = 'Collapsed' })

function Test-GmailReady { (Test-Path -LiteralPath $MonSecret) -and (Test-Path -LiteralPath $MonCfgPath) }
function Read-MonState {
    try { if (Test-Path -LiteralPath $MonStatePath) { return ([IO.File]::ReadAllText($MonStatePath) | ConvertFrom-Json) } } catch { }
    $null
}
function ConvertFrom-MonTime([string]$S) {
    $t = [datetime]::MinValue
    if ($S -and [datetime]::TryParseExact($S, 'yyyy-MM-dd HH:mm:ss', $Inv, [Globalization.DateTimeStyles]::None, [ref]$t)) { return $t }
    $null
}
function Test-MonAlive($St) {
    if (-not $St -or -not $St.running) { return $false }
    $t = ConvertFrom-MonTime ([string]$St.lastSample)
    if (-not $t -or ((Get-Date) - $t).TotalSeconds -gt [math]::Max(60, 4 * [int]$St.interval)) { return $false }
    [bool](Get-Process -Id ([int]$St.pid) -ErrorAction SilentlyContinue)
}
# Task Scheduler through COM: ~70 ms, while Get-ScheduledTask takes ~2 s on every call.
function Get-MonTask {
    try { $sched = New-Object -ComObject Schedule.Service; $sched.Connect(); return $sched.GetFolder('\').GetTask($MonTask) } catch { $null }
}
function Update-MonInstalled {
    $script:MonInstalled = [bool](Get-MonTask) -or (Test-Path -LiteralPath $MonLink)
}
function Format-When([string]$S) {
    $t = ConvertFrom-MonTime $S
    if (-not $t) { return $S }
    $today = (Get-Date).Date
    $d = if ($t.Date -eq $today) { 'сьогодні' } elseif ($t.Date -eq $today.AddDays(1)) { 'завтра' } elseif ($t.Date -eq $today.AddDays(-1)) { 'вчора' } else { $t.ToString('dd.MM', $Inv) }
    '{0} о {1}' -f $d, $t.ToString('HH:mm', $Inv)
}
function Set-MonMsg([string]$Text, [string]$Kind = 'ok') {
    if (-not $Text) { $ui.MonMsg.Visibility = 'Collapsed'; return }
    $ui.MonMsg.Text = $Text
    $ui.MonMsg.Foreground = $(switch ($Kind) { 'err' { $C.Red } 'info' { $C.Muted } default { $C.Green } })
    $ui.MonMsg.Visibility = 'Visible'
}
function Get-MailHint([string]$Err) {
    $raw = ($Err -replace '^ERR\s*', '').Trim()
    $srv = if ($raw.Length -gt 220) { $raw.Substring(0, 220) + '…' } else { $raw }
    if ($Err -match '5\.7\.9|Application-specific password required|InvalidSecondFactor') {
        return 'Gmail просить саме пароль застосунку (16 літер зі сторінки паролів застосунків), а не звичайний пароль від пошти. Відповідь Gmail: ' + $srv
    }
    if ($Err -match 'login: |5\.7\.8|Username and Password|BadCredentials') {
        return 'Gmail не прийняв пароль. Перевірте, що пароль застосунку створено саме в скриньці «' + $ui.MonFrom.Text.Trim() + '», і введіть його ще раз (або створіть новий). Відповідь Gmail: ' + $srv
    }
    if ($Err -match 'no connection|could not be resolved|No such host|TLS: |greeting: |EHLO: ') {
        return 'Немає звʼязку з поштою Gmail ні через порт 587, ні через 465. Перевірте інтернет; у деяких офісних мережах пошту заблоковано, тоді звіти чекатимуть у черзі й підуть з іншої мережі. (' + $srv + ')'
    }
    if ($Err -match 'no Gmail app password') { return 'Не введено пароль застосунку Gmail.' }
    if ($Err -match 'timed out') { return 'Gmail не відповів вчасно. Спробуйте ще раз. (' + $srv + ')' }
    'Не вдалося надіслати. Відповідь сервера: ' + $srv
}
function Update-MonView {
    $st = Read-MonState
    $alive = Test-MonAlive $st
    if ($script:MonInstalled -and $alive) {
        $ui.MonDot.Fill = $C.Green
        $ui.MonTitle.Text = 'Моніторинг працює'
        $ui.MonInfo.Text = 'Збирає дані з {0} · сам монітор займає {1}% процесора і {2} МБ памʼяті · наступний звіт {3}' -f (Format-When $st.started),
            ([double]$st.meCpuPct).ToString('0.0#', $Uk), $st.meMemMB, (Format-When $st.nextReport)
        if ($st.appVersion -and [string]$st.appVersion -ne '0.0') { $ui.MonInfo.Text += ' · версія ' + $st.appVersion + ', оновлюється сама' }
    } elseif ($script:MonInstalled) {
        $ui.MonDot.Fill = New-Brush '#C47F00'
        $ui.MonTitle.Text = 'Моніторинг увімкнено, але зараз не працює'
        $ui.MonInfo.Text = 'Він запускається сам після входу в Windows. Натисніть «Запустити», щоб не чекати.'
    } else {
        $ui.MonDot.Fill = $C.Line
        $ui.MonTitle.Text = 'Моніторинг вимкнено'
        $ui.MonInfo.Text = 'Увімкніть, і ноутбук сам збиратиме дані про нагрів і зависання та щодня надсилатиме звіт на пошту.'
    }
    $l2 = ''
    if ($st -and $script:MonInstalled) {
        $ui.MonInfo2.Foreground = $C.Muted
        if ($st.lastSendOk -eq $false -and $st.lastSendError) { $l2 = 'Останній звіт не надіслано. ' + (Get-MailHint ([string]$st.lastSendError)); $ui.MonInfo2.Foreground = $C.Red }
        elseif ($st.lastSendAt) { $l2 = 'Останній звіт надіслано {0}.' -f (Format-When $st.lastSendAt) }
        else { $l2 = 'Звітів ще не було.' }
        if ([int]$st.outbox -gt 0) { $l2 += ' Чекають відправки: {0}.' -f $st.outbox }
    }
    $ui.MonInfo2.Text = $l2
    $ui.MonInfo2.Visibility = $(if ($l2) { 'Visible' } else { 'Collapsed' })
    $ui.MonPassSaved.Visibility = $(if ((Test-Path -LiteralPath $MonSecret) -and -not $ui.MonPass.Password) { 'Visible' } else { 'Collapsed' })
    $ui.MonOn.Content = $(if (-not $script:MonInstalled) { 'Увімкнути моніторинг' } elseif (-not $alive) { 'Запустити' } else { 'Зберегти зміни' })
    $ui.MonNow.Visibility = $(if ($script:MonInstalled) { 'Visible' } else { 'Collapsed' })
    $ui.MonOff.Visibility = $ui.MonNow.Visibility
    $ui.MonOpen.Visibility = $(if (Test-Path -LiteralPath $MonBase) { 'Visible' } else { 'Collapsed' })
    $busy = [bool]($script:MonJob -or $script:MonWait)
    foreach ($b in $ui.MonOn, $ui.MonNow, $ui.MonOff) { $b.IsEnabled = -not $busy }
}

# ------------------------------------------------------------------ preparation checklist
# Sensors: LibreHardwareMonitor + PawnIO driver, logged by an elevated task (sensors-setup.ps1 installs it).
$HwSetupScript = Join-Path $PSScriptRoot 'sensors-setup.ps1'
$HwResult = Join-Path $MonBase 'sensors-result.txt'
$HwInstallDir = Join-Path $env:ProgramFiles 'HeatDiag'
$HwTask = 'HeatDiag Sensors'
$HwStatePath = Join-Path $MonBase 'sensors-state.json'
$HwOffer = $true
$MonAsync = @{}
$NetCheck = $null
$HwStep = $null
$HwRemoveArmed = $null
$ChkLook = @{
    ok   = @{ Glyph = '✓'; Fg = New-Brush '#0F7B0F'; Bg = New-Brush '#DFF6DD' }
    warn = @{ Glyph = '!'; Fg = New-Brush '#9D5D00'; Bg = New-Brush '#FFF4CE' }
    err  = @{ Glyph = '✕'; Fg = New-Brush '#C42B1C'; Bg = New-Brush '#FDE7E9' }
    wait = @{ Glyph = '…'; Fg = New-Brush '#5F5F5F'; Bg = New-Brush '#EDEDED' }
    off  = @{ Glyph = '–'; Fg = New-Brush '#5F5F5F'; Bg = New-Brush '#EDEDED' }
}
function Set-Chk([string]$Key, [string]$Kind, [string]$Text, [string]$Button = '') {
    $l = $ChkLook[$Kind]
    $ui["Chk${Key}Glyph"].Text = $l.Glyph
    $ui["Chk${Key}Glyph"].Foreground = $l.Fg
    $ui["Chk${Key}Icon"].Background = $l.Bg
    $ui["Chk${Key}Text"].Text = $Text
    $b = $ui["Chk${Key}Btn"]
    if ($b) {
        if ($Button) { $b.Content = $Button; $b.Visibility = 'Visible' } else { $b.Visibility = 'Collapsed' }
    }
}

# Background work (port probes) in a separate runspace; the 1 s monitor timer collects the result.
function Start-MonAsync([string]$Name, [string]$Script, [hashtable]$Params, [scriptblock]$OnDone) {
    $ps = [powershell]::Create()
    [void]$ps.AddScript($Script)
    foreach ($k in $Params.Keys) { [void]$ps.AddParameter($k, $Params[$k]) }
    $script:MonAsync[$Name] = @{ PS = $ps; Handle = $ps.BeginInvoke(); OnDone = $OnDone }
    $monTimer.Start()
}
function Update-MonAsync {
    foreach ($n in @($script:MonAsync.Keys)) {
        $j = $script:MonAsync[$n]
        if (-not $j.Handle.IsCompleted) { continue }
        [void]$script:MonAsync.Remove($n)
        $out = $null; $err = ''
        try { $out = $j.PS.EndInvoke($j.Handle) } catch { $err = $(if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }) }
        if (-not $err -and $j.PS.Streams.Error.Count) { $err = [string]$j.PS.Streams.Error[0] }
        $j.PS.Dispose()
        $res = if ($out -and $out.Count) { $out[$out.Count - 1] } else { $null }
        try { & $j.OnDone $res $err } catch { }
    }
}

function Update-ChkApp {
    $need = 'monitor.ps1', 'mailer.ps1', 'HeatDiag.cs', 'update.ps1', 'tools\smartctl.exe', 'lhm.ps1', 'sensors.ps1', 'sensors-setup.ps1', 'tools\lhm\LibreHardwareMonitorLib.dll', 'tools\pawnio\PawnIO_setup.exe'
    $miss = @($need | Where-Object { -not (Test-Path -LiteralPath (Join-Path $PSScriptRoot $_)) })
    $free = 0
    try { $free = [math]::Floor((New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($env:USERPROFILE))).AvailableFreeSpace / 1GB) } catch { }
    if ($miss.Count) { Set-Chk 'App' 'err' ('Бракує файлів: {0}. Скопіюйте папку програми повністю.' -f ($miss -join ', ')); return }
    if ($PSScriptRoot -like (Join-Path $env:TEMP '*')) {
        Set-Chk 'App' 'warn' 'Програму запущено прямо з архіву. Розпакуйте його (наприклад, на робочий стіл) і запустіть run.cmd з розпакованої папки.'
        return
    }
    if ($free -lt 1) { Set-Chk 'App' 'warn' ('На диску з профілем лишилось менше 1 ГБ. Монітору треба близько 100 МБ на місяць даних.'); return }
    $sac = $null
    try { $sac = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -ErrorAction Stop).VerifiedAndReputablePolicyState } catch { }
    if ("$sac" -eq '1') { Set-Chk 'App' 'warn' 'Усі файли на місці, але увімкнено Smart App Control: Windows блокує непідписані програми. Бібліотека датчиків і smartctl не підписані, тож температури процесора й SMART-деталей може не бути. Решта працює.'; return }
    Set-Chk 'App' 'ok' ('Усі файли на місці. Під час увімкнення програма скопіює себе в {0}, тож цю папку потім можна видалити.' -f $MonBase)
}

function Start-ChkNet {
    if (-not (Get-Command Test-SendPaths -ErrorAction SilentlyContinue)) { Set-Chk 'Net' 'off' 'Перевірка недоступна в цій версії програми.'; return }
    if ($script:MonAsync.ContainsKey('net')) { return }
    Set-Chk 'Net' 'wait' 'Перевіряю, чи пропускає мережа пошту Gmail (порти 587 і 465)…'
    $cfg = Read-MonitorConfig $MonCfgPath
    $script:NetCheck = 'pending'
    Start-MonAsync 'net' 'param($Lib, $Cfg) . $Lib; Test-SendPaths -Config $Cfg' @{ Lib = (Join-Path $PSScriptRoot 'mailer.ps1'); Cfg = $cfg } {
        param($r, $err)
        $script:NetCheck = $r
        if (-not $r) { Set-Chk 'Net' 'warn' ('Не вдалося перевірити: ' + $err) 'Перевірити ще раз'; return }
        if ($r.Smtp587 -and $r.Smtp465) { Set-Chk 'Net' 'ok' 'Пошта Gmail доступна: відкриті обидва порти, 587 і 465.' 'Перевірити ще раз' }
        elseif ($r.Smtp587 -or $r.Smtp465) {
            Set-Chk 'Net' 'ok' ('Порт {0} закритий, але {1} відкритий: звіти підуть через нього самі.' -f $(if ($r.Smtp587) { '465', '587' } else { '587', '465' })) 'Перевірити ще раз'
        } elseif ($r.Https) {
            $fw = ''
            try { if (@(Get-NetFirewallProfile -ErrorAction Stop | Where-Object { $_.Enabled -and [string]$_.DefaultOutboundAction -eq 'Block' }).Count) { $fw = ' Брандмауер Windows тут блокує вихідні зʼєднання за замовчуванням: це налаштування адміністратора.' } } catch { }
            Set-Chk 'Net' 'err' ('Інтернет є, але пошту Gmail (порти 587 і 465) у цій мережі заблоковано: роутером, провайдером або антивірусом із захистом пошти.' + $fw + ' Звіти чекатимуть у черзі й підуть, коли ноутбук опиниться в іншій мережі, наприклад через телефон.') 'Перевірити ще раз'
        } else {
            Set-Chk 'Net' 'warn' 'Немає інтернету. Підключіться до мережі й перевірте ще раз. Без інтернету монітор однаково збирає дані, а звіти надішле пізніше.' 'Перевірити ще раз'
        }
    }
}

function Get-HwState {
    $s = [pscustomobject]@{ Installed = (Test-Path -LiteralPath (Join-Path $HwInstallDir 'sensors.ps1')); TaskRegistered = $false; Logging = $false
        CpuC = $null; FanRpm = $null; Fan2Rpm = $null; FanSilent = $false; ThinkPad = $false; Error = ''; PawnIo = (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PawnIO') }
    try { $sched = New-Object -ComObject Schedule.Service; $sched.Connect(); [void]$sched.GetFolder('\').GetTask($HwTask); $s.TaskRegistered = $true } catch { }
    try {
        if (Test-Path -LiteralPath $HwStatePath) {
            $st = [IO.File]::ReadAllText($HwStatePath) | ConvertFrom-Json
            $t = ConvertFrom-MonTime ([string]$st.lastSample)
            $s.Logging = [bool]($t -and ((Get-Date) - $t).TotalSeconds -lt 60)
            $s.CpuC = $st.cpuC; $s.FanRpm = $st.fanRpm; $s.ThinkPad = [bool]$st.thinkPad; $s.Fan2Rpm = $st.fan2Rpm; $s.FanSilent = [bool]$st.fanSilent; $s.Error = [string]$st.error
        }
    } catch { }
    $s
}
function Update-ChkHw {
    if ($script:HwStep -or -not $HwOffer) { return }
    $script:HwRemoveArmed = $null
    if (-not (Test-Path -LiteralPath $HwSetupScript)) { Set-Chk 'Hw' 'off' 'Файлу sensors-setup.ps1 немає в папці програми.'; return }
    $s = Get-HwState
    if (-not $s.Installed) {
        Set-Chk 'Hw' 'off' 'Не встановлено. Без цього звіт бачить лише температуру ACPI, а вона на багатьох ноутбуках несправжня, і не бачить вентилятор. Встановлення поставить безкоштовні LibreHardwareMonitor і драйвер PawnIO (відкритий код) і один раз попросить дозвіл адміністратора.' 'Встановити'
    } elseif ($s.Logging -and $null -ne $s.CpuC) {
        $now = 'процесор зараз {0} °C' -f [math]::Round([double]$s.CpuC)
        if ($null -ne $s.FanRpm) { $now += $(if ([int]$s.FanRpm -eq 0 -and [int]$s.Fan2Rpm -eq 0) { ', вентилятор стоїть (на холодному ноутбуці це нормально)' } elseif ([int]$s.Fan2Rpm -gt 0) { ', вентилятори {0} і {1} об/хв' -f $s.FanRpm, $s.Fan2Rpm } else { ', вентилятор {0} об/хв' -f $s.FanRpm }) }
        elseif ($s.FanSilent) { $now += '; лічильник вентилятора поки показує 0' }
        elseif (-not $s.ThinkPad) { $now += '; обертів вентилятора цей ноутбук не віддає' }
        Set-Chk 'Hw' 'ok' ('Працює: {0}. Записує кожні 10 секунд і запускається сам після входу в Windows.' -f $now) 'Прибрати'
    } elseif ($s.Logging) {
        Set-Chk 'Hw' 'warn' ('Працює, але температури процесора немає: ' + $(if ($s.Error) { $s.Error } else { 'датчик не відповів' }) + '.') 'Налаштувати знову'
    } elseif ($s.TaskRegistered) {
        Set-Chk 'Hw' 'warn' 'Встановлено, але зараз не працює. Він запускається сам після входу в Windows.' 'Налаштувати знову'
    } else {
        Set-Chk 'Hw' 'warn' 'Файли є, але автозапуск не налаштовано.' 'Налаштувати знову'
    }
}

# One UAC prompt: sensors-setup.ps1 installs (or removes) and reports to a result file that the timer polls.
function Start-HwSetup([switch]$Remove) {
    Remove-Item -LiteralPath $HwResult -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Force -Path $MonBase | Out-Null
    $argLine = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -UserBase "{1}" -ResultFile "{2}" -User "{3}\{4}"' -f $HwSetupScript, $MonBase, $HwResult, $env:USERDOMAIN, $env:USERNAME
    if ($Remove) { $argLine += ' -Remove' }
    Set-Chk 'Hw' 'wait' 'Підтвердіть запит Windows (UAC) від PowerShell: щоб читати датчики, потрібні права адміністратора.'
    Wait-UiMs 50
    try { $p = Start-Process -FilePath 'powershell.exe' -ArgumentList $argLine -Verb RunAs -WindowStyle Hidden -PassThru -ErrorAction Stop }
    catch {
        $script:HwStep = $null
        Update-ChkHw
        Set-MonMsg 'Дозвіл адміністратора не надано, датчики не змінено.' 'err'
        return $false
    }
    $script:HwStep = @{ Proc = $p; Started = Get-Date; Remove = [bool]$Remove }
    Set-Chk 'Hw' 'wait' $(if ($Remove) { 'Прибираю датчики…' } else { 'Встановлюю драйвер і запускаю запис датчиків, до хвилини…' })
    $monTimer.Start()
    $true
}
function Update-HwStep {
    $h = $script:HwStep
    if (-not $h) { return }
    $done = $false
    try { $done = $h.Proc.HasExited } catch { $done = $true }
    if (-not $done -and ((Get-Date) - $h.Started).TotalSeconds -lt 240) { return }
    $r = ''
    try { if (Test-Path -LiteralPath $HwResult) { $r = [IO.File]::ReadAllText($HwResult).Trim() } } catch { }
    $script:HwStep = $null
    if ($r -like 'OK*') {
        if ($h.Remove) { Set-MonMsg $(if ($r -match 'PawnIO uninstalled') { 'Датчики прибрано, драйвер PawnIO видалено.' } else { 'Датчики прибрано.' }) }
        else {
            $s = Get-HwState
            Set-MonMsg $(if ($null -ne $s.CpuC) { 'Датчики працюють: у щоденному звіті зʼявиться розділ «Датчики» зі справжньою температурою процесора.' } else { 'Встановлено, але температура процесора поки не читається: ' + $s.Error })
        }
    } else {
        if (-not $r) { $r = 'ERR немає відповіді від установника' }
        Set-MonMsg ('Датчики: ' + ($r -replace '^ERR\s*', '')) 'err'
    }
    Update-ChkHw
}
function Invoke-HwButton {
    if ($script:HwStep) { return }
    $s = Get-HwState
    if ($s.Installed -and $s.Logging) {
        if (-not $script:HwRemoveArmed) { $script:HwRemoveArmed = Get-Date; $ui.ChkHwBtn.Content = 'Точно прибрати?'; return }
        $script:HwRemoveArmed = $null
        [void](Start-HwSetup -Remove)
        return
    }
    [void](Start-HwSetup)
}
$ui.ChkHwBtn.Add_Click({ if ($HwOffer) { Invoke-HwButton; Update-MonView } })
$ui.ChkNetBtn.Add_Click({ Start-ChkNet })
function Update-MonChecks {
    Update-ChkApp
    Update-ChkHw
    if (-not $script:NetCheck) { Start-ChkNet }
}
# Runs monitor.ps1 -TestMail in a hidden child process: the window stays responsive while Gmail answers.
function Start-MonJob([string]$Kind, [string[]]$Extra = @()) {
    $res = Join-Path $MonBase 'mail-result.txt'
    Remove-Item -LiteralPath $res -Force -ErrorAction SilentlyContinue
    $line = '--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File "{0}" -BaseDir "{1}" -TestMail {2}' -f (Join-Path $PSScriptRoot 'monitor.ps1'), $MonBase, ($Extra -join ' ')
    try { $p = Start-Process -FilePath (Join-Path $env:WINDIR 'System32\conhost.exe') -ArgumentList $line -PassThru -ErrorAction Stop }
    catch { Set-MonMsg ('Не вдалося запустити відправку: ' + $_.Exception.Message) 'err'; return $false }
    $script:MonJob = @{ Proc = $p; Kind = $Kind; Result = $res; Started = Get-Date; Mail = $null }
    if ($Kind -eq 'test') { Set-MonMsg 'Надсилаю тестовий лист…' 'info' }
    Update-MonView
    $monTimer.Start()
    $true
}

function Complete-MonJob {
    $j = $script:MonJob
    $script:MonJob = $null
    if (-not $j.Proc.HasExited) { try { $j.Proc.Kill() } catch { } }
    $r = ''
    try { if (Test-Path -LiteralPath $j.Result) { $r = [IO.File]::ReadAllText($j.Result).Trim() } } catch { }
    if (-not $r) { $r = 'ERR timed out' }
    $ok = $r -eq 'OK'
    if ($j.Kind -eq 'test') {
        if (-not $ok) { Set-MonMsg (Get-MailHint $r) 'err' }
        elseif (-not $script:MonInstalled -or -not (Test-MonAlive (Read-MonState))) {
            if (Install-Monitor) {
                if (Wait-MonAlive) { Set-MonMsg ('Готово. Тестовий лист надіслано на {0}: перевірте пошту (і папки «Спам», «Надіслані»). Щоденний звіт надходитиме о {1:00}:00.' -f $ui.MonTo.Text.Trim(), $script:MonHour) }
                else { Set-MonMsg ('Тестовий лист надіслано, але ' + (Get-MonFailText)) 'err' }
            }
        } else { Set-MonMsg ('Збережено. Тестовий лист надіслано на {0}.' -f $ui.MonTo.Text.Trim()) }
    } elseif ($j.Kind -eq 'oneshot') {
        $ui.SendBtn.IsEnabled = $true
        if ($ok) { Set-SendStatus ('Звіт надіслано на {0} через Gmail.' -f $j.Mail.To) }
        else {
            Send-ReportViaClient $j.Mail.Zip $j.Mail.To $j.Mail.Subject $j.Mail.Body
            $ui.SendStatus.Text = 'Gmail: ' + (Get-MailHint $r) + "`n" + $ui.SendStatus.Text
        }
    }
    Update-MonView
}

function Wait-UiMs([int]$Ms) {
    $end = (Get-Date).AddMilliseconds($Ms)
    while ((Get-Date) -lt $end) {
        $win.Dispatcher.Invoke([Action] { }, [Windows.Threading.DispatcherPriority]::Background)
        Start-Sleep -Milliseconds 100
    }
}

function Stop-MonitorProcess {
    New-Item -ItemType File -Path (Join-Path $MonBase 'stop.flag') -Force | Out-Null
    for ($i = 0; $i -lt 40; $i++) {
        Wait-UiMs 500
        if (-not (Test-MonAlive (Read-MonState))) { break }
    }
}

# Waits up to 20 s for the first sample (the monitor compiles its helper first).
function Wait-MonAlive {
    for ($i = 0; $i -lt 40; $i++) { if (Test-MonAlive (Read-MonState)) { return $true }; Wait-UiMs 500 }
    $false
}
function Get-MonFailText {
    $log = Join-Path $MonBase 'monitor.log'
    $tail = if (Test-Path -LiteralPath $log) { (Get-Content -LiteralPath $log -Tail 2 -Encoding UTF8) -join ' ' } else { 'журналу monitor.log немає: монітор навіть не стартував' }
    'Монітор не запустився. ' + $tail
}
function Start-Monitor {
    Remove-Item -LiteralPath (Join-Path $MonBase 'stop.flag') -Force -ErrorAction SilentlyContinue
    $task = Get-MonTask
    if ($task) {
        try { [void]$task.Run($null); return } catch { }
    }
    Start-Process -FilePath (Join-Path $env:WINDIR 'System32\conhost.exe') -ArgumentList (Get-MonArgLine) | Out-Null
}

function Get-MonArgLine {
    '--headless "{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" -BaseDir "{2}"' -f (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'), (Join-Path $MonApp 'monitor.ps1'), $MonBase
}

# Copies the monitor to %USERPROFILE%\HeatDiagMonitor\app (this folder can then be deleted) and starts it at every logon.
function Install-Monitor {
    try {
        if (Test-MonAlive (Read-MonState)) { Stop-MonitorProcess }
        foreach ($d in $MonApp, (Join-Path $MonApp 'tools'), (Join-Path $MonApp 'third_party')) { New-Item -ItemType Directory -Force -Path $d | Out-Null }
        foreach ($f in 'monitor.ps1', 'mailer.ps1', 'HeatDiag.cs', 'update.ps1', 'version.txt', 'tools\smartctl.exe', 'third_party\smartmontools-COPYING.txt') {
            $src = Join-Path $PSScriptRoot $f
            if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination (Join-Path $MonApp $f) -Force -ErrorAction Stop }
            elseif ($f -eq 'version.txt') { Remove-Item -LiteralPath (Join-Path $MonApp $f) -Force -ErrorAction SilentlyContinue }   # not from a release: 0.0
        }
        $lib = Join-Path $PSScriptRoot 'lib'
        if (Test-Path -LiteralPath $lib) { Copy-Item -LiteralPath $lib -Destination $MonApp -Recurse -Force -ErrorAction Stop }
    } catch { Set-MonMsg ('Не вдалося скопіювати програму: ' + $_.Exception.Message) 'err'; return $false }
    Set-MonMsg 'Налаштовую автозапуск…' 'info'
    Wait-UiMs 50
    $conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
    $user = '{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME
    try {
        $action = New-ScheduledTaskAction -Execute $conhost -Argument (Get-MonArgLine)
        $trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew `
            -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 5 -RestartInterval (New-TimeSpan -Minutes 1)
        $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
        Register-ScheduledTask -TaskName $MonTask -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force -ErrorAction Stop `
            -Description 'laptop-heat-diag: background heat / freeze monitor, samples every 10 s and e-mails a daily report.' | Out-Null
        Remove-Item -LiteralPath $MonLink -Force -ErrorAction SilentlyContinue
    } catch {
        # Without Task Scheduler rights: a hidden-start shortcut in the Startup folder does the same at logon.
        try {
            $sh = New-Object -ComObject WScript.Shell
            $lnk = $sh.CreateShortcut($MonLink)
            $lnk.TargetPath = $conhost
            $lnk.Arguments = Get-MonArgLine
            $lnk.WindowStyle = 7
            $lnk.Description = 'HeatDiag Monitor'
            $lnk.Save()
        } catch { Set-MonMsg ('Не вдалося налаштувати автозапуск: ' + $_.Exception.Message) 'err'; return $false }
    }
    $script:MonInstalled = $true
    Start-Monitor
    $true
}

$ui.MonOn.Add_Click({
    $to = $ui.MonTo.Text.Trim()
    $from = $ui.MonFrom.Text.Trim()
    if (-not $from) { $from = $to; $ui.MonFrom.Text = $from }
    $pass = $ui.MonPass.Password -replace '\s', ''
    $rx = '^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$'
    $bad = @($to -split '[,;\s]+' | Where-Object { $_ -and $_ -notmatch $rx })
    if (-not $to -or $bad.Count) { Set-MonMsg 'Перевірте адресу, куди надсилати звіти.' 'err'; return }
    if ($from -notmatch $rx) { Set-MonMsg 'Перевірте адресу скриньки Gmail.' 'err'; return }
    $hasSecret = Test-Path -LiteralPath $MonSecret
    if (-not $pass -and -not $hasSecret) {
        Set-MonMsg 'Введіть пароль застосунку Gmail. Як його отримати, описано в інструкції нижче.' 'err'
        $ui.HelpToggle.IsChecked = $true
        return
    }
    if ($pass -and $pass.Length -ne 16) { Set-MonMsg ('Пароль застосунку Gmail має 16 літер, а введено {0}. Перевірте його.' -f $pass.Length) 'err'; return }
    try {
        New-Item -ItemType Directory -Force -Path $MonBase | Out-Null
        $cfg = Read-MonitorConfig $MonCfgPath
        $fromChanged = [string]$cfg.smtpUser -ne $from
        $cfg.mailTo = $to; $cfg.smtpUser = $from; $cfg.reportHour = $script:MonHour
        $cfg.alerts = [bool]$ui.MonAlerts.IsChecked; $cfg.weeklyTest = [bool]$ui.MonWeekly.IsChecked
        # this folder is updated together with the monitor (not when run straight from a zip in %TEMP%)
        if ($PSScriptRoot -notlike (Join-Path $env:TEMP '*')) { $cfg.programDir = $PSScriptRoot }
        Save-MonitorConfig $MonCfgPath $cfg
        if ($pass) { Save-MailSecret $MonSecret $pass; $ui.MonPass.Clear() }
    } catch { Set-MonMsg ('Не вдалося зберегти налаштування: ' + $_.Exception.Message) 'err'; return }
    if ($pass -or $fromChanged -or -not $script:MonInstalled) { [void](Start-MonJob 'test'); return }
    if (-not (Test-MonAlive (Read-MonState))) {
        Set-MonMsg 'Запускаю монітор…' 'info'
        # reinstall: refreshes the program files and the autostart entry, then starts it
        if (Install-Monitor) {
            if (Wait-MonAlive) { Set-MonMsg 'Моніторинг запущено.' } else { Set-MonMsg (Get-MonFailText) 'err' }
        }
    } else { Set-MonMsg 'Збережено. Монітор підхопить зміни за кілька хвилин.' }
    Update-MonView
})

$ui.MonNow.Add_Click({
    $st = Read-MonState
    if (-not (Test-MonAlive $st)) { Set-MonMsg 'Монітор зараз не працює: спершу натисніть «Запустити».' 'err'; return }
    New-Item -ItemType File -Path (Join-Path $MonBase 'report-now.flag') -Force | Out-Null
    $script:MonWait = @{ Since = Get-Date; Prev = [string]$st.lastReport }
    Set-MonMsg 'Монітор складає й надсилає звіт, це до хвилини…' 'info'
    Update-MonView
    $monTimer.Start()
})

$ui.MonOpen.Add_Click({ if (Test-Path -LiteralPath $MonBase) { Start-Process explorer.exe ('"{0}"' -f $MonBase) } })

$ui.MonOff.Add_Click({
    if (-not $script:MonOffArmed) { $script:MonOffArmed = Get-Date; $ui.MonOff.Content = 'Точно вимкнути?'; return }
    $script:MonOffArmed = $null
    $ui.MonOff.Content = 'Вимкнути'
    try { $sched = New-Object -ComObject Schedule.Service; $sched.Connect(); $sched.GetFolder('\').DeleteTask($MonTask, 0) } catch { }
    Remove-Item -LiteralPath $MonLink -Force -ErrorAction SilentlyContinue
    Set-MonMsg 'Зупиняю монітор…' 'info'
    if (Test-MonAlive (Read-MonState)) { Stop-MonitorProcess }
    Remove-Item -LiteralPath $MonSecret -Force -ErrorAction SilentlyContinue
    $script:MonInstalled = $false
    Set-MonMsg ('Моніторинг вимкнено, пароль Gmail видалено з цього ноутбука. Зібрані дані й звіти лишились у {0}.' -f $MonBase)
    if ((Get-HwState).Installed) { [void](Start-HwSetup -Remove) }
    Update-MonView
})

$monTimer = New-Object Windows.Threading.DispatcherTimer
$monTimer.Interval = [TimeSpan]::FromSeconds(1)
$monTimer.Add_Tick({
    $script:MonTick++
    if ($script:MonOffArmed -and ((Get-Date) - $script:MonOffArmed).TotalSeconds -gt 4) { $script:MonOffArmed = $null; $ui.MonOff.Content = 'Вимкнути' }
    if ($script:HwRemoveArmed -and ((Get-Date) - $script:HwRemoveArmed).TotalSeconds -gt 4) { $script:HwRemoveArmed = $null; $ui.ChkHwBtn.Content = 'Прибрати' }
    if ($script:MonAsync.Count) { Update-MonAsync }
    if ($script:HwStep) { Update-HwStep }
    if ($script:MonJob) {
        if ($script:MonJob.Proc.HasExited -or ((Get-Date) - $script:MonJob.Started).TotalSeconds -gt 180) { Complete-MonJob }
    }
    if ($script:MonWait) {
        $st = Read-MonState
        $w = $script:MonWait
        if ($st -and [string]$st.lastReport -ne $w.Prev) {
            $script:MonWait = $null
            $sent = ConvertFrom-MonTime ([string]$st.lastSendAt)
            if ($sent -and $sent -ge $w.Since.AddSeconds(-2)) { Set-MonMsg ('Звіт надіслано на {0}.' -f $ui.MonTo.Text.Trim()) }
            elseif ($st.lastSendOk -eq $false) { Set-MonMsg ('Звіт складено, але не надіслано. ' + (Get-MailHint ([string]$st.lastSendError))) 'err' }
            else { Set-MonMsg 'Звіт складено; за цей короткий час даних було мало.' 'info' }
            Update-MonView
        } elseif (((Get-Date) - $w.Since).TotalSeconds -gt 180) {
            $script:MonWait = $null
            Set-MonMsg 'Монітор не відповів за 3 хвилини. Спробуйте ще раз пізніше.' 'err'
            Update-MonView
        }
    }
    if ($ui.TabMon.IsChecked -and $script:MonTick % 5 -eq 0) { Update-MonView }
    if (-not $ui.TabMon.IsChecked -and -not $script:MonJob -and -not $script:MonWait -and -not $script:MonAsync.Count -and -not $script:HwStep) { $monTimer.Stop() }
})
$ui.TabCheck.Add_Checked({ Update-Tabs })
$ui.TabMon.Add_Checked({ Update-Tabs })
$ui.MonPass.Add_PasswordChanged({ $ui.MonPassSaved.Visibility = $(if ((Test-Path -LiteralPath $MonSecret) -and -not $ui.MonPass.Password) { 'Visible' } else { 'Collapsed' }) })

function Start-Run([bool]$Elevate) {
    if (-not (Test-Path -LiteralPath $Engine)) { $ui.NoAdminText.Text = "Не знайдено $Engine"; $ui.NoAdminBox.Visibility = 'Visible'; $ui.NoAdminBtn.Visibility = 'Collapsed'; return }
    $argv = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $Engine), '-NoElevate', '-NoPause',
        '-StatusFile', ('"{0}"' -f $StatusPath), '-Minutes', [string]$Vals.Obs, '-UiPid', [string]$PID)
    if ($ui.StressSw.IsChecked) { $argv += @('-StressMinutes', [string]$Vals.Stress, '-CoolMinutes', [string]$Vals.Cool) } else { $argv += '-NoStress' }
    if (-not $ui.ScanSw.IsChecked) { $argv += '-NoScan' }
    if (-not $ui.EnergySw.IsChecked) { $argv += '-SkipEnergy' }
    foreach ($f in ($StatusPath + '.skip'), ($StatusPath + '.stop')) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
    $ui.StartBtn.IsEnabled = $false
    # No console window: the progress is in this window, and "Зупинити" works through the status file.
    # conhost --headless also keeps Windows Terminal (when it is the default terminal) from opening a tab.
    $line = '--headless "{0}" {1}' -f (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'), ($argv -join ' ')
    $conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
    try {
        if ($Elevate) { $script:Proc = Start-Process -FilePath $conhost -ArgumentList $line -Verb RunAs -PassThru -ErrorAction Stop }
        else { $script:Proc = Start-Process -FilePath $conhost -ArgumentList $line -PassThru -ErrorAction Stop }
    } catch {
        $ui.StartBtn.IsEnabled = $true
        if ($Elevate) { $ui.NoAdminBox.Visibility = 'Visible' }
        else { $ui.NoAdminText.Text = 'Не вдалося запустити: ' + $_.Exception.Message; $ui.NoAdminBox.Visibility = 'Visible' }
        return
    }
    $script:Running = $true
    $script:StartedAt = Get-Date
    $script:TempSeen = ''; $script:RunDriver = Test-SensorDriver; $script:RunElevated = $Elevate
    Build-Stages
    Set-Pill 'Триває перевірка' '#0067C0' '#E5F1FB'
    Update-View ([pscustomobject]@{ stage = 'snapshot'; phaseSec = 0; phaseTotal = 0; step = 'Запуск…'; live = $null })
    Show-View 'run'
    $timer.Start()
}

$ui.StartBtn.Add_Click({ Start-Run $true })
$ui.NoAdminBtn.Add_Click({ $ui.NoAdminBox.Visibility = 'Collapsed'; Start-Run $false })
# To the sensors row of the checklist: what gets installed is explained there, next to its button.
$ui.NoSensorBtn.Add_Click({
    $ui.TabMon.IsChecked = $true
    [void]$win.Dispatcher.BeginInvoke([Action] { $ui.ChkHwText.BringIntoView() }, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
})
$ui.SkipBtn.Add_Click({
    if ($script:Running) {
        New-Item -ItemType File -Path ($StatusPath + '.skip') -Force | Out-Null
        $ui.SkipBtn.IsEnabled = $false
        $ui.StepText.Text = 'Завершую фазу…'
    }
})
$ui.StopBtn.Add_Click({
    if (-not $script:Running -or $script:StopSent) { return }
    if ($script:StopArmedAt) {
        New-Item -ItemType File -Path ($StatusPath + '.stop') -Force | Out-Null
        $script:StopSent = $true
        $ui.StopBtn.IsEnabled = $false; $ui.SkipBtn.IsEnabled = $false
        $ui.StopBtn.Content = 'Зупиняю…'
        $ui.PhaseHint.Text = 'Зупиняю: звіт складеться з того, що вже зібрано. Якщо ще йде огляд системи, доведеться його дочекатися.'
    } else {
        $script:StopArmedAt = Get-Date
        $ui.StopBtn.Content = 'Точно зупинити?'
    }
})
$ui.SendBtn.Add_Click({ Send-Report })
$ui.FolderBtn.Add_Click({ Open-Folder })
$win.Add_Closing({
    param($s, $e)
    if ($script:Running) {
        $ans = [Windows.MessageBox]::Show('Перевірка ще триває. Зупинити її й закрити вікно? Зібране до цього моменту збережеться в архів у папці reports, але надіслати його доведеться вручну.', 'Діагностика ноутбука', 'YesNo', 'Warning')
        if ($ans -ne 'Yes') { $e.Cancel = $true }
        else { New-Item -ItemType File -Path ($StatusPath + '.stop') -Force | Out-Null }
    }
})
if ($AutoStart) { $win.Add_ContentRendered({ Start-Run $true }) }

Show-View 'setup'
[void]$win.ShowDialog()
if (-not $script:Running) { foreach ($f in $StatusPath, ($StatusPath + '.skip'), ($StatusPath + '.stop'), ($StatusPath + '.tmp')) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
