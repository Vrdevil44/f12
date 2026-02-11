<#
.SYNOPSIS
    A floating, always-on-top Time Tracker application using WPF.

.DESCRIPTION
    This script launches a small, frameless window that stays on top of other windows.
    It allows users to:
    - Start/End their day.
    - Track time against specific projects (Smart Dropdown).
    - Log all events to 'time_log.txt'.
    - View daily history in a collapsible pane.
    - Generate daily reports on "End Day".

.NOTES
    File Name      : TimeTracker.ps1
    Author         : Antigravity
    Prerequisite   : PowerShell 5.1 or later
#>

Add-Type -AssemblyName PresentationFramework

# -----------------------------------------------------------------------------
# Configuration & State
# -----------------------------------------------------------------------------
$scriptPath = $PSScriptRoot
if (-not $scriptPath) { $scriptPath = Get-Location }
$logFile = Join-Path $scriptPath "time_log.txt"
$projectsFile = Join-Path $scriptPath "projects.txt"
$reportsDir = Join-Path $scriptPath "DailyReports"

if (-not (Test-Path $reportsDir)) { New-Item -ItemType Directory -Path $reportsDir | Out-Null }
if (-not (Test-Path $projectsFile)) { New-Item -ItemType File -Path $projectsFile | Out-Null }

$timer = $null
$script:startTime = $null
$script:isTracking = $false
$script:currentProject = ""

# -----------------------------------------------------------------------------
# Data Helpers
# -----------------------------------------------------------------------------
function Get-ProjectList {
    if (Test-Path $projectsFile) {
        Get-Content $projectsFile | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique
    }
}

function Add-Project {
    param([string]$Name)
    $curr = Get-ProjectList
    if ($curr -notcontains $Name) {
        Add-Content -Path $projectsFile -Value $Name
        return $true
    }
    return $false
}

function Write-Log {
    param ([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] $Message"
    Add-Content -Path $logFile -Value $logEntry -Encoding UTF8
}

# -----------------------------------------------------------------------------
# XAML UI Definition
# -----------------------------------------------------------------------------
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Time Tracker" Height="300" Width="300"
        WindowStyle="None" ResizeMode="NoResize"
        AllowsTransparency="True" Background="#CC2D2D30"
        Topmost="True" ShowInTaskbar="True">
    
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Margin" Value="2"/>
            <Setter Property="Padding" Value="5,2"/>
            <Setter Property="Background" Value="#DDDDDD"/>
            <Setter Property="FontSize" Value="10"/>
        </Style>
        <Style TargetType="TextBlock">
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style TargetType="ComboBox">
             <Setter Property="Height" Value="25"/>
             <Setter Property="StaysOpenOnEdit" Value="True"/>
        </Style>
    </Window.Resources>

    <Border BorderBrush="#444" BorderThickness="1" CornerRadius="5">
        <Grid Margin="5">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/> <!-- Header -->
                <RowDefinition Height="Auto"/> <!-- Project Combo -->
                <RowDefinition Height="Auto"/> <!-- Description -->
                <RowDefinition Height="Auto"/> <!-- Timer -->
                <RowDefinition Height="Auto"/> <!-- Controls -->
                <RowDefinition Height="*"/>    <!-- History Expander -->
            </Grid.RowDefinitions>

            <!-- Header -->
            <Grid Grid.Row="0" Name="HeaderGrid" Background="Transparent" Margin="0,0,0,5">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock Text=":: Time Tracker" FontWeight="Bold" Foreground="#AAAAAA" Cursor="SizeAll"/>
                <CheckBox Name="chkLock" Grid.Column="1" Content="Lock" Foreground="White" FontSize="10" VerticalAlignment="Center"/>
            </Grid>

            <!-- Project Combo -->
            <Grid Grid.Row="1" Margin="0,2">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <!-- IsEditable=True allows typing new projects -->
                <ComboBox Name="cmbProject" IsEditable="True" Text="Select or Type Project..." Foreground="Black"/>
                <Button Name="btnToggle" Grid.Column="1" Width="30" Background="LightGreen" Content="▶" FontWeight="Bold"/>
            </Grid>
            
            <!-- Description Input -->
            <Grid Grid.Row="2" Margin="0,2">
                 <TextBox Name="txtDescription" Height="22" VerticalContentAlignment="Center" Padding="4,0"
                          Text="What are you doing?" Foreground="Gray" Background="#333" BorderBrush="#555" BorderThickness="1"/>
            </Grid>

            <!-- Timer Display -->
            <StackPanel Grid.Row="3" Orientation="Vertical" HorizontalAlignment="Center" Margin="0,10">
                <TextBlock Name="lblTimer" Text="00:00:00" FontSize="26" FontWeight="Bold" Foreground="White" HorizontalAlignment="Center"/>
                <TextBlock Name="lblStatus" Text="Idle" FontSize="10" Foreground="#AAAAAA" HorizontalAlignment="Center"/>
            </StackPanel>

            <!-- Bottom Actions -->
            <UniformGrid Grid.Row="4" Rows="1" Columns="3">
                <Button Name="btnStartDay" Content="Start Day"/>
                <Button Name="btnEndDay" Content="End Day"/>
                <Button Name="btnClose" Content="X" Background="#FF6666" Foreground="White"/>
            </UniformGrid>

            <!-- Expanded History -->
            <Expander Grid.Row="5" Header="Today's History" Foreground="#AAAAAA" Margin="0,5,0,0" IsExpanded="False">
                <Border Background="#222" CornerRadius="3" Padding="2">
                    <ListBox Name="lstHistory" Background="Transparent" BorderThickness="0" Foreground="#DDD" FontSize="10" Height="80"/>
                </Border>
            </Expander>
        </Grid>
    </Border>
</Window>
"@

# -----------------------------------------------------------------------------
# Initialize Window
# -----------------------------------------------------------------------------
try {
    $reader = (New-Object System.Xml.XmlNodeReader $xaml)
    $window = [Windows.Markup.XamlReader]::Load($reader)
}
catch {
    Write-Error "Failed to load XAML: $_"
    exit
}

# Find Controls
$chkLock = $window.FindName("chkLock")
$cmbProject = $window.FindName("cmbProject")
$txtDescription = $window.FindName("txtDescription")
$btnToggle = $window.FindName("btnToggle")
$lblTimer = $window.FindName("lblTimer")
$lblStatus = $window.FindName("lblStatus")
$btnStartDay = $window.FindName("btnStartDay")
$btnEndDay = $window.FindName("btnEndDay")
$btnClose = $window.FindName("btnClose")
$HeaderGrid = $window.FindName("HeaderGrid")
$lstHistory = $window.FindName("lstHistory")

# Initialize Data
Get-ProjectList | ForEach-Object { $cmbProject.Items.Add($_) } | Out-Null

# -----------------------------------------------------------------------------
# Logic
# -----------------------------------------------------------------------------

$HeaderGrid.Add_MouseLeftButtonDown({
        if (-not $chkLock.IsChecked) { $window.DragMove() }
    })

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromSeconds(1)
$timer.Add_Tick({
        if ($script:startTime) {
            $elapsed = (Get-Date) - $script:startTime
            $lblTimer.Text = "{0:hh\:mm\:ss}" -f $elapsed
        }
    })

function Stop-Tracking {
    $endTime = Get-Date
    $duration = $endTime - $script:startTime
    $totalHours = "{0:N2}" -f $duration.TotalHours
    
    $desc = $txtDescription.Text
    if ($desc -eq "What are you doing?") { $desc = "" }
    
    Write-Log "STOP: Project '$script:currentProject' | Desc: $desc (Duration: $totalHours hrs)"
    
    # Add to History ListBox (Display: Project - Duration)
    $histItem = "$($endTime.ToString('HH:mm')) | $script:currentProject | $totalHours hrs"
    $lstHistory.Items.Insert(0, $histItem)
    
    $script:isTracking = $false
    $timer.Stop()
    $btnToggle.Content = "▶"
    $btnToggle.Background = "LightGreen"
    $lblStatus.Text = "Stopped"
    $script:startTime = $null
    
    $cmbProject.IsEnabled = $true
}

function Start-Tracking {
    param([string]$Name)
    
    if ([string]::IsNullOrWhiteSpace($Name) -or $Name -contains "Select or Type Project...") {
        [System.Windows.MessageBox]::Show("Please select or type a project name.", "Error", "OK", "Warning")
        return
    }

    # Add to Smart List if new
    if (Add-Project -Name $Name) {
        $cmbProject.Items.Add($Name) | Out-Null
    }

    $script:currentProject = $Name
    $script:startTime = Get-Date
    $script:isTracking = $true
    
    $timer.Start()
    $btnToggle.Content = "■"
    $btnToggle.Background = "OrangeRed"
    $lblStatus.Text = "Tracking: $Name"
    
    if ($txtDescription.Text -eq "What are you doing?") {
        $txtDescription.Text = "" 
        $txtDescription.Foreground = "White"
    }
    
    Write-Log "START: Project '$Name'"
    
    $cmbProject.IsEnabled = $false 
}

$btnToggle.Add_Click({
        if ($script:isTracking) { Stop-Tracking }
        else { Start-Tracking -Name $cmbProject.Text }
    })

# Placeholders
$txtDescription.Add_GotFocus({
        if ($txtDescription.Text -eq "What are you doing?") {
            $txtDescription.Text = ""; $txtDescription.Foreground = "White"
        }
    })
$txtDescription.Add_LostFocus({
        if ([string]::IsNullOrWhiteSpace($txtDescription.Text)) {
            $txtDescription.Text = "What are you doing?"; $txtDescription.Foreground = "Gray"
        }
    })

$btnStartDay.Add_Click({
        Write-Log "=== DAY STARTED ==="
        $lstHistory.Items.Insert(0, "--- Day Started ---")
    })

# End Day & Reporting
$btnEndDay.Add_Click({
        if ($script:isTracking) {
            $res = [System.Windows.MessageBox]::Show("Timer is running. Stop it to end day?", "Confirm", "YesNo", "Warning")
            if ($res -eq "Yes") { Stop-Tracking } else { return }
        }
    
        $today = (Get-Date).Date
        $todayStr = $today.ToString("yyyy-MM-dd")
    
        # 1. Calculate Totals
        $stats = @{}
        if (Test-Path $logFile) {
            $lines = Get-Content $logFile
            foreach ($line in $lines) {
                # Regex to find Duration entries for Today
                if ($line -match "^\[$todayStr.*STOP: Project '(.+?)' .*Duration: (\d+\.\d+) hrs") {
                    $p = $matches[1]
                    $h = [double]$matches[2]
                    if (-not $stats.ContainsKey($p)) { $stats[$p] = 0.0 }
                    $stats[$p] += $h
                }
            }
        }
    
        # 2. Generate Report
        $reportPath = Join-Path $reportsDir "$todayStr.txt"
        $reportContent = @(
            "Day Report: $todayStr",
            "Generated at: $(Get-Date)",
            "----------------------------------------"
        )
    
        $grandTotal = 0
        foreach ($k in $stats.Keys) {
            $val = $stats[$k]
            $grandTotal += $val
            $reportContent += "$k : {0:N2} hrs" -f $val
        }
    
        $reportContent += "----------------------------------------"
        $reportContent += "TOTAL : {0:N2} hrs" -f $grandTotal
    
        Set-Content -Path $reportPath -Value $reportContent -Encoding UTF8
    
        Write-Log "=== DAY ENDED (Total: {0:N2} hrs) ===" -f $grandTotal
    
        [System.Windows.MessageBox]::Show("Day Ended.`nReport saved to: $reportPath`nTotal: {0:N2} hrs" -f $grandTotal, "Time Tracker")
    })

$btnClose.Add_Click({
        if ($script:isTracking) {
            $result = [System.Windows.MessageBox]::Show("Timer is still running. Stop and exit?", "Confirm", "YesNo", "Warning")
            if ($result -eq "No") { return }
            Stop-Tracking
        }
        $window.Close()
    })

$window.Left = [System.Windows.SystemParameters]::PrimaryScreenWidth - 320
$window.Top = 20
$window.ShowDialog() | Out-Null
