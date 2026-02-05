# UI.ps1 - WPF dark-mode interface for Process Notes to VBA

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $scriptRoot) { $scriptRoot = $PSScriptRoot }

# Load core engine
. (Join-Path $scriptRoot "Core.ps1")

# Load config
$configPath = Join-Path $scriptRoot "config.json"
$appConfig = $null
if (Test-Path $configPath) {
    $appConfig = Get-Content $configPath -Raw | ConvertFrom-Json
}

# Default dimensions
$winWidth  = if ($appConfig) { $appConfig.ui.windowWidth }  else { 1280 }
$winHeight = if ($appConfig) { $appConfig.ui.windowHeight } else { 820 }
$codeFontSize  = if ($appConfig) { $appConfig.ui.codeFontSize }  else { 13 }
$notesFontSize = if ($appConfig) { $appConfig.ui.notesFontSize } else { 13 }

# ============================================================
# XAML layout
# ============================================================

[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Process Notes to VBA"
        Width="$winWidth" Height="$winHeight"
        WindowStartupLocation="CenterScreen"
        Background="#1e1e1e">
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Background" Value="#2d2d30"/>
            <Setter Property="Foreground" Value="#cccccc"/>
            <Setter Property="BorderBrush" Value="#3f3f46"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="12,6"/>
            <Setter Property="Margin" Value="3"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="FontSize" Value="12"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>
        <Style TargetType="Label">
            <Setter Property="Foreground" Value="#cccccc"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="FontSize" Value="12"/>
        </Style>
        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="#cccccc"/>
            <Setter Property="FontFamily" Value="Segoe UI"/>
            <Setter Property="Margin" Value="4,2"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Background" Value="#252526"/>
            <Setter Property="Foreground" Value="#d4d4d4"/>
            <Setter Property="BorderBrush" Value="#3f3f46"/>
            <Setter Property="FontFamily" Value="Consolas"/>
            <Setter Property="Padding" Value="4"/>
        </Style>
    </Window.Resources>

    <DockPanel>
        <!-- Top toolbar -->
        <Border DockPanel.Dock="Top" Background="#2d2d30" BorderBrush="#3f3f46" BorderThickness="0,0,0,1" Padding="4">
            <WrapPanel>
                <Button x:Name="btnGenerate" Content="Generate VBA" FontWeight="Bold" Background="#0e639c" Foreground="White"/>
                <Button x:Name="btnExport" Content="Export .bas"/>
                <Button x:Name="btnCopy" Content="Copy to Clipboard"/>
                <Button x:Name="btnClear" Content="Clear All"/>
                <Separator Style="{x:Null}" Width="20"/>
                <Button x:Name="btnLoadWord" Content="Load Word Doc"/>
                <Button x:Name="btnLoadText" Content="Load Text File"/>
                <Separator Style="{x:Null}" Width="20"/>
                <Button x:Name="btnSettings" Content="Settings"/>
            </WrapPanel>
        </Border>

        <!-- Bottom panel - template browser -->
        <Border DockPanel.Dock="Bottom" Background="#252526" BorderBrush="#3f3f46" BorderThickness="0,1,0,0" Height="200">
            <DockPanel>
                <Border DockPanel.Dock="Top" Background="#2d2d30" Padding="6,4">
                    <DockPanel>
                        <Label Content="Template Library" FontWeight="Bold" DockPanel.Dock="Left"/>
                        <TextBox x:Name="txtTemplateSearch" Width="200" DockPanel.Dock="Right"
                                 FontFamily="Segoe UI" FontSize="12" Margin="4,0"/>
                        <Label Content="Search:" DockPanel.Dock="Right"/>
                        <WrapPanel x:Name="pnlCategoryButtons" DockPanel.Dock="Left" Margin="10,0,0,0"/>
                    </DockPanel>
                </Border>
                <DataGrid x:Name="dgTemplates" AutoGenerateColumns="False" IsReadOnly="True"
                          Background="#1e1e1e" Foreground="#d4d4d4" BorderThickness="0"
                          RowBackground="#252526" AlternatingRowBackground="#2d2d30"
                          GridLinesVisibility="None" HeadersVisibility="Column"
                          CanUserSortColumns="True" SelectionMode="Single"
                          FontFamily="Segoe UI" FontSize="12">
                    <DataGrid.ColumnHeaderStyle>
                        <Style TargetType="DataGridColumnHeader">
                            <Setter Property="Background" Value="#333337"/>
                            <Setter Property="Foreground" Value="#cccccc"/>
                            <Setter Property="Padding" Value="8,4"/>
                            <Setter Property="BorderBrush" Value="#3f3f46"/>
                            <Setter Property="BorderThickness" Value="0,0,1,1"/>
                        </Style>
                    </DataGrid.ColumnHeaderStyle>
                    <DataGrid.Columns>
                        <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="180"/>
                        <DataGridTextColumn Header="Category" Binding="{Binding Category}" Width="100"/>
                        <DataGridTextColumn Header="Description" Binding="{Binding Description}" Width="*"/>
                    </DataGrid.Columns>
                </DataGrid>
            </DockPanel>
        </Border>

        <!-- Status bar -->
        <Border DockPanel.Dock="Bottom" Background="#007acc" Padding="8,3">
            <TextBlock x:Name="txtStatus" Text="Ready" Foreground="White" FontFamily="Segoe UI" FontSize="11"/>
        </Border>

        <!-- Main content: two panels side by side -->
        <Grid>
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="5"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>

            <!-- Left panel: Process notes input -->
            <DockPanel Grid.Column="0">
                <Border DockPanel.Dock="Top" Background="#2d2d30" Padding="6,4">
                    <DockPanel>
                        <Label Content="Process Notes" FontWeight="Bold"/>
                        <Label x:Name="lblStepCount" Content="" DockPanel.Dock="Right" FontStyle="Italic"/>
                    </DockPanel>
                </Border>
                <DockPanel DockPanel.Dock="Bottom" Height="150">
                    <Border DockPanel.Dock="Top" Background="#2d2d30" Padding="6,4" BorderBrush="#3f3f46" BorderThickness="0,1,0,0">
                        <Label Content="Detected Steps" FontWeight="Bold" FontSize="11"/>
                    </Border>
                    <ListBox x:Name="lstSteps" Background="#1e1e1e" Foreground="#d4d4d4"
                             BorderThickness="0" FontFamily="Consolas" FontSize="11"/>
                </DockPanel>
                <TextBox x:Name="txtNotes" AcceptsReturn="True" AcceptsTab="True"
                         VerticalScrollBarVisibility="Auto" TextWrapping="Wrap"
                         FontSize="13" FontFamily="Consolas"/>
            </DockPanel>

            <!-- Splitter -->
            <GridSplitter Grid.Column="1" Width="5" Background="#3f3f46"
                          HorizontalAlignment="Stretch" VerticalAlignment="Stretch"/>

            <!-- Right panel: Generated VBA output -->
            <DockPanel Grid.Column="2">
                <Border DockPanel.Dock="Top" Background="#2d2d30" Padding="6,4">
                    <DockPanel>
                        <Label Content="Generated VBA" FontWeight="Bold"/>
                        <Label x:Name="lblLineCount" Content="" DockPanel.Dock="Right" FontStyle="Italic"/>
                    </DockPanel>
                </Border>
                <Grid>
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="40"/>
                        <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <!-- Line numbers -->
                    <TextBox x:Name="txtLineNums" Grid.Column="0"
                             IsReadOnly="True" Background="#1e1e1e" Foreground="#858585"
                             BorderThickness="0" FontFamily="Consolas" FontSize="$codeFontSize"
                             VerticalScrollBarVisibility="Hidden" TextAlignment="Right"
                             Padding="0,4,4,4" IsHitTestVisible="False"/>
                    <!-- Code area -->
                    <TextBox x:Name="txtCode" Grid.Column="1"
                             AcceptsReturn="True" AcceptsTab="True"
                             VerticalScrollBarVisibility="Auto" TextWrapping="NoWrap"
                             HorizontalScrollBarVisibility="Auto"
                             FontFamily="Consolas" FontSize="$codeFontSize"
                             Background="#1e1e1e" Foreground="#d4d4d4"
                             BorderThickness="0" Padding="4"/>
                </Grid>
            </DockPanel>
        </Grid>
    </DockPanel>
</Window>
"@

# ============================================================
# Build the window
# ============================================================

$reader = [System.Xml.XmlNodeReader]::new($xaml)
$window = [Windows.Markup.XamlReader]::Load($reader)

# Grab named controls
$btnGenerate  = $window.FindName("btnGenerate")
$btnExport    = $window.FindName("btnExport")
$btnCopy      = $window.FindName("btnCopy")
$btnClear     = $window.FindName("btnClear")
$btnLoadWord  = $window.FindName("btnLoadWord")
$btnLoadText  = $window.FindName("btnLoadText")
$btnSettings  = $window.FindName("btnSettings")
$txtNotes     = $window.FindName("txtNotes")
$txtCode      = $window.FindName("txtCode")
$txtLineNums  = $window.FindName("txtLineNums")
$txtStatus    = $window.FindName("txtStatus")
$lstSteps     = $window.FindName("lstSteps")
$lblStepCount = $window.FindName("lblStepCount")
$lblLineCount = $window.FindName("lblLineCount")
$dgTemplates  = $window.FindName("dgTemplates")
$txtTemplateSearch = $window.FindName("txtTemplateSearch")
$pnlCategoryButtons = $window.FindName("pnlCategoryButtons")

# Fix font size binding (XAML can't bind to PS vars directly for FontSize)
$txtNotes.FontSize = $notesFontSize

# ============================================================
# App state
# ============================================================

$script:GenerationSettings = @{
    ModuleName      = "AutoGenerated"
    ProcPrefix      = "Process_"
    ErrorHandling   = $true
    ScreenUpdating  = $true
    StatusBar       = $false
    SingleProcedure = ""
}

$script:AllTemplates = Get-VBATemplates
$script:CurrentCategory = "All"

# ============================================================
# Helper functions
# ============================================================

function Update-LineNumbers {
    $lines = $txtCode.Text -split "`n"
    $nums = @()
    for ($i = 1; $i -le $lines.Count; $i++) {
        $nums += $i.ToString()
    }
    $txtLineNums.Text = $nums -join "`n"
    $lblLineCount.Content = "$($lines.Count) lines"
}

function Update-Status {
    param([string]$Message)
    $txtStatus.Text = $Message
}

function Load-TemplateGrid {
    param([string]$Category = "All", [string]$Search = "")

    $items = $script:AllTemplates

    if ($Category -ne "All") {
        $items = $items | Where-Object { $_.Category -eq $Category }
    }

    if ($Search.Length -gt 0) {
        $s = $Search.ToLower()
        $items = $items | Where-Object {
            $_.Name.ToLower().Contains($s) -or
            $_.Description.ToLower().Contains($s)
        }
    }

    $dgTemplates.ItemsSource = @($items)
}

function Build-CategoryButtons {
    $categories = @("All") + (Get-AllCategories)

    foreach ($cat in $categories) {
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $cat
        $btn.Padding = [System.Windows.Thickness]::new(8, 2, 8, 2)
        $btn.Margin = [System.Windows.Thickness]::new(2, 0, 2, 0)
        $btn.FontSize = 11

        $catName = $cat  # capture for closure
        $btn.Add_Click({
            $script:CurrentCategory = $catName
            Load-TemplateGrid -Category $catName -Search $txtTemplateSearch.Text
        }.GetNewClosure())

        $pnlCategoryButtons.Children.Add($btn) | Out-Null
    }
}

function Show-SettingsDialog {
    [xml]$settingsXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        Title="Generation Settings" Width="400" Height="360"
        WindowStartupLocation="CenterOwner" Background="#1e1e1e"
        ResizeMode="NoResize">
    <StackPanel Margin="20">
        <Label Content="Module Name:" Foreground="#cccccc"/>
        <TextBox x:Name="txtModName" Background="#252526" Foreground="#d4d4d4"
                 BorderBrush="#3f3f46" FontFamily="Consolas" Padding="4" Margin="0,0,0,10"/>

        <Label Content="Procedure Prefix:" Foreground="#cccccc"/>
        <TextBox x:Name="txtProcPrefix" Background="#252526" Foreground="#d4d4d4"
                 BorderBrush="#3f3f46" FontFamily="Consolas" Padding="4" Margin="0,0,0,10"/>

        <Label Content="Single Procedure Name (leave blank for separate procedures):" Foreground="#cccccc"/>
        <TextBox x:Name="txtSingleProc" Background="#252526" Foreground="#d4d4d4"
                 BorderBrush="#3f3f46" FontFamily="Consolas" Padding="4" Margin="0,0,0,10"/>

        <CheckBox x:Name="chkErrorHandling" Content="Include error handling (On Error GoTo)"
                  Foreground="#cccccc" Margin="0,4"/>
        <CheckBox x:Name="chkScreenUpdating" Content="Include ScreenUpdating toggle"
                  Foreground="#cccccc" Margin="0,4"/>
        <CheckBox x:Name="chkStatusBar" Content="Include status bar progress"
                  Foreground="#cccccc" Margin="0,4,0,15"/>

        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="btnSave" Content="Save" Width="80" Margin="0,0,8,0"
                    Background="#0e639c" Foreground="White"/>
            <Button x:Name="btnCancel" Content="Cancel" Width="80"
                    Background="#2d2d30" Foreground="#cccccc"/>
        </StackPanel>
    </StackPanel>
</Window>
"@

    $sReader = [System.Xml.XmlNodeReader]::new($settingsXaml)
    $settingsWin = [Windows.Markup.XamlReader]::Load($sReader)

    $txtModName    = $settingsWin.FindName("txtModName")
    $txtProcPrefix = $settingsWin.FindName("txtProcPrefix")
    $txtSingleProc = $settingsWin.FindName("txtSingleProc")
    $chkError      = $settingsWin.FindName("chkErrorHandling")
    $chkScreen     = $settingsWin.FindName("chkScreenUpdating")
    $chkStatus     = $settingsWin.FindName("chkStatusBar")
    $btnSave       = $settingsWin.FindName("btnSave")
    $btnCancel     = $settingsWin.FindName("btnCancel")

    # Populate with current values
    $txtModName.Text    = $script:GenerationSettings.ModuleName
    $txtProcPrefix.Text = $script:GenerationSettings.ProcPrefix
    $txtSingleProc.Text = $script:GenerationSettings.SingleProcedure
    $chkError.IsChecked  = $script:GenerationSettings.ErrorHandling
    $chkScreen.IsChecked = $script:GenerationSettings.ScreenUpdating
    $chkStatus.IsChecked = $script:GenerationSettings.StatusBar

    $btnSave.Add_Click({
        $script:GenerationSettings.ModuleName      = $txtModName.Text
        $script:GenerationSettings.ProcPrefix       = $txtProcPrefix.Text
        $script:GenerationSettings.SingleProcedure  = $txtSingleProc.Text
        $script:GenerationSettings.ErrorHandling    = $chkError.IsChecked
        $script:GenerationSettings.ScreenUpdating   = $chkScreen.IsChecked
        $script:GenerationSettings.StatusBar        = $chkStatus.IsChecked
        $settingsWin.DialogResult = $true
        $settingsWin.Close()
    })

    $btnCancel.Add_Click({
        $settingsWin.DialogResult = $false
        $settingsWin.Close()
    })

    $settingsWin.Owner = $window
    $settingsWin.ShowDialog() | Out-Null
}

function Invoke-ParseAndDisplay {
    # Parse the notes and show detected steps in the list
    $raw = $txtNotes.Text
    if ([string]::IsNullOrWhiteSpace($raw)) {
        $lstSteps.Items.Clear()
        $lblStepCount.Content = "0 steps"
        return @()
    }

    $steps = ConvertTo-ParsedSteps -RawText $raw

    $lstSteps.Items.Clear()
    foreach ($step in $steps) {
        $actionStr = ""
        if ($step.Actions.Count -gt 0) {
            $actionStr = " [" + (($step.Actions | ForEach-Object { $_.Action }) -join ", ") + "]"
        }

        $qualStr = ""
        if ($step.Qualifiers.Count -gt 0) {
            $qualStr = " (" + (($step.Qualifiers | ForEach-Object { $_.Type }) -join ", ") + ")"
        }

        $display = "$($step.Number). $($step.Text)$actionStr$qualStr"

        $item = New-Object System.Windows.Controls.ListBoxItem
        $item.Content = $display
        $item.Foreground = [System.Windows.Media.Brushes]::LightGray

        # Color code based on whether we found actions
        if ($step.Actions.Count -gt 0) {
            $item.Foreground = [System.Windows.Media.Brushes]::LightGreen
        }
        else {
            $item.Foreground = [System.Windows.Media.Brushes]::Orange
        }

        $lstSteps.Items.Add($item) | Out-Null
    }

    $lblStepCount.Content = "$($steps.Count) steps detected"
    return $steps
}

# ============================================================
# Event handlers
# ============================================================

# Generate button
$btnGenerate.Add_Click({
    Update-Status "Generating VBA code..."

    $steps = Invoke-ParseAndDisplay

    if ($steps.Count -eq 0) {
        $txtCode.Text = "' No steps detected. Paste or load process notes on the left."
        Update-LineNumbers
        Update-Status "No steps detected"
        return
    }

    try {
        $code = Invoke-GenerateVBA -InputText $txtNotes.Text -Settings $script:GenerationSettings
        $txtCode.Text = $code
        Update-LineNumbers
        Update-Status "Generated $($steps.Count) steps - $(($txtCode.Text -split "`n").Count) lines of VBA"
    }
    catch {
        $txtCode.Text = "' Error generating code:`n' $($_.Exception.Message)"
        Update-LineNumbers
        Update-Status "Error: $($_.Exception.Message)"
    }
})

# Export .bas
$btnExport.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtCode.Text)) {
        [System.Windows.MessageBox]::Show("No code to export. Generate VBA first.", "Export",
            [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
        return
    }

    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = "VBA Module (*.bas)|*.bas|All Files (*.*)|*.*"
    $dlg.FileName = "$($script:GenerationSettings.ModuleName).bas"
    $dlg.DefaultExt = ".bas"

    if ($dlg.ShowDialog()) {
        try {
            Export-VBAModule -Code $txtCode.Text -FilePath $dlg.FileName
            Update-Status "Exported to $($dlg.FileName)"
        }
        catch {
            [System.Windows.MessageBox]::Show("Export failed: $($_.Exception.Message)", "Error",
                [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
        }
    }
})

# Copy to clipboard
$btnCopy.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtCode.Text)) {
        Update-Status "Nothing to copy"
        return
    }

    [System.Windows.Clipboard]::SetText($txtCode.Text)
    Update-Status "Copied to clipboard"
})

# Clear
$btnClear.Add_Click({
    $result = [System.Windows.MessageBox]::Show(
        "Clear everything?", "Confirm",
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Question)

    if ($result -eq "Yes") {
        $txtNotes.Text = ""
        $txtCode.Text = ""
        $lstSteps.Items.Clear()
        $lblStepCount.Content = ""
        $lblLineCount.Content = ""
        $txtLineNums.Text = ""
        Update-Status "Cleared"
    }
})

# Load Word doc
$btnLoadWord.Add_Click({
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "Word Documents (*.docx;*.doc)|*.docx;*.doc|All Files (*.*)|*.*"

    if ($dlg.ShowDialog()) {
        Update-Status "Reading Word document..."
        try {
            $text = Read-WordDocument -FilePath $dlg.FileName
            $txtNotes.Text = $text
            Update-Status "Loaded: $($dlg.FileName)"
            Invoke-ParseAndDisplay | Out-Null
        }
        catch {
            [System.Windows.MessageBox]::Show(
                "Could not read Word document.`n`nMake sure Microsoft Word is installed.`n`n$($_.Exception.Message)",
                "Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
            Update-Status "Error loading document"
        }
    }
})

# Load text file
$btnLoadText.Add_Click({
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"

    if ($dlg.ShowDialog()) {
        try {
            $text = Read-TextFile -FilePath $dlg.FileName
            $txtNotes.Text = $text
            Update-Status "Loaded: $($dlg.FileName)"
            Invoke-ParseAndDisplay | Out-Null
        }
        catch {
            Update-Status "Error loading file: $($_.Exception.Message)"
        }
    }
})

# Settings
$btnSettings.Add_Click({
    Show-SettingsDialog
})

# Template search
$txtTemplateSearch.Add_TextChanged({
    Load-TemplateGrid -Category $script:CurrentCategory -Search $txtTemplateSearch.Text
})

# Template double-click to insert
$dgTemplates.Add_MouseDoubleClick({
    $selected = $dgTemplates.SelectedItem
    if ($null -eq $selected) { return }

    # Get template code with default parameter values
    $template = Get-TemplateByName -Name $selected.Name
    if ($null -eq $template) { return }

    $defaults = Get-TemplateParameterDefaults
    $code = Invoke-TemplateSubstitution -Template $template -Values $defaults

    # Insert at cursor position in code editor
    $pos = $txtCode.CaretIndex
    $txtCode.Text = $txtCode.Text.Insert($pos, "`n$code`n")
    $txtCode.CaretIndex = $pos + $code.Length + 2
    Update-LineNumbers
    Update-Status "Inserted template: $($selected.Name)"
})

# Sync line numbers when code changes
$txtCode.Add_TextChanged({
    Update-LineNumbers
})

# Sync scroll between line numbers and code
$txtCode.Add_ScrollChanged({
    param($sender, $e)
    # The line numbers box tracks via matching font size and line height
    $txtLineNums.ScrollToVerticalOffset($e.VerticalOffset)
})

# Notes text changed - update step count preview
$txtNotes.Add_TextChanged({
    $raw = $txtNotes.Text
    if ($raw.Length -gt 0) {
        $quickSteps = Split-IntoSteps -RawText $raw
        $lblStepCount.Content = "$($quickSteps.Count) steps"
    }
    else {
        $lblStepCount.Content = ""
    }
})

# ============================================================
# Initialize
# ============================================================

Build-CategoryButtons
Load-TemplateGrid -Category "All"

# Sample text so the app doesn't open completely blank
$txtNotes.Text = @"
1. Open the sales report workbook
2. Copy columns A through F from the Data sheet to a new sheet called Summary
3. Sort by column D descending
4. Bold the header row and add borders
5. Delete any rows where column C is blank
6. Add a SUM formula at the bottom of column F
7. Save as PDF to the Reports folder
"@

Invoke-ParseAndDisplay | Out-Null

Update-Status "Ready - paste or load process notes, then click Generate"

# ============================================================
# Show window
# ============================================================

$window.ShowDialog() | Out-Null
