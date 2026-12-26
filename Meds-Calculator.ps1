<#
.SYNOPSIS
Estimates medication supply and creates refill calendar appointments.

.DESCRIPTION
Medication Supply Calculator is a Windows Forms application for tracking up to
10 medications. It estimates remaining quantities and refill dates from each
medication's fill date, quantity, and daily or weekly schedule. It can also
show a monthly availability overview and create Outlook-compatible .ics files
with one one-hour, one-day-reminder event per refill date.

The calculator opens in burgundy dark mode. Use the theme button in the
header to switch between dark and light mode without clearing your entries.

.NOTES
Script Name:   Meds-Calculator.ps1
Author:        KNail
Website:       https://www.my02dcents.com/
Version:       1.1
Creation Date: 2026-11-22
Last Updated:  2026-12-26
Purpose:       Estimate medication supply and prepare refill reminders.

Version history:
2026-12-26  1.1  Wider layout, rounded controls, burgundy dark mode, a light
                 theme, and light-gray input fields and calendar tiles.
2026-11-22  1.0  Initial release.

This software is free to use and is provided "AS IS", without warranties of
any kind, express or implied, including merchantability, fitness for a
particular purpose, and noninfringement. Use it at your own risk. To the
extent permitted by law, the author is not liable for any claims, damages,
or losses arising from its use, including incorrect estimates, data loss,
or injury.

Supply estimates are measured at the start of the selected date. The daily
schedule supports 1-4 doses per day. Weekly means one dose every seven days,
starting on the fill-date weekday. This tool does not account for missed doses,
as-needed use, dose changes, partial fills, or other irregular schedules.
It is not medical advice and does not replace prescription instructions.
Verify estimates and refill instructions with a qualified healthcare professional.

.EXAMPLE
.\Meds-Calculator.ps1
Launches the medication supply calculator.

.LINK
https://www.my02dcents.com/
#>

# ==================================================
# MARK: Application theme and form setup
# ==================================================
#region Application theme and form setup
Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
Add-Type -AssemblyName System.Drawing -ErrorAction Stop
[System.Windows.Forms.Application]::EnableVisualStyles()

$Script:MaxMedicationCount = 10
$Script:MedicationEntries = [System.Collections.Generic.List[System.Object]]::new()
$Script:CurrentMedicationResults = @()
$Script:UiFontFamily = 'Segoe UI'
$Script:DatePickerFont = New-Object System.Drawing.Font($Script:UiFontFamily, 10)
$Script:DarkMode = $true
$Script:ThemePalettes = @{
    Dark = @{
        Canvas = '#160E12'; Header = '#310F18'; Card = '#28161C'; Well = '#180F13'
        Border = '#60313C'; Text = '#FFF4F6'; Muted = '#D2B8C0'; Accent = '#FF686C'
        Button = '#3B2029'; Hover = '#502632'; Primary = '#C32138'; PrimaryOver = '#B21D33'
        Input = '#E4E4E4'; InputText = '#242124'; CalendarOutline = '#A52139'
        PrimaryText = '#FFFFFF'; Available = '#22633D'; Depleted = '#A12E39'; NotFilled = '#615A5D'
    }
    Light = @{
        Canvas = '#F6F1F3'; Header = '#F3DFE5'; Card = '#FFFFFF'; Well = '#FBF6F8'
        Border = '#B58C98'; Text = '#321C24'; Muted = '#694954'; Accent = '#98223A'
        Button = '#F4E7EB'; Hover = '#EAD3DB'; Primary = '#A52139'; PrimaryOver = '#891A2E'
        Input = '#E4E4E4'; InputText = '#321C24'; CalendarOutline = '#98223A'
        PrimaryText = '#FFFFFF'; Available = '#22633D'; Depleted = '#A12E39'; NotFilled = '#615A5D'
    }
}

function Get-CalculatorPalette {
    $Palette = @{}
    $Colors = if ($Script:DarkMode) { $Script:ThemePalettes.Dark } else { $Script:ThemePalettes.Light }
    foreach ($Key in $Colors.Keys)
    {
        $Palette[$Key] = [System.Drawing.ColorTranslator]::FromHtml($Colors[$Key])
    }
    if ([System.Windows.Forms.SystemInformation]::HighContrast)
    {
        foreach ($Key in @('Canvas', 'Header', 'Card', 'Well', 'Button', 'Hover', 'Input'))
        {
            $Palette[$Key] = [System.Drawing.SystemColors]::Window
        }
        foreach ($Key in @('Text', 'Muted', 'Border', 'Accent', 'Available', 'Depleted', 'NotFilled', 'InputText', 'CalendarOutline'))
        {
            $Palette[$Key] = [System.Drawing.SystemColors]::WindowText
        }
        $Palette.Primary = $Palette.PrimaryOver = [System.Drawing.SystemColors]::Highlight
        $Palette.PrimaryText = [System.Drawing.SystemColors]::HighlightText
    }
    return $Palette
}

if (-not ('MedsCalculatorGuiV2.RoundedDatePicker' -as [type]))
{
    $ThemeReferences = @(
        [System.Windows.Forms.Control].Assembly.Location
        [System.ComponentModel.Component].Assembly.Location
        [System.Drawing.Color].Assembly.Location
        [System.Drawing.Graphics].Assembly.Location
    ) | Select-Object -Unique

    Add-Type -ReferencedAssemblies $ThemeReferences -ErrorAction Stop -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace MedsCalculatorGuiV2
{
    internal static class RoundedSurface
    {
        internal static void Paint(Graphics Graphics, Rectangle Bounds, int Diameter, Color Surround, Color Fill, Color Outline)
        {
            Graphics.Clear(Surround);
            int Width = Bounds.Width - 1;
            int Height = Bounds.Height - 1;
            Diameter = Math.Min(Diameter, Math.Min(Width, Height));
            if (Diameter < 2)
                return;

            GraphicsState State = Graphics.Save();
            try
            {
                Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (GraphicsPath Shape = new GraphicsPath())
                using (SolidBrush Brush = new SolidBrush(Fill))
                using (Pen Pen = new Pen(Outline))
                {
                    Shape.AddArc(0, 0, Diameter, Diameter, 180, 90);
                    Shape.AddArc(Width - Diameter, 0, Diameter, Diameter, 270, 90);
                    Shape.AddArc(Width - Diameter, Height - Diameter, Diameter, Diameter, 0, 90);
                    Shape.AddArc(0, Height - Diameter, Diameter, Diameter, 90, 90);
                    Shape.CloseFigure();
                    Graphics.FillPath(Brush, Shape);
                    Graphics.DrawPath(Pen, Shape);
                }
            }
            finally { Graphics.Restore(State); }
        }

        internal static void DrawCaption(Graphics Graphics, string Text, Font Font, Rectangle Bounds, Color Color,
            StringAlignment Alignment)
        {
            using (SolidBrush Brush = new SolidBrush(Color))
            using (StringFormat Format = new StringFormat())
            {
                Format.Alignment = Alignment;
                Format.LineAlignment = StringAlignment.Center;
                Format.Trimming = StringTrimming.EllipsisCharacter;
                Format.FormatFlags = StringFormatFlags.NoWrap;
                Graphics.DrawString(Text, Font, Brush, Bounds, Format);
            }
        }
    }

    public sealed class RoundedPanel : Panel
    {
        public int Diameter { get; set; }
        public Color BorderColor { get; set; }
        public Color FocusColor { get; set; }

        public RoundedPanel()
        {
            Diameter = 20;
            SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer, true);
        }

        protected override void OnEnter(EventArgs Args) { base.OnEnter(Args); Invalidate(); }
        protected override void OnLeave(EventArgs Args) { base.OnLeave(Args); Invalidate(); }

        protected override void OnPaintBackground(PaintEventArgs Args)
        {
            if (Parent == null)
                base.OnPaintBackground(Args);
            else
                RoundedSurface.Paint(Args.Graphics, ClientRectangle, Diameter, Parent.BackColor,
                    BackColor, ContainsFocus && !FocusColor.IsEmpty ? FocusColor : BorderColor);
        }
    }

    public sealed class RoundedButton : Button
    {
        private bool DefaultButton;
        public Color FocusColor { get; set; }

        public RoundedButton()
        {
            FlatStyle = FlatStyle.Flat;
            SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer, true);
        }

        public override void NotifyDefault(bool Value)
        {
            base.NotifyDefault(Value);
            DefaultButton = Value;
            Invalidate();
        }

        protected override void OnMouseEnter(EventArgs Args) { base.OnMouseEnter(Args); Invalidate(); }
        protected override void OnMouseLeave(EventArgs Args) { base.OnMouseLeave(Args); Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs Args) { base.OnMouseDown(Args); Invalidate(); }
        protected override void OnMouseUp(MouseEventArgs Args) { base.OnMouseUp(Args); Invalidate(); }

        protected override void OnPaint(PaintEventArgs Args)
        {
            if (Parent == null)
            {
                base.OnPaint(Args);
                return;
            }

            Rectangle Bounds = ClientRectangle;
            bool Hovered = Enabled && Bounds.Contains(PointToClient(Cursor.Position));
            Color Fill = !Hovered ? BackColor :
                Capture && MouseButtons == MouseButtons.Left ? FlatAppearance.MouseDownBackColor : FlatAppearance.MouseOverBackColor;
            Color TextColor = Enabled ? ForeColor : SystemColors.GrayText;
            Color Outline = Enabled && (Focused || DefaultButton) ? FocusColor : FlatAppearance.BorderColor;
            RoundedSurface.Paint(Args.Graphics, Bounds, 14, Parent.BackColor, Fill, Outline);
            Bounds.Inflate(-6, 0);
            RoundedSurface.DrawCaption(Args.Graphics, Text, Font, Bounds, TextColor, StringAlignment.Center);
            if (Focused && ShowFocusCues)
            {
                Bounds = ClientRectangle;
                Bounds.Inflate(-4, -4);
                ControlPaint.DrawFocusRectangle(Args.Graphics, Bounds, TextColor, Fill);
            }
        }
    }

    public sealed class RoundedDatePicker : DateTimePicker
    {
        public RoundedDatePicker()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        }

        // Let Windows paint the active editor so date segments, keyboard input, and the popup work as usual.
        protected override void OnGotFocus(EventArgs Args)
        {
            SetStyle(ControlStyles.UserPaint, false);
            base.OnGotFocus(Args);
            Invalidate(true);
        }

        protected override void OnLostFocus(EventArgs Args)
        {
            SetStyle(ControlStyles.UserPaint, true);
            base.OnLostFocus(Args);
            Invalidate(true);
        }

        protected override void OnValueChanged(EventArgs Args)
        {
            base.OnValueChanged(Args);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs Args)
        {
            Args.Graphics.Clear(BackColor);
            Rectangle Caption = new Rectangle(2, 0, Math.Max(0, Width - 24), Height);
            RoundedSurface.DrawCaption(Args.Graphics, Text, Font, Caption, ForeColor, StringAlignment.Near);

            int X = Width - 10;
            int Y = Height / 2;
            using (Pen Glyph = new Pen(ForeColor, 1.5f))
            {
                if (ShowUpDown)
                {
                    Args.Graphics.DrawLines(Glyph, new[] { new Point(X - 4, Y - 2), new Point(X, Y - 6), new Point(X + 4, Y - 2) });
                    Y += 4;
                }
                Args.Graphics.DrawLines(Glyph, new[] { new Point(X - 4, Y - 2), new Point(X, Y + 2), new Point(X + 4, Y - 2) });
            }
        }
    }

    public sealed class ResultsList : ListView
    {
        public Color HeaderBackColor { get; set; }
        public Color HeaderBorderColor { get; set; }

        public ResultsList()
        {
            DoubleBuffered = true;
            OwnerDraw = true;
        }

        protected override void OnDrawColumnHeader(DrawListViewColumnHeaderEventArgs Args)
        {
            Rectangle Bounds = Args.Bounds;
            using (SolidBrush Fill = new SolidBrush(HeaderBackColor))
                Args.Graphics.FillRectangle(Fill, Bounds);
            using (Pen Outline = new Pen(HeaderBorderColor))
                Args.Graphics.DrawLine(Outline, Bounds.Left, Bounds.Bottom - 1, Bounds.Right, Bounds.Bottom - 1);
            Bounds.Inflate(-6, 0);
            if (Bounds.Width > 0)
                RoundedSurface.DrawCaption(Args.Graphics, Args.Header.Text, Font, Bounds, ForeColor, StringAlignment.Near);
        }

        protected override void OnDrawItem(DrawListViewItemEventArgs Args) { Args.DrawDefault = true; }
        protected override void OnDrawSubItem(DrawListViewSubItemEventArgs Args) { Args.DrawDefault = true; }
    }
}
'@
}

function Set-CalculatorTheme([System.Windows.Forms.Control]$Control, [hashtable]$Palette) {
    $Control.ForeColor = $Palette.Text
    if ($Control -is [System.Windows.Forms.Form])
    {
        $Control.BackColor = $Palette.Canvas
    }
    elseif ($Control -is [MedsCalculatorGuiV2.RoundedPanel])
    {
        $Control.BackColor = switch ($Control.Tag) {
            'Header' { $Palette.Header }
            'Input' { $Palette.Input }
            'Well' { $Palette.Well }
            'CalendarDay' { $Palette.Input }
            'SelectedDay' { $Palette.Input }
            default { $Palette.Card }
        }
        $Control.BorderColor = if ($Control.Tag -eq 'SelectedDay') { $Palette.CalendarOutline } else { $Palette.Border }
        if ($Control.Tag -in 'Input', 'Well') { $Control.FocusColor = $Palette.Accent }
    }
    elseif ($Control -is [MedsCalculatorGuiV2.RoundedButton])
    {
        $Primary = $Control.Tag -eq 'Primary'
        $Control.BackColor = if ($Primary) { $Palette.Primary } else { $Palette.Button }
        $Control.ForeColor = if ($Primary) { $Palette.PrimaryText } else { $Palette.Text }
        $Control.FlatAppearance.BorderColor = $Palette.Border
        $Control.FlatAppearance.MouseOverBackColor = if ($Primary) { $Palette.PrimaryOver } else { $Palette.Hover }
        $Control.FlatAppearance.MouseDownBackColor = if ($Primary) { $Palette.PrimaryOver } else { $Palette.Well }
        $Control.FocusColor = $Palette.Accent
    }
    elseif ($Control -is [MedsCalculatorGuiV2.ResultsList])
    {
        $Control.BackColor = $Palette.Well
        $Control.HeaderBackColor = $Palette.Button
        $Control.HeaderBorderColor = $Palette.Border
    }
    elseif ($Control -is [System.Windows.Forms.DateTimePicker])
    {
        $Control.BackColor = $Palette.Input
        $Control.ForeColor = $Palette.InputText
        $Control.CalendarMonthBackground = $Palette.Input
        $Control.CalendarForeColor = $Palette.InputText
        $Control.CalendarTitleBackColor = $Palette.Header
        $Control.CalendarTitleForeColor = $Palette.Text
    }
    elseif ($Control -is [System.Windows.Forms.TextBoxBase] -or
            $Control -is [System.Windows.Forms.NumericUpDown] -or
            $Control -is [System.Windows.Forms.ComboBox])
    {
        $Control.BackColor = $Palette.Input
        $Control.ForeColor = $Palette.InputText
        $Control.Invalidate($true)
        return
    }
    elseif ($Control -is [System.Windows.Forms.FlowLayoutPanel] -or $Control -is [System.Windows.Forms.TableLayoutPanel])
    {
        $Control.BackColor = $Palette.Canvas
    }
    elseif ($Control -is [System.Windows.Forms.Label])
    {
        switch ($Control.Tag) {
            'Muted' { $Control.ForeColor = $Palette.Muted }
            'Accent' { $Control.ForeColor = $Palette.Accent }
            'Active' { $Control.ForeColor = $Palette.Available }
            'Depleted' { $Control.ForeColor = $Palette.Depleted }
            'NotFilled' { $Control.ForeColor = $Palette.NotFilled }
            'CalendarDate' { $Control.ForeColor = $Palette.InputText }
            'SelectedDate' { $Control.ForeColor = $Palette.CalendarOutline }
            'Weekday' {
                $Control.BackColor = $Palette.Input
                $Control.ForeColor = $Palette.InputText
            }
            'ResultsHint' {
                $Control.BackColor = $Palette.Well
                $Control.ForeColor = $Palette.Muted
            }
        }
    }
    foreach ($Child in $Control.Controls)
    {
        Set-CalculatorTheme -Control $Child -Palette $Palette
    }
    $Control.Invalidate()
}

function Add-RoundedField([System.Windows.Forms.Control]$Parent, [System.Windows.Forms.Control]$Control) {
    # Keep the native editor, focus order, and popup inside the themed outline.
    $Frame = [MedsCalculatorGuiV2.RoundedPanel]::new()
    $Frame.Tag = if ($Control -is [MedsCalculatorGuiV2.ResultsList]) { 'Well' } else { 'Input' }
    $Frame.Diameter = 14
    $Height = [Math]::Max(36, $Control.Height + 4)
    $Frame.SetBounds($Control.Left - 8, $Control.Top - 2, $Control.Width + 16, $Height)
    $Control.Location = [System.Drawing.Point]::new(8, [int][Math]::Floor(($Height - $Control.Height) / 2))
    $Frame.Controls.Add($Control)
    $Parent.Controls.Add($Frame)
}

$Form = New-Object System.Windows.Forms.Form
$Form.Text = 'Medication Calculator'
$WorkingArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$Form.Size = [System.Drawing.Size]::new([Math]::Min(900, $WorkingArea.Width), [Math]::Min(930, $WorkingArea.Height))
$ContentWidth = 832
$Form.StartPosition = 'CenterScreen'
$Form.FormBorderStyle = 'FixedDialog'
$Form.MaximizeBox = $false
$Form.AutoScroll = $true
$Form.AutoScrollMargin = New-Object System.Drawing.Size(0, 10)
$Form.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 10)

$ApplicationIcon = $null
# PS2EXE runs the embedded script without a script root.
if ([string]::IsNullOrEmpty($PSScriptRoot))
{
    $ApplicationIcon = [System.Drawing.Icon]::ExtractAssociatedIcon([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
    if ($null -eq $ApplicationIcon)
    {
        throw 'Could not load the application icon from the executable.'
    }
}
else
{
    $IconPath = Join-Path $PSScriptRoot 'Meds-Calculator.ico'
    if (Test-Path -LiteralPath $IconPath -PathType Leaf)
    {
        $ApplicationIcon = New-Object System.Drawing.Icon($IconPath)
    }
}
if ($null -ne $ApplicationIcon)
{
    $Form.Icon = $ApplicationIcon
}

function New-SectionCard([string]$Title, [int]$X, [int]$Y, [int]$Width, [int]$Height) {
    $Panel = [MedsCalculatorGuiV2.RoundedPanel]::new()
    $Panel.Location = New-Object System.Drawing.Point($X, $Y)
    $Panel.Size = New-Object System.Drawing.Size($Width, $Height)
    $Panel.AccessibleName = $Title
    $Panel.AccessibleRole = 'Grouping'

    $Heading = New-Object System.Windows.Forms.Label
    $Heading.Text = $Title
    $Heading.Location = New-Object System.Drawing.Point(18, 10)
    $Heading.Size = New-Object System.Drawing.Size(($Width - 36), 22)
    $Heading.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 10, [System.Drawing.FontStyle]::Bold)
    $Panel.Controls.Add($Heading)
    $Form.Controls.Add($Panel)
    return $Panel
}

function Add-FieldLabel([System.Windows.Forms.Control]$Parent, [string]$Text, [int]$X, [int]$Y, [int]$Width) {
    $Label = New-Object System.Windows.Forms.Label
    $Label.Text = $Text
    $Label.Location = New-Object System.Drawing.Point($X, ($Y + 3))
    $Label.Size = New-Object System.Drawing.Size($Width, 22)
    $Parent.Controls.Add($Label)
}

function Set-ButtonStyle([System.Windows.Forms.Button]$Button, [bool]$Primary = $false, [float]$FontSize = 10) {
    $Button.UseVisualStyleBackColor = $false
    $Button.Cursor = [System.Windows.Forms.Cursors]::Hand
    $Button.Font = New-Object System.Drawing.Font($Script:UiFontFamily, $FontSize, [System.Drawing.FontStyle]::Bold)
    if ($Primary) { $Button.Tag = 'Primary' }
}

#endregion
# ==================================================
# ^^^^^ Application theme and form setup ^^^^^
# ==================================================

# ==================================================
# MARK: Main window and medication input controls
# ==================================================
#region Main window and medication input controls
$HeaderPanel = [MedsCalculatorGuiV2.RoundedPanel]::new()
$HeaderPanel.Location = New-Object System.Drawing.Point(20, 14)
$HeaderPanel.Size = New-Object System.Drawing.Size($ContentWidth, 76)
$HeaderPanel.Tag = 'Header'
$Form.Controls.Add($HeaderPanel)

$TitleLabel = New-Object System.Windows.Forms.Label
$TitleLabel.Text = 'Medication Supply Calculator'
$TitleLabel.Location = New-Object System.Drawing.Point(18, 10)
$TitleLabel.Size = New-Object System.Drawing.Size(520, 32)
$TitleLabel.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 18, [System.Drawing.FontStyle]::Bold)
$HeaderPanel.Controls.Add($TitleLabel)

$InstructionLabel = New-Object System.Windows.Forms.Label
$InstructionLabel.Text = 'Add each medication, then check all supplies for one shared date.'
$InstructionLabel.Location = New-Object System.Drawing.Point(20, 45)
$InstructionLabel.Size = New-Object System.Drawing.Size(530, 21)
$InstructionLabel.Tag = 'Muted'
$HeaderPanel.Controls.Add($InstructionLabel)

$ThemeButton = [MedsCalculatorGuiV2.RoundedButton]::new()
$ThemeButton.Text = 'Use light mode'
$ThemeButton.Location = [System.Drawing.Point]::new(($ContentWidth - 158), 22)
$ThemeButton.Size = [System.Drawing.Size]::new(138, 32)
Set-ButtonStyle -Button $ThemeButton -FontSize 9
$ThemeButton.Visible = -not [System.Windows.Forms.SystemInformation]::HighContrast
$ThemeButton.Add_Click({
    $Script:DarkMode = -not $Script:DarkMode
    $ThemeButton.Text = if ($Script:DarkMode) { 'Use light mode' } else { 'Use dark mode' }
    $Script:Palette = Get-CalculatorPalette
    Set-CalculatorTheme -Control $Form -Palette $Script:Palette
})
$HeaderPanel.Controls.Add($ThemeButton)

$CountPanel = [MedsCalculatorGuiV2.RoundedPanel]::new()
$CountPanel.Location = New-Object System.Drawing.Point(20, 102)
$CountPanel.Size = New-Object System.Drawing.Size($ContentWidth, 54)
$Form.Controls.Add($CountPanel)

$CountLabel = New-Object System.Windows.Forms.Label
$CountLabel.Text = 'Number of medications:'
$CountLabel.Location = New-Object System.Drawing.Point(18, 17)
$CountLabel.Size = New-Object System.Drawing.Size(165, 22)
$CountPanel.Controls.Add($CountLabel)

$MedicationCountInput = New-Object System.Windows.Forms.NumericUpDown
$MedicationCountInput.Minimum = 1
$MedicationCountInput.Maximum = $Script:MaxMedicationCount
$MedicationCountInput.Value = 1
$MedicationCountInput.Location = New-Object System.Drawing.Point(194, 11)
$MedicationCountInput.Size = New-Object System.Drawing.Size(70, 26)
$MedicationCountInput.BorderStyle = 'None'
$MedicationCountInput.AccessibleName = 'Number of medications'
Add-RoundedField -Parent $CountPanel -Control $MedicationCountInput

$CountHint = New-Object System.Windows.Forms.Label
$CountHint.Text = "Choose 1-$($Script:MaxMedicationCount)"
$CountHint.Location = New-Object System.Drawing.Point(285, 17)
$CountHint.Size = New-Object System.Drawing.Size(90, 22)
$CountHint.Tag = 'Muted'
$CountPanel.Controls.Add($CountHint)

$CopyFillDateButton = [MedsCalculatorGuiV2.RoundedButton]::new()
$CopyFillDateButton.Text = 'Copy Med 1 Fill Date to All'
$CopyFillDateButton.Location = New-Object System.Drawing.Point(($ContentWidth - 348), 9)
$CopyFillDateButton.Size = New-Object System.Drawing.Size(330, 36)
Set-ButtonStyle -Button $CopyFillDateButton -FontSize 9
$CountPanel.Controls.Add($CopyFillDateButton)

$MedicationListPanel = New-Object System.Windows.Forms.FlowLayoutPanel
$MedicationListPanel.Location = New-Object System.Drawing.Point(20, 168)
$MedicationListPanel.Size = New-Object System.Drawing.Size($ContentWidth, 244)
$MedicationListPanel.AutoScroll = $true
$MedicationListPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
$MedicationListPanel.WrapContents = $false
$MedicationListPanel.Padding = New-Object System.Windows.Forms.Padding(0)
$Form.Controls.Add($MedicationListPanel)

$MedicationToolTip = New-Object System.Windows.Forms.ToolTip
$MedicationToolTip.SetToolTip($CopyFillDateButton, 'Copies Medication 1''s fill date to the currently displayed medications. Hidden entries are unchanged.')

function New-MedicationEntry([int]$Number) {
    $Panel = [MedsCalculatorGuiV2.RoundedPanel]::new()
    $Panel.Size = New-Object System.Drawing.Size(($ContentWidth - 22), 112)
    $Panel.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 10)
    $Panel.AccessibleName = "Medication $Number"
    $Panel.AccessibleRole = 'Grouping'

    $Heading = New-Object System.Windows.Forms.Label
    $Heading.Text = "Medication $Number"
    $Heading.Location = New-Object System.Drawing.Point(18, 8)
    $Heading.Size = New-Object System.Drawing.Size(($Panel.Width - 36), 20)
    $Heading.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 10, [System.Drawing.FontStyle]::Bold)
    $Heading.Tag = 'Accent'
    $Panel.Controls.Add($Heading)

    Add-FieldLabel -Parent $Panel -Text 'Name:' -X 18 -Y 35 -Width 100
    $NameInput = New-Object System.Windows.Forms.TextBox
    $NameInput.Location = New-Object System.Drawing.Point(128, 30)
    $NameInput.Size = New-Object System.Drawing.Size(302, 25)
    $NameInput.MaxLength = 100
    $NameInput.BorderStyle = 'None'
    $NameInput.AccessibleName = "Medication $Number name"
    Add-RoundedField -Parent $Panel -Control $NameInput
    $MedicationToolTip.SetToolTip($NameInput, 'Optional. A generic medication label is used when blank.')

    Add-FieldLabel -Parent $Panel -Text 'Fill Date:' -X 454 -Y 35 -Width 80
    $FillDatePicker = [MedsCalculatorGuiV2.RoundedDatePicker]::new()
    $FillDatePicker.Format = 'Short'
    $FillDatePicker.Location = New-Object System.Drawing.Point(546, 30)
    $FillDatePicker.AutoSize = $false
    $FillDatePicker.Size = New-Object System.Drawing.Size(($Panel.Width - 572), 28)
    $FillDatePicker.Font = $Script:DatePickerFont
    $FillDatePicker.AccessibleName = "Medication $Number fill date"
    Add-RoundedField -Parent $Panel -Control $FillDatePicker

    Add-FieldLabel -Parent $Panel -Text 'Quantity:' -X 18 -Y 75 -Width 100
    $QuantityInput = New-Object System.Windows.Forms.NumericUpDown
    $QuantityInput.Minimum = 1
    $QuantityInput.Maximum = 10000
    $QuantityInput.Value = 30
    $QuantityInput.Location = New-Object System.Drawing.Point(128, 71)
    $QuantityInput.Size = New-Object System.Drawing.Size(100, 25)
    $QuantityInput.BorderStyle = 'None'
    $QuantityInput.AccessibleName = "Medication $Number quantity"
    Add-RoundedField -Parent $Panel -Control $QuantityInput

    Add-FieldLabel -Parent $Panel -Text 'Doses taken:' -X 252 -Y 75 -Width 100
    $DosesInput = New-Object System.Windows.Forms.NumericUpDown
    $DosesInput.Minimum = 1
    $DosesInput.Maximum = 4
    $DosesInput.Value = 1
    $DosesInput.Location = New-Object System.Drawing.Point(362, 71)
    $DosesInput.Size = New-Object System.Drawing.Size(68, 25)
    $DosesInput.BorderStyle = 'None'
    $DosesInput.AccessibleName = "Medication $Number doses taken"
    Add-RoundedField -Parent $Panel -Control $DosesInput

    Add-FieldLabel -Parent $Panel -Text 'Schedule:' -X 454 -Y 75 -Width 80
    $FrequencyBox = New-Object System.Windows.Forms.ComboBox
    $FrequencyBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $FrequencyBox.FlatStyle = 'Flat'
    [void]$FrequencyBox.Items.AddRange([object[]]@('Daily', 'Weekly'))
    $FrequencyBox.SelectedIndex = 0
    $FrequencyBox.Location = New-Object System.Drawing.Point(546, 71)
    $FrequencyBox.Size = New-Object System.Drawing.Size(($Panel.Width - 572), 25)
    $FrequencyBox.AccessibleName = "Medication $Number dosing frequency"
    Add-RoundedField -Parent $Panel -Control $FrequencyBox
    $MedicationToolTip.SetToolTip($FrequencyBox, 'Weekly means one dose on the fill-date weekday, repeated every 7 days.')
    $FrequencyBox.Add_SelectedIndexChanged({
        if ($FrequencyBox.SelectedItem -eq 'Weekly')
        {
            $DosesInput.Value = 1
            $DosesInput.Enabled = $false
        }
        else
        {
            $DosesInput.Enabled = $true
        }
    }.GetNewClosure())

    return [PSCustomObject]@{
        Panel = $Panel
        Heading = $Heading
        NameInput = $NameInput
        FillDatePicker = $FillDatePicker
        QuantityInput = $QuantityInput
        DosesInput = $DosesInput
        FrequencyBox = $FrequencyBox
    }
}

function Sync-MedicationEntries {
    $TargetCount = [int]$MedicationCountInput.Value
    while ($Script:MedicationEntries.Count -lt $TargetCount)
    {
        $Entry = New-MedicationEntry -Number ($Script:MedicationEntries.Count + 1)
        [void]$Script:MedicationEntries.Add($Entry)
        $MedicationListPanel.Controls.Add($Entry.Panel)
        Set-CalculatorTheme -Control $Entry.Panel -Palette $Script:Palette
    }
    for ($Index = 0; $Index -lt $Script:MedicationEntries.Count; $Index++)
    {
        $Entry = $Script:MedicationEntries[$Index]
        $Entry.Panel.Visible = $Index -lt $TargetCount
    }
}
$Script:Palette = Get-CalculatorPalette
$MedicationCountInput.Add_ValueChanged({ Sync-MedicationEntries })
Sync-MedicationEntries

#endregion
# ==================================================
# ^^^^^ Main window and medication input controls ^^^^^
# ==================================================

# ==================================================
# MARK: Shared date, result, and action controls
# ==================================================
#region Shared date, result, and action controls
$SharedCard = New-SectionCard -Title 'Spot Check Date' -X 20 -Y 424 -Width $ContentWidth -Height 66
$SpotHeading = $SharedCard.Controls[0]
$SpotHeading.Location = New-Object System.Drawing.Point(203, 18)
$SpotHeading.Size = New-Object System.Drawing.Size(180, 28)
$SpotHeading.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
$CheckDatePicker = [MedsCalculatorGuiV2.RoundedDatePicker]::new()
$CheckDatePicker.Format = 'Short'
$CheckDatePicker.Location = New-Object System.Drawing.Point(400, 17)
$CheckDatePicker.AutoSize = $false
$CheckDatePicker.Size = New-Object System.Drawing.Size(222, 28)
$CheckDatePicker.Font = $Script:DatePickerFont
$CheckDatePicker.AccessibleName = 'Spot check date'
Add-RoundedField -Parent $SharedCard -Control $CheckDatePicker

$CalculateButton = [MedsCalculatorGuiV2.RoundedButton]::new()
$CalculateButton.Text = 'Calculate All Medications'
$CalculateButton.Location = New-Object System.Drawing.Point(20, 502)
$CalculateButton.Size = New-Object System.Drawing.Size($ContentWidth, 42)
Set-ButtonStyle -Button $CalculateButton -Primary $true -FontSize 11
$Form.Controls.Add($CalculateButton)
$Form.AcceptButton = $CalculateButton

$ResultPanel = New-SectionCard -Title 'Remaining Quantity and Refill Date' -X 20 -Y 556 -Width $ContentWidth -Height 120
$ResultsList = [MedsCalculatorGuiV2.ResultsList]::new()
$ResultsList.View = [System.Windows.Forms.View]::Details
$ResultsList.HeaderStyle = [System.Windows.Forms.ColumnHeaderStyle]::Nonclickable
$ResultsList.FullRowSelect = $true
$ResultsList.ShowItemToolTips = $true
$ResultsList.BorderStyle = 'None'
$ResultsList.AccessibleName = 'Remaining quantity and refill date'
$ResultsList.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 9)
[void]$ResultsList.Columns.Add('Med Name', 320)
[void]$ResultsList.Columns.Add('Qty on Spot Check Date', 260)
[void]$ResultsList.Columns.Add('Refill Date', 185)
$ResultsList.Location = New-Object System.Drawing.Point(24, 38)
$ResultsList.Size = New-Object System.Drawing.Size(($ContentWidth - 48), 68)
Add-RoundedField -Parent $ResultPanel -Control $ResultsList

$ResultsHint = New-Object System.Windows.Forms.Label
$ResultsHint.Text = 'Enter medication details, then calculate to see each remaining quantity.'
$ResultsHint.Location = New-Object System.Drawing.Point(30, 61)
$ResultsHint.Size = New-Object System.Drawing.Size(($ContentWidth - 60), 20)
$ResultsHint.Tag = 'ResultsHint'
$ResultsHint.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 9)
$ResultPanel.Controls.Add($ResultsHint)
$ResultsHint.BringToFront()

$CalendarButton = [MedsCalculatorGuiV2.RoundedButton]::new()
$CalendarButton.Text = 'View Availability Calendar'
$CalendarButton.Location = New-Object System.Drawing.Point(20, 688)
$CalendarButton.Size = New-Object System.Drawing.Size($ContentWidth, 42)
Set-ButtonStyle -Button $CalendarButton -FontSize 11
$Form.Controls.Add($CalendarButton)

$AppointmentCard = New-SectionCard -Title 'Create Refill Appointments' -X 20 -Y 742 -Width $ContentWidth -Height 132
Add-FieldLabel -Parent $AppointmentCard -Text 'Days before refill:' -X 18 -Y 40 -Width 130
$DaysBeforeInput = New-Object System.Windows.Forms.NumericUpDown
$DaysBeforeInput.Minimum = 0
$DaysBeforeInput.Maximum = ([datetime]::MaxValue.Date - [datetime]::MinValue.Date).Days
$DaysBeforeInput.Value = 0
$DaysBeforeInput.Location = New-Object System.Drawing.Point(158, 36)
$DaysBeforeInput.Size = New-Object System.Drawing.Size(90, 26)
$DaysBeforeInput.BorderStyle = 'None'
$DaysBeforeInput.AccessibleName = 'Days before refill'
Add-RoundedField -Parent $AppointmentCard -Control $DaysBeforeInput

Add-FieldLabel -Parent $AppointmentCard -Text 'Appointment time:' -X 277 -Y 40 -Width 130
$AppointmentTimePicker = [MedsCalculatorGuiV2.RoundedDatePicker]::new()
$AppointmentTimePicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Time
$AppointmentTimePicker.ShowUpDown = $true
$AppointmentTimePicker.Value = (Get-Date).Date.AddHours(9)
$AppointmentTimePicker.Location = New-Object System.Drawing.Point(422, 36)
$AppointmentTimePicker.AutoSize = $false
$AppointmentTimePicker.Size = New-Object System.Drawing.Size(154, 28)
$AppointmentTimePicker.AccessibleName = 'Appointment time'
Add-RoundedField -Parent $AppointmentCard -Control $AppointmentTimePicker

$AppointmentDateHint = New-Object System.Windows.Forms.Label
$AppointmentDateHint.Text = '0 = refill day'
$AppointmentDateHint.Location = New-Object System.Drawing.Point(602, 43)
$AppointmentDateHint.Size = New-Object System.Drawing.Size(175, 22)
$AppointmentDateHint.Tag = 'Muted'
$AppointmentCard.Controls.Add($AppointmentDateHint)

$AppointmentButton = [MedsCalculatorGuiV2.RoundedButton]::new()
$AppointmentButton.Text = 'Create Refill Appointments (.ics)'
$AppointmentButton.Location = New-Object System.Drawing.Point(18, 82)
$AppointmentButton.Size = New-Object System.Drawing.Size(470, 38)
Set-ButtonStyle -Button $AppointmentButton -FontSize 11
$AppointmentCard.Controls.Add($AppointmentButton)

$AppointmentHint = New-Object System.Windows.Forms.Label
$AppointmentHint.Text = '1 hr; alert 1 day before appointment'
$AppointmentHint.Location = New-Object System.Drawing.Point(505, 92)
$AppointmentHint.Size = New-Object System.Drawing.Size(245, 22)
$AppointmentHint.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 8)
$AppointmentHint.Tag = 'Muted'
$AppointmentCard.Controls.Add($AppointmentHint)

$AppointmentToolTip = New-Object System.Windows.Forms.ToolTip
$AppointmentToolTip.SetToolTip($AppointmentButton, 'Creates one appointment file per refill date, with an alert one day before each appointment.')

#endregion
# ==================================================
# ^^^^^ Shared date, result, and action controls ^^^^^
# ==================================================

# ==================================================
# MARK: Supply calculations and iCalendar text helpers
# ==================================================
#region Supply calculations and iCalendar text helpers
function Get-RefillDate([datetime]$FillDate, [int]$Quantity, [int]$Doses, [string]$Frequency) {
    if ($Frequency -eq 'Weekly')
    {
        return $FillDate.Date.AddDays(($Quantity - 1) * 7)
    }

    return $FillDate.Date.AddDays([Math]::Ceiling($Quantity / $Doses) - 1)
}

function Get-RemainingQuantity([int]$Quantity, [int]$Doses, [string]$Frequency, [int]$DaysElapsed) {
    if ($Frequency -eq 'Weekly')
    {
        $DosesTaken = if ($DaysElapsed -gt 0) { [Math]::Floor(($DaysElapsed - 1) / 7) + 1 } else { 0 }
        return [Math]::Max(0, $Quantity - $DosesTaken)
    }

    return [Math]::Max(0, $Quantity - ($DaysElapsed * $Doses))
}

function ConvertTo-IcsText([string]$Text) {
    $EscapedText = $Text.Replace('\', '\\')
    $EscapedText = $EscapedText.Replace(';', '\;')
    $EscapedText = $EscapedText.Replace(',', '\,')
    $EscapedText = $EscapedText.Replace("`r`n", '\n')
    $EscapedText = $EscapedText.Replace("`r", '\n')
    $EscapedText = $EscapedText.Replace("`n", '\n')
    return $EscapedText
}

function ConvertTo-IcsContentLine([string]$Line) {
    $Builder = New-Object System.Text.StringBuilder
    $LineBytes = 0
    $Elements = [System.Globalization.StringInfo]::GetTextElementEnumerator($Line)
    while ($Elements.MoveNext())
    {
        $Element = $Elements.GetTextElement()
        $ElementBytes = [System.Text.Encoding]::UTF8.GetByteCount($Element)
        if ($LineBytes + $ElementBytes -gt 75)
        {
            [void]$Builder.Append("`r`n ")
            $LineBytes = 1
        }
        [void]$Builder.Append($Element)
        $LineBytes += $ElementBytes
    }
    return $Builder.ToString()
}

#endregion
# ==================================================
# ^^^^^ Supply calculations and iCalendar text helpers ^^^^^
# ==================================================

# ==================================================
# MARK: Medication result calculations
# ==================================================
#region Medication result calculations
function Get-MedicationResults([datetime]$AsOfDate) {
    $Results = [System.Collections.Generic.List[System.Object]]::new()
    $Count = [int]$MedicationCountInput.Value
    for ($Index = 0; $Index -lt $Count; $Index++)
    {
        $Entry = $Script:MedicationEntries[$Index]
        $Name = $Entry.NameInput.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($Name))
        {
            $Name = "Medication $($Index + 1)"
        }

        $FillDate = $Entry.FillDatePicker.Value.Date
        $Quantity = [int]$Entry.QuantityInput.Value
        $Doses = [int]$Entry.DosesInput.Value
        $Frequency = [string]$Entry.FrequencyBox.SelectedItem
        $HasStarted = $AsOfDate.Date -ge $FillDate
        $Remaining = if ($HasStarted)
        {
            $DaysElapsed = ($AsOfDate.Date - $FillDate).Days
            Get-RemainingQuantity -Quantity $Quantity -Doses $Doses -Frequency $Frequency -DaysElapsed $DaysElapsed
        }
        else
        {
            0
        }
        $RefillDate = Get-RefillDate -FillDate $FillDate -Quantity $Quantity -Doses $Doses -Frequency $Frequency
        [void]$Results.Add([PSCustomObject]@{
            Name = $Name
            FillDate = $FillDate
            Quantity = $Quantity
            Doses = $Doses
            Frequency = $Frequency
            Remaining = $Remaining
            HasStarted = $HasStarted
            RefillDate = $RefillDate
        })
    }
    return $Results.ToArray()
}

function Update-Result {
    $CheckDate = $CheckDatePicker.Value.Date
    $Results = @(Get-MedicationResults -AsOfDate $CheckDate)
    $Script:CurrentMedicationResults = $Results
    $ResultsHint.Visible = $false
    $ResultsList.BeginUpdate()
    try
    {
        $ResultsList.Columns[1].Text = 'Qty on ' + $CheckDate.ToShortDateString()
        $ResultsList.Items.Clear()
        foreach ($Medication in $Results)
        {
            $Availability = if ($Medication.HasStarted) { [string]$Medication.Remaining } else { 'Not filled yet' }
            $Item = New-Object System.Windows.Forms.ListViewItem($Medication.Name)
            [void]$Item.SubItems.Add($Availability)
            [void]$Item.SubItems.Add($Medication.RefillDate.ToShortDateString())
            $Item.ToolTipText = $Medication.Name
            [void]$ResultsList.Items.Add($Item)
        }
    }
    finally
    {
        $ResultsList.EndUpdate()
    }
}

#endregion
# ==================================================
# ^^^^^ Medication result calculations ^^^^^
# ==================================================

# ==================================================
# MARK: Monthly medication availability calendar
# ==================================================
#region Monthly medication availability calendar
function Get-CalendarDaySummary([datetime]$CalendarDate, [object[]]$Medications) {
    $MedicationLines = [System.Collections.Generic.List[System.Object]]::new()
    foreach ($Medication in $Medications)
    {
        if ($CalendarDate.Date -lt $Medication.FillDate)
        {
            $Availability = 'Not filled'
            $Status = 'NotFilled'
        }
        else
        {
            $DaysElapsed = ($CalendarDate.Date - $Medication.FillDate).Days
            $Remaining = Get-RemainingQuantity -Quantity $Medication.Quantity -Doses $Medication.Doses -Frequency $Medication.Frequency -DaysElapsed $DaysElapsed
            $Availability = [string]$Remaining
            $Status = if ($Remaining -gt 0) { 'Active' } else { 'Depleted' }
        }
        [void]$MedicationLines.Add([PSCustomObject]@{
            Text = ('{0} | {1}' -f $Medication.Name, $Availability)
            Status = $Status
        })
    }

    return [PSCustomObject]@{
        Lines = $MedicationLines.ToArray()
    }
}

function Show-AvailabilityCalendar {
    $CheckDate = $CheckDatePicker.Value.Date
    $Medications = @(Get-MedicationResults -AsOfDate $CheckDate)
    $Palette = $Script:Palette
    $WorkingArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $CalendarWidth = [Math]::Min(1280, $WorkingArea.Width)
    $CalendarHeight = [Math]::Min(980, $WorkingArea.Height)
    $CalendarForm = New-Object System.Windows.Forms.Form
    $CalendarForm.Text = 'Medication availability'
    $CalendarForm.Size = New-Object System.Drawing.Size($CalendarWidth, $CalendarHeight)
    $CalendarForm.StartPosition = 'CenterParent'
    $CalendarForm.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 9)
    $CalendarForm.Icon = $Form.Icon

    $PreviousButton = [MedsCalculatorGuiV2.RoundedButton]::new()
    $PreviousButton.Text = '< Previous'
    $PreviousButton.Location = New-Object System.Drawing.Point(12, 14)
    $PreviousButton.Size = New-Object System.Drawing.Size(100, 30)
    Set-ButtonStyle -Button $PreviousButton
    $CalendarForm.Controls.Add($PreviousButton)

    $CalendarTitle = New-Object System.Windows.Forms.Label
    $CalendarTitle.Location = New-Object System.Drawing.Point(120, 12)
    $CalendarTitle.Size = New-Object System.Drawing.Size(($CalendarForm.ClientSize.Width - 240), 34)
    $CalendarTitle.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 14, [System.Drawing.FontStyle]::Bold)
    $CalendarTitle.Tag = 'Accent'
    $CalendarTitle.TextAlign = 'MiddleCenter'
    $CalendarTitle.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $CalendarForm.Controls.Add($CalendarTitle)

    $NextButton = [MedsCalculatorGuiV2.RoundedButton]::new()
    $NextButton.Text = 'Next >'
    $NextButton.Location = New-Object System.Drawing.Point(($CalendarForm.ClientSize.Width - 112), 14)
    $NextButton.Size = New-Object System.Drawing.Size(100, 30)
    $NextButton.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    Set-ButtonStyle -Button $NextButton
    $CalendarForm.Controls.Add($NextButton)

    $CalendarGrid = New-Object System.Windows.Forms.TableLayoutPanel
    $CalendarGrid.Location = New-Object System.Drawing.Point(12, 58)
    $CalendarGrid.Size = New-Object System.Drawing.Size(
        [Math]::Max(760, $CalendarForm.ClientSize.Width - 24),
        [Math]::Max(420, $CalendarForm.ClientSize.Height - 170)
    )
    $CalendarGrid.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $CalendarGrid.ColumnCount = 7
    $CalendarGrid.RowCount = 7
    $CalendarGrid.GrowStyle = [System.Windows.Forms.TableLayoutPanelGrowStyle]::FixedSize
    for ($Column = 0; $Column -lt 7; $Column++)
    {
        $ColumnStyle = New-Object System.Windows.Forms.ColumnStyle
        $ColumnStyle.SizeType = [System.Windows.Forms.SizeType]::Percent
        $ColumnStyle.Width = 100.0 / 7
        [void]$CalendarGrid.ColumnStyles.Add($ColumnStyle)
    }
    for ($Row = 0; $Row -lt 7; $Row++)
    {
        $RowStyle = New-Object System.Windows.Forms.RowStyle
        if ($Row -eq 0)
        {
            $RowStyle.SizeType = [System.Windows.Forms.SizeType]::Absolute
            $RowStyle.Height = 30
        }
        else
        {
            $RowStyle.SizeType = [System.Windows.Forms.SizeType]::Percent
            $RowStyle.Height = 100.0 / 6
        }
        [void]$CalendarGrid.RowStyles.Add($RowStyle)
    }
    $CalendarForm.Controls.Add($CalendarGrid)

    $FirstDayOfWeek = [int][System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.FirstDayOfWeek
    $WeekdayNames = [System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.AbbreviatedDayNames
    for ($Column = 0; $Column -lt 7; $Column++)
    {
        $WeekdayLabel = New-Object System.Windows.Forms.Label
        $WeekdayLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
        $WeekdayLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $WeekdayLabel.Font = New-Object System.Drawing.Font($Script:UiFontFamily, 10, [System.Drawing.FontStyle]::Bold)
        $WeekdayLabel.Margin = [System.Windows.Forms.Padding]::new(2, 2, 2, 3)
        $WeekdayLabel.Tag = 'Weekday'
        $WeekdayLabel.Text = $WeekdayNames[($FirstDayOfWeek + $Column) % 7]
        $CalendarGrid.Controls.Add($WeekdayLabel, $Column, 0)
    }

    $Legend = New-Object System.Windows.Forms.Label
    $Legend.Location = New-Object System.Drawing.Point(12, ($CalendarGrid.Bottom + 10))
    $Legend.Size = New-Object System.Drawing.Size($CalendarGrid.Width, 50)
    $Legend.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $Legend.Tag = 'Muted'
    $Legend.Text = "Each day lists Medication | remaining quantity at the start of that date.`r`nGreen: supply available. Red: depleted. Gray: not filled yet. The outlined date is the shared spot-check date."
    $CalendarForm.Controls.Add($Legend)

    $CalendarToolTip = New-Object System.Windows.Forms.ToolTip
    $CalendarToolTip.AutoPopDelay = 30000
    $CalendarToolTip.InitialDelay = 500
    $CalendarToolTip.ReshowDelay = 100

    $CalendarForm.Tag = [datetime]::new($CheckDate.Year, $CheckDate.Month, 1)
    # The modal dialog keeps this scope alive for the navigation handlers.
    $RefreshCalendar = {
        $MonthStart = [datetime]$CalendarForm.Tag
        $CalendarTitle.Text = $MonthStart.ToString('MMMM yyyy')
        foreach ($Control in @($CalendarGrid.Controls))
        {
            if ($CalendarGrid.GetRow($Control) -gt 0)
            {
                $CalendarGrid.Controls.Remove($Control)
                $Control.Dispose()
            }
        }

        $FirstVisibleDate = $MonthStart.AddDays(-(([int]$MonthStart.DayOfWeek - $FirstDayOfWeek + 7) % 7))
        for ($DayOffset = 0; $DayOffset -lt 42; $DayOffset++)
        {
            $CalendarDate = $FirstVisibleDate.AddDays($DayOffset)
            $DaySummary = Get-CalendarDaySummary -CalendarDate $CalendarDate -Medications $Medications
            $MedicationText = ($DaySummary.Lines | ForEach-Object { $_.Text }) -join "`r`n"
            $TooltipText = "$($CalendarDate.ToLongDateString())`r`n$MedicationText"

            $Cell = [MedsCalculatorGuiV2.RoundedPanel]::new()
            $Cell.Diameter = 12
            $Cell.Dock = [System.Windows.Forms.DockStyle]::Fill
            $Cell.Margin = New-Object System.Windows.Forms.Padding(2)
            $Cell.Padding = New-Object System.Windows.Forms.Padding(5, 3, 5, 3)
            $CalendarToolTip.SetToolTip($Cell, $TooltipText)
            $Cell.Tag = if ($CalendarDate.Date -eq $CheckDate) { 'SelectedDay' } else { 'CalendarDay' }

            for ($LineIndex = $DaySummary.Lines.Count - 1; $LineIndex -ge 0; $LineIndex--)
            {
                $Line = $DaySummary.Lines[$LineIndex]
                $LineLabel = New-Object System.Windows.Forms.Label
                $LineLabel.Dock = [System.Windows.Forms.DockStyle]::Top
                $LineLabel.Height = 18
                $LineLabel.AutoEllipsis = $true
                $LineLabel.Text = $Line.Text
                $LineLabel.Tag = $Line.Status
                $CalendarToolTip.SetToolTip($LineLabel, $TooltipText)
                $Cell.Controls.Add($LineLabel)
            }
            $DayLabel = New-Object System.Windows.Forms.Label
            $DayLabel.Dock = [System.Windows.Forms.DockStyle]::Top
            $DayLabel.Height = 20
            $DayLabel.Text = [string]$CalendarDate.Day
            $DayLabel.Tag = if ($CalendarDate.Date -eq $CheckDate) {
                'SelectedDate'
            } elseif ($CalendarDate.Month -ne $MonthStart.Month) {
                'NotFilled'
            } else {
                'CalendarDate'
            }
            $CalendarToolTip.SetToolTip($DayLabel, $TooltipText)
            $Cell.Controls.Add($DayLabel)
            $CalendarGrid.Controls.Add($Cell, $DayOffset % 7, ([int][Math]::Floor($DayOffset / 7) + 1))
            Set-CalculatorTheme -Control $Cell -Palette $Palette
        }
    }

    $PreviousButton.Add_Click({
        $CalendarForm.Tag = ([datetime]$CalendarForm.Tag).AddMonths(-1)
        & $RefreshCalendar
    })
    $NextButton.Add_Click({
        $CalendarForm.Tag = ([datetime]$CalendarForm.Tag).AddMonths(1)
        & $RefreshCalendar
    })

    try
    {
        Set-CalculatorTheme -Control $CalendarForm -Palette $Palette
        & $RefreshCalendar
        [void]$CalendarForm.ShowDialog($Form)
    }
    finally
    {
        $CalendarToolTip.Dispose()
        $CalendarForm.Dispose()
    }
}

#endregion
# ==================================================
# ^^^^^ Monthly medication availability calendar ^^^^^
# ==================================================

# ==================================================
# MARK: iCalendar generation and application event handlers
# ==================================================
#region iCalendar generation and application event handlers
function New-IcsEventContent([object[]]$Medications, [TimeSpan]$AppointmentTime, [int]$DaysBeforeRefill) {
    if ($Medications.Count -eq 0)
    {
        throw 'At least one medication is required for an appointment.'
    }
    $RefillDate = $Medications[0].RefillDate.Date
    foreach ($Medication in $Medications)
    {
        if ($Medication.RefillDate.Date -ne $RefillDate)
        {
            throw 'Medications in an appointment must have the same refill date.'
        }
    }
    if ($DaysBeforeRefill -lt 0 -or $DaysBeforeRefill -gt ($RefillDate - [datetime]::MinValue.Date).Days)
    {
        throw "The days-before value is outside the valid date range for refill date $($RefillDate.ToShortDateString())."
    }
    $AppointmentDate = $RefillDate.AddDays(-$DaysBeforeRefill)
    $AppointmentStartLocal = [DateTime]::SpecifyKind(
        $AppointmentDate.Add($AppointmentTime),
        [DateTimeKind]::Local
    )
    if ([System.TimeZoneInfo]::Local.IsInvalidTime($AppointmentStartLocal))
    {
        throw "The selected appointment time does not exist on $($AppointmentDate.ToShortDateString()) because of a daylight-saving time change."
    }

    $AppointmentStartUtc = $AppointmentStartLocal.ToUniversalTime()
    $AppointmentEndUtc = $AppointmentStartUtc.AddHours(1)
    $InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
    $StartUtc = $AppointmentStartUtc.ToString("yyyyMMdd'T'HHmmss'Z'", $InvariantCulture)
    $EndUtc = $AppointmentEndUtc.ToString("yyyyMMdd'T'HHmmss'Z'", $InvariantCulture)
    $StampUtc = [DateTime]::UtcNow.ToString("yyyyMMdd'T'HHmmss'Z'", $InvariantCulture)
    $Uid = '{0}@meds-calculator' -f [guid]::NewGuid().ToString()
    $Names = ($Medications | ForEach-Object { $_.Name }) -join ', '
    $EscapedSummary = ConvertTo-IcsText -Text "$Names refill"
    $RefillDateText = $RefillDate.ToString('yyyy-MM-dd', $InvariantCulture)
    $EscapedDescription = ConvertTo-IcsText -Text "Refill $Names medication supply. Refill date: $RefillDateText."
    $EventLines = @(
        'BEGIN:VEVENT'
        "UID:$Uid"
        "DTSTAMP:$StampUtc"
        "DTSTART:$StartUtc"
        "DTEND:$EndUtc"
        "SUMMARY:$EscapedSummary"
        "DESCRIPTION:$EscapedDescription"
        'BEGIN:VALARM'
        'TRIGGER;RELATED=START:-P1D'
        'ACTION:DISPLAY'
        'DESCRIPTION:Medication refill reminder'
        'END:VALARM'
        'END:VEVENT'
    )
    return ($EventLines | ForEach-Object { ConvertTo-IcsContentLine -Line $_ }) -join "`r`n"
}

function New-IcsCalendarContent([object[]]$Medications, [TimeSpan]$AppointmentTime, [int]$DaysBeforeRefill) {
    $CalendarLines = [System.Collections.Generic.List[string]]::new()
    foreach ($Line in @(
        'BEGIN:VCALENDAR'
        'VERSION:2.0'
        'PRODID:-//Meds Calculator//Refill Appointment//EN'
        'CALSCALE:GREGORIAN'
        'METHOD:PUBLISH'
    ))
    {
        [void]$CalendarLines.Add($Line)
    }
    [void]$CalendarLines.Add((New-IcsEventContent -Medications $Medications -AppointmentTime $AppointmentTime -DaysBeforeRefill $DaysBeforeRefill))
    [void]$CalendarLines.Add('END:VCALENDAR')
    return $CalendarLines -join "`r`n"
}

function New-IcsAppointmentFiles([object[]]$Medications, [TimeSpan]$AppointmentTime, [int]$DaysBeforeRefill) {
    $Groups = @($Medications | Group-Object -Property { $_.RefillDate.Date.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) } | Sort-Object Name)
    foreach ($Group in $Groups)
    {
        [PSCustomObject]@{
            FileName = "Refills-$($Group.Name).ics"
            Content = New-IcsCalendarContent -Medications $Group.Group -AppointmentTime $AppointmentTime -DaysBeforeRefill $DaysBeforeRefill
        }
    }
}

$CopyFillDateButton.Add_Click({
    $FillDate = $Script:MedicationEntries[0].FillDatePicker.Value.Date
    for ($Index = 1; $Index -lt [int]$MedicationCountInput.Value; $Index++)
    {
        $Script:MedicationEntries[$Index].FillDatePicker.Value = $FillDate
    }
    if ($Script:CurrentMedicationResults.Count -gt 0)
    {
        Update-Result
    }
})
$CalculateButton.Add_Click({ Update-Result })
$CalendarButton.Add_Click({ Show-AvailabilityCalendar })
$AppointmentButton.Add_Click({
    Update-Result
    $Medications = @(Get-MedicationResults -AsOfDate $CheckDatePicker.Value.Date)
    try
    {
        $CalendarFiles = @(New-IcsAppointmentFiles -Medications $Medications -AppointmentTime $AppointmentTimePicker.Value.TimeOfDay -DaysBeforeRefill ([int]$DaysBeforeInput.Value))
    }
    catch
    {
        [void][System.Windows.Forms.MessageBox]::Show(
            $Form,
            "Could not create the appointments: $($_.Exception.Message)",
            'Appointment creation failed',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }

    $Dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $Dialog.Description = 'Choose a folder for the medication refill appointment files.'
    $DocumentsPath = [Environment]::GetFolderPath('MyDocuments')
    if (-not [string]::IsNullOrWhiteSpace($DocumentsPath))
    {
        $Dialog.SelectedPath = $DocumentsPath
    }

    try
    {
        if ($Dialog.ShowDialog($Form) -ne [System.Windows.Forms.DialogResult]::OK)
        {
            return
        }
        $DestinationFolder = $Dialog.SelectedPath
    }
    finally
    {
        $Dialog.Dispose()
    }

    $SavedPaths = [System.Collections.Generic.List[string]]::new()
    $CurrentPath = $null
    try
    {
        foreach ($CalendarFile in $CalendarFiles)
        {
            $BaseName = [System.IO.Path]::GetFileNameWithoutExtension($CalendarFile.FileName)
            $Counter = 1
            do
            {
                $Suffix = if ($Counter -gt 1) { "-$Counter" } else { '' }
                $CurrentPath = [System.IO.Path]::Combine($DestinationFolder, "$BaseName$Suffix.ics")
                $Counter++
            } while (Test-Path -LiteralPath $CurrentPath)

            $Stream = [System.IO.File]::Open($CurrentPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try
            {
                $Writer = [System.IO.StreamWriter]::new($Stream, [System.Text.UTF8Encoding]::new($false))
                try
                {
                    $Writer.Write($CalendarFile.Content + "`r`n")
                }
                finally
                {
                    $Writer.Dispose()
                }
            }
            finally
            {
                $Stream.Dispose()
            }
            [void]$SavedPaths.Add($CurrentPath)
        }
    }
    catch
    {
        $SavedDetails = if ($SavedPaths.Count -gt 0) { $SavedPaths -join "`r`n" } else { '(none)' }
        [void][System.Windows.Forms.MessageBox]::Show(
            $Form,
            "Could not create all appointment files: $($_.Exception.Message)`r`n`r`nLast attempted file (which may be incomplete):`r`n$CurrentPath`r`n`r`nFiles created so far:`r`n$SavedDetails",
            'Appointment files failed',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return
    }

    $OpenErrors = [System.Collections.Generic.List[string]]::new()
    foreach ($SavedPath in $SavedPaths)
    {
        try
        {
            Start-Process -FilePath $SavedPath -ErrorAction Stop
        }
        catch
        {
            [void]$OpenErrors.Add("$SavedPath`r`n$($_.Exception.Message)")
        }
    }
    if ($OpenErrors.Count -gt 0)
    {
        [void][System.Windows.Forms.MessageBox]::Show(
            $Form,
            "The files were saved, but these could not be opened automatically:`r`n`r`n$($OpenErrors -join "`r`n`r`n")",
            'Appointment files saved',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
    }
})

try
{
    Set-CalculatorTheme -Control $Form -Palette $Script:Palette
    [void]$Form.ShowDialog()
}
finally
{
    $Form.Dispose()
    $MedicationToolTip.Dispose()
    $AppointmentToolTip.Dispose()
    $Script:DatePickerFont.Dispose()
    if ($null -ne $ApplicationIcon)
    {
        $ApplicationIcon.Dispose()
    }
}
#endregion
# ==================================================
# ^^^^^ iCalendar generation and application event handlers ^^^^^
# ==================================================

