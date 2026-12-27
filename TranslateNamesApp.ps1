#Requires -Version 5.1
<#
.SYNOPSIS
    Bulk-translate file and folder names with a preview/apply/undo workflow.

.DESCRIPTION
    Scans a folder, translates each file/folder name through Google Translate
    (free gtx endpoint) or DeepL, shows a preview you can edit, then renames.
    Every rename is journalled so it can be undone, including after a restart.

    Highlights:
      * One clean window: drop a folder, pick languages, preview, apply. All
        other options live in a separate Options dialog.
      * Google requests are batched (up to 24 names per request) with a
        single-request fallback; DeepL uses corrected language codes and
        clear auth/quota/language errors.
      * Offline mode previews cached translations with no network at all.
      * File/folder names are segmented first: release tags (S01E02, 1080p,
        x265, group/bracket blocks, ...) are preserved verbatim and only the
        natural-language parts are translated. A glossary overrides terms,
        and the built-in glossary editor writes the CSV for you.
      * Renames are planned before they run: name collisions with the disk and
        with the rest of the batch are resolved explicitly, and chains such as
        A -> B (where B is also being renamed) are reordered.
      * Undo is crash-safe: every rename is appended to a JSONL journal before
        it happens, so a power cut or kill cannot lose the trail.
      * Name sanitising covers invalid characters, reserved DOS device names,
        trailing dots/spaces, emoji-safe truncation and long paths.
      * Case-only renames (FOO -> Foo) are handled via a temp-name two-step.
      * Translations are cached on disk, so re-previewing a tree is free.

.PARAMETER InitialPath
    Folder to load at startup. If a file is passed, its parent folder is used.

.PARAMETER InstallContextMenu
    Registers a "Translate names..." verb for folders under HKCU, then exits.

.PARAMETER UninstallContextMenu
    Removes the context-menu verb, then exits.

.PARAMETER SelfTest
    Runs the built-in offline test suite and exits (0 = all pass).

.PARAMETER Plan
    Headless mode: scans this folder and writes the proposed renames to CSV
    without touching a single file.

.PARAMETER PlanOut
    CSV path for -Plan. Defaults to translate-names-plan.csv in the current
    directory.

.PARAMETER NoNetwork
    With -Plan: do not contact a translation provider. Names are segmented and
    normalised, with Status "Skipped (offline)". Useful for dry runs.

.PARAMETER DataDir
    Overrides %LOCALAPPDATA%\TranslateNames (settings, cache, undo journal).

.PARAMETER From
    Source language name for -Plan (default: Auto-Detect).

.PARAMETER To
    Target language name for -Plan (default: English).

.PARAMETER Quiet
    Suppresses console output in headless modes.

.PARAMETER Portable
    Keep settings, cache, glossary and the undo journal in a TranslateNamesData
    folder beside the app (or beside LaxisFilenamesTranslator.exe) instead of
    %LOCALAPPDATA%. Also enabled automatically by an empty file named
    TranslateNames.portable next to the executable.

.PARAMETER Help
    Open the built-in Help / Glossary window on startup, then exit when it is
    closed.

.EXAMPLE
    .\TranslateNamesApp.ps1 "D:\Downloads\Anime"

.EXAMPLE
    LaxisFilenamesTranslator.exe "D:\Downloads\Anime"   (single-file build)

.EXAMPLE
    .\TranslateNamesApp.ps1 -SelfTest

.EXAMPLE
    .\TranslateNamesApp.ps1 -Plan "D:\Downloads\Anime" -NoNetwork -PlanOut .\anime-plan.csv
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$InitialPath,

    [switch]$InstallContextMenu,
    [switch]$UninstallContextMenu,

    [switch]$SelfTest,

    [Parameter(Position = 1)]
    [string]$Plan,

    [string]$PlanOut,

    [switch]$NoNetwork,

    [string]$DataDir,

    [string]$From,

    [string]$To,

    [switch]$Quiet,

    [switch]$Help,

    [switch]$Portable
)

$ErrorActionPreference = 'Stop'

# The product name is shown everywhere a person looks. Data folder names, the
# portable marker, the temp folder, the single-instance mutex, the registry key
# and the script file keep the old "TranslateNames" spelling so an update keeps
# settings, cache, glossary, undo journal and installed context-menu entries.
$script:AppName    = 'Laxi''s Filenames Translator'
$script:AppVersion = '4.1.0'
$script:ScriptPath = if ($PSCommandPath) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
$script:ScriptDir  = Split-Path -Parent $script:ScriptPath
# When started from LaxisFilenamesTranslator.exe the launcher exports its own path, so
# registry entries and portable data point at the real executable, not at the
# temporary script copy the launcher extracts.
$script:HostExe    = [string]$env:TRANSLATENAMES_HOST_EXE
$script:AppBase    = if ($script:HostExe) { Split-Path -Parent $script:HostExe } else { $script:ScriptDir }
$script:PortableMode = [bool]$Portable
if (-not $script:PortableMode -and $script:AppBase -and (Test-Path -LiteralPath (Join-Path $script:AppBase 'TranslateNames.portable'))) {
    $script:PortableMode = $true
}
$script:Headless   = [bool]($SelfTest -or $Plan)
$script:DataDir    = if ($DataDir) {
    [System.IO.Path]::GetFullPath($DataDir)
} elseif ($script:PortableMode) {
    Join-Path $script:AppBase 'TranslateNamesData'
} else {
    Join-Path $env:LOCALAPPDATA 'TranslateNames'
}

# Env-gated startup tracing used by Run-CorpusTests.ps1; a no-op otherwise.
# Each line carries the milliseconds since the script started, so where startup
# time goes is measurable instead of guessed.
$script:BootWatch = [System.Diagnostics.Stopwatch]::StartNew()
function Write-BootLog {
    param([string]$Message)
    if ($env:TRANSLATENAMES_SMOKE_REPORT) {
        try {
            $elapsed = if ($script:BootWatch) { [int]$script:BootWatch.ElapsedMilliseconds } else { 0 }
            [System.IO.File]::AppendAllText($env:TRANSLATENAMES_SMOKE_REPORT, ('BOOT ' + $elapsed + 'ms ' + $Message + [Environment]::NewLine))
        } catch { }
    }
}
Write-BootLog 'params'

#region ---------------------------------------------------------- Shell integration

function Get-ShellVerbCommand {
    param([string]$ArgumentToken)
    if ($script:HostExe -and (Test-Path -LiteralPath $script:HostExe)) {
        # Packaged build: point Explorer straight at the single exe.
        return ('"{0}" "{1}"' -f $script:HostExe, $ArgumentToken)
    }
    $vbs = Join-Path $script:ScriptDir 'Translate.vbs'
    if (Test-Path -LiteralPath $vbs) {
        return ('"{0}" "{1}" "{2}"' -f "$env:SystemRoot\System32\wscript.exe", $vbs, $ArgumentToken)
    }
    return ('"{0}" -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "{1}" "{2}"' -f `
        "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe", $script:ScriptPath, $ArgumentToken)
}

function Install-ShellIntegration {
    # %1 is the selected folder for Directory\shell; %V is only defined for the
    # Background and Drive verbs. Mixing them up makes "Translate names..." open
    # the wrong folder, so each root gets the token Windows actually supplies.
    $roots = [ordered]@{
        'HKCU:\Software\Classes\Directory\shell\TranslateNames'           = '%1'
        'HKCU:\Software\Classes\Directory\Background\shell\TranslateNames' = '%V'
        'HKCU:\Software\Classes\Drive\shell\TranslateNames'               = '%V'
    }
    foreach ($root in $roots.Keys) {
        $null = New-Item -Path $root -Force
        Set-ItemProperty -Path $root -Name '(default)' -Value 'Translate names with Laxi''s Filenames Translator...'
        Set-ItemProperty -Path $root -Name 'Icon' -Value 'imageres.dll,-5308'
        $null = New-Item -Path "$root\command" -Force
        Set-ItemProperty -Path "$root\command" -Name '(default)' -Value (Get-ShellVerbCommand $roots[$root])
    }
    Write-Host "Context-menu entry installed for folders, folder backgrounds and drives."
    foreach ($root in $roots.Keys) {
        Write-Host ("  {0}  ->  {1}" -f $root.Split('\')[-2], $roots[$root])
    }
}

function Uninstall-ShellIntegration {
    $roots = @(
        'HKCU:\Software\Classes\Directory\shell\TranslateNames'
        'HKCU:\Software\Classes\Directory\Background\shell\TranslateNames'
        'HKCU:\Software\Classes\Drive\shell\TranslateNames'
    )
    foreach ($root in $roots) {
        if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
    }
    Write-Host "Context-menu entry removed."
}

if ($InstallContextMenu)   { Install-ShellIntegration;   return }
if ($UninstallContextMenu) { Uninstall-ShellIntegration; return }
Write-BootLog 'shell-integration'

#endregion

#region ---------------------------------------------------------- STA guard

# WinForms drag-and-drop requires an STA thread (OLE). Windows PowerShell is
# STA by default; pwsh 6 and hosts that embed us may not be. Relaunch once.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA' -and -not $env:TRANSLATENAMES_STA -and -not $script:Headless) {
    $env:TRANSLATENAMES_STA = '1'
    if ($script:HostExe -and (Test-Path -LiteralPath $script:HostExe)) {
        $relaunchArgs = if ($InitialPath) { '"{0}"' -f $InitialPath } else { '' }
        Start-Process -FilePath $script:HostExe -ArgumentList $relaunchArgs
        return
    }
    $host_exe = try { (Get-Process -Id $PID).Path } catch { $null }
    if (-not $host_exe) { $host_exe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" }
    $relaunchArgs = '-NoProfile -STA -ExecutionPolicy Bypass -File "{0}"' -f $script:ScriptPath
    if ($InitialPath) { $relaunchArgs += ' "{0}"' -f $InitialPath }
    Start-Process -FilePath $host_exe -ArgumentList $relaunchArgs -WindowStyle Hidden
    return
}

#endregion

#region ---------------------------------------------------------- Runtime setup

# TLS: enable 1.2 and (where the framework knows about it) 1.3, without poking
# undefined bit values into the enum, which throws on some builds.
try {
    $protocols = [Net.SecurityProtocolType]::Tls12
    if ([enum]::GetNames([Net.SecurityProtocolType]) -contains 'Tls13') {
        $protocols = $protocols -bor [Net.SecurityProtocolType]::Tls13
    }
    [Net.ServicePointManager]::SecurityProtocol = $protocols
} catch { }
try { [Net.ServicePointManager]::DefaultConnectionLimit = 16 } catch { }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:InteropReady = $false
$interopSource = @'
using System;
using System.Collections;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TranslateNames
{
    public static class Native
    {
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int StrCmpLogicalW(string a, string b);

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("shcore.dll")]
        private static extern int SetProcessDpiAwareness(int value);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left; public int Top; public int Right; public int Bottom; }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref RECT lParam);

        private const int LVM_GETSUBITEMRECT = 0x1000 + 56;
        private const int LVIR_BOUNDS = 0;

        // Client-area bounds of one cell. There is no managed equivalent that
        // accounts for horizontal scrolling, and a virtual-mode ListView cannot
        // use LabelEdit, so the inline cell editor needs this to land exactly on
        // the cell it is replacing.
        public static Rectangle GetCellBounds(ListView list, int itemIndex, int columnIndex)
        {
            if (list == null || itemIndex < 0 || columnIndex < 0) return Rectangle.Empty;
            try
            {
                // Input: left = subitem index, top = which part to report.
                RECT rect = new RECT();
                rect.Left = columnIndex;
                rect.Top = LVIR_BOUNDS;
                SendMessage(list.Handle, LVM_GETSUBITEMRECT, (IntPtr)itemIndex, ref rect);
                if (rect.Right <= rect.Left || rect.Bottom <= rect.Top) return Rectangle.Empty;
                return Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
            }
            catch { return Rectangle.Empty; }
        }

        // Bring an already-running instance forward instead of asking the user
        // to go find it (or, worse, opening a second window that would race it).
        public static bool ActivateWindow(string title)
        {
            try
            {
                IntPtr handle = FindWindow(null, title);
                if (handle == IntPtr.Zero) return false;
                ShowWindow(handle, 9);
                return SetForegroundWindow(handle);
            }
            catch { return false; }
        }

        public static int NaturalCompare(string a, string b)
        {
            try { return StrCmpLogicalW(a ?? "", b ?? ""); }
            catch { return String.Compare(a, b, StringComparison.OrdinalIgnoreCase); }
        }

        // Dark title bar. Attribute 20 on current Windows 10/11, 19 on early 1809 builds.
        public static void SetDarkTitleBar(IntPtr hwnd, bool enabled)
        {
            int flag = enabled ? 1 : 0;
            try
            {
                if (DwmSetWindowAttribute(hwnd, 20, ref flag, sizeof(int)) != 0)
                    DwmSetWindowAttribute(hwnd, 19, ref flag, sizeof(int));
            }
            catch { }
        }

        // System-DPI awareness only: WinForms on .NET Framework does not reflow
        // reliably under per-monitor v2 without an app manifest, and blurry is
        // better than broken.
        public static void EnableDpiAwareness()
        {
            try { if (SetProcessDpiAwarenessContext(new IntPtr(-2))) return; } catch { }
            try { if (SetProcessDpiAwareness(1) == 0) return; } catch { }
            try { SetProcessDPIAware(); } catch { }
        }

        [DllImport("user32.dll", EntryPoint = "SendMessageW")]
        private static extern IntPtr SendMessagePtr(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern uint GetClipboardSequenceNumber();

        // Test hook: sends the message a mouse double-click delivers to a label
        // and reports whether the clipboard sequence number stayed the same.
        // GetClipboardSequenceNumber reads a counter, not clipboard content.
        public static bool ProbeLabelDoubleClick(IntPtr hwnd)
        {
            uint before = GetClipboardSequenceNumber();
            SendMessagePtr(hwnd, 0x0203, IntPtr.Zero, IntPtr.Zero);
            return GetClipboardSequenceNumber() == before;
        }
    }

    // ListView that does not flicker while thousands of rows stream in.
    public class BufferedListView : ListView
    {
        public BufferedListView()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true);
        }
    }

    // A stock Label copies its text to the clipboard when double-clicked: the
    // native static control does that since Vista (SS_NOTIFY, which WinForms
    // sets) and there is no property to turn it off. Eat WM_LBUTTONDBLCLK in
    // DefWndProc before the native control sees it, so captions stay plain
    // text. Managed DoubleClick events still fire normally.
    public class QuietLabel : Label
    {
        private const int WM_LBUTTONDBLCLK = 0x0203;

        protected override void DefWndProc(ref Message m)
        {
            if (m.Msg == WM_LBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            base.DefWndProc(ref m);
        }
    }

    // NumericUpDown that scrolls one increment per wheel notch (the stock
    // control jumps by SystemInformation.MouseWheelScrollLines) and responds
    // to the wheel while merely hovered.
    public class WheelNumericUpDown : NumericUpDown
    {
        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            // Focusing on hover is what makes the wheel work here at all, but
            // stealing focus mid-sentence from a text box is worse than that.
            Form owner = FindForm();
            if (owner != null && owner.ActiveControl is TextBoxBase) return;
            if (CanFocus) Focus();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            HandledMouseEventArgs handled = e as HandledMouseEventArgs;
            if (handled != null) handled.Handled = true;
            if (e.Delta > 0) UpButton();
            else if (e.Delta < 0) DownButton();
        }
    }

    // Explorer-style sort: "Part 2" before "Part 10".
    public class NaturalListViewComparer : IComparer
    {
        public int Column { get; set; }
        public SortOrder Order { get; set; }

        public NaturalListViewComparer(int column, SortOrder order)
        {
            Column = column;
            Order = order;
        }

        public int Compare(object x, object y)
        {
            ListViewItem a = x as ListViewItem;
            ListViewItem b = y as ListViewItem;
            if (a == null || b == null) return 0;
            if (Column >= a.SubItems.Count || Column >= b.SubItems.Count) return 0;

            int result = Native.NaturalCompare(a.SubItems[Column].Text, b.SubItems[Column].Text);
            return Order == SortOrder.Descending ? -result : result;
        }
    }

    // Rounded rectangle outline used by the flat modern controls.
    public static class RoundedGeometry
    {
        public static GraphicsPath Rect(Rectangle bounds, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int diameter = radius * 2;
            if (radius <= 0 || diameter >= bounds.Width || diameter >= bounds.Height)
            {
                path.AddRectangle(bounds);
                return path;
            }
            path.AddArc(bounds.X, bounds.Y, diameter, diameter, 180, 90);
            path.AddArc(bounds.Right - diameter - 1, bounds.Y, diameter, diameter, 270, 90);
            path.AddArc(bounds.Right - diameter - 1, bounds.Bottom - diameter - 1, diameter, diameter, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - diameter - 1, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    // Flat, rounded button with hover and pressed states. Owner-drawn so the
    // window keeps one look in light and dark mode instead of mixing the
    // system button theme with custom colours.
    public class ModernButton : Button
    {
        private bool hovering;
        private bool pressing;
        public int CornerRadius = 6;
        public bool Outlined = false;
        public Color OutlineColor = Color.Gray;
        public Color HoverColor = Color.Empty;
        public Color DownColor = Color.Empty;
        public Color DisabledColor = Color.Gray;
        public Color DisabledTextColor = Color.DimGray;

        public ModernButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e) { hovering = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hovering = false; pressing = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) { pressing = true; Invalidate(); }
            base.OnMouseDown(e);
        }
        protected override void OnMouseUp(MouseEventArgs e) { pressing = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { hovering = false; pressing = false; Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color parentBack = Parent != null ? Parent.BackColor : SystemColors.Control;
            g.Clear(parentBack);
            Rectangle bounds = new Rectangle(0, 0, Width - 1, Height - 1);
            Color fill = BackColor;
            if (!Enabled) fill = DisabledColor;
            else if (pressing) fill = DownColor;
            else if (hovering) fill = HoverColor;
            using (GraphicsPath path = RoundedGeometry.Rect(bounds, CornerRadius))
            {
                using (SolidBrush brush = new SolidBrush(fill)) { g.FillPath(brush, path); }
                if (Outlined)
                {
                    using (Pen pen = new Pen(OutlineColor)) { pen.Alignment = PenAlignment.Inset; g.DrawPath(pen, path); }
                }
            }
            Color textColor = Enabled ? ForeColor : DisabledTextColor;
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, textColor,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            if (Focused && ShowFocusCues)
            {
                Rectangle focusRect = new Rectangle(3, 3, Width - 7, Height - 7);
                ControlPaint.DrawFocusRectangle(g, focusRect, textColor, fill);
            }
        }
    }

    // Slim rounded progress bar; the stock ProgressBar ignores the theme and
    // renders as a heavy Vista gradient.
    public class ModernProgressBar : Control
    {
        private int currentValue;
        private int maximumValue = 100;
        public Color TrackColor = Color.Gainsboro;
        public Color BarColor = Color.RoyalBlue;
        public int CornerRadius = 4;

        public ModernProgressBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        public int Value
        {
            get { return currentValue; }
            set
            {
                int clamped = Math.Max(0, Math.Min(maximumValue, value));
                if (clamped != currentValue) { currentValue = clamped; Invalidate(); }
            }
        }

        public int Maximum
        {
            get { return maximumValue; }
            set
            {
                maximumValue = Math.Max(1, value);
                if (currentValue > maximumValue) currentValue = maximumValue;
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            Rectangle bounds = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath track = RoundedGeometry.Rect(bounds, CornerRadius))
            using (SolidBrush trackBrush = new SolidBrush(TrackColor))
            {
                g.FillPath(trackBrush, track);
            }
            if (maximumValue <= 0 || currentValue <= 0) return;
            int width = (int)Math.Round((double)bounds.Width * currentValue / maximumValue);
            if (width < 1) width = 1;
            Rectangle filled = new Rectangle(bounds.X, bounds.Y, Math.Min(bounds.Width, width), bounds.Height);
            using (GraphicsPath fill = RoundedGeometry.Rect(filled, CornerRadius))
            using (SolidBrush fillBrush = new SolidBrush(BarColor))
            {
                g.FillPath(fillBrush, fill);
            }
        }
    }

    // Panel that draws a rounded border; the drop zone uses it for its outline.
    public class RoundedPanel : Panel
    {
        public int CornerRadius = 8;
        public Color BorderColor = Color.Gray;
        public int BorderThickness = 1;
        public bool Dashed = false;

        public RoundedPanel()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (BorderThickness <= 0) return;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle bounds = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = RoundedGeometry.Rect(bounds, CornerRadius))
            using (Pen pen = new Pen(BorderColor, BorderThickness))
            {
                pen.Alignment = PenAlignment.Inset;
                if (Dashed) pen.DashStyle = DashStyle.Dash;
                g.DrawPath(pen, path);
            }
        }
    }
}
'@

Write-BootLog 'interop-start'
$refAssemblies = New-Object System.Collections.Generic.List[string]
foreach ($type in @([System.Windows.Forms.Form], [System.Drawing.Point])) {
    $location = $type.Assembly.Location
    if ($location -and -not $refAssemblies.Contains($location)) { $refAssemblies.Add($location) }
}
if ($PSVersionTable.PSEdition -eq 'Core') {
    # The Desktop compiler references mscorlib and System implicitly; Core does not.
    foreach ($type in @([System.Object], [System.Runtime.InteropServices.Marshal], [System.ComponentModel.Component])) {
        $location = $type.Assembly.Location
        if ($location -and -not $refAssemblies.Contains($location)) { $refAssemblies.Add($location) }
    }
    $runtimeDir = [System.Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
    foreach ($dll in 'netstandard.dll', 'System.Runtime.dll') {
        $path = Join-Path $runtimeDir $dll
        if ((Test-Path -LiteralPath $path) -and -not $refAssemblies.Contains($path)) { $refAssemblies.Add($path) }
    }
}

try {
    Add-Type -TypeDefinition $interopSource -ReferencedAssemblies $refAssemblies.ToArray() -ErrorAction Stop
    $script:InteropReady = $true
} catch {
    Write-Warning "Native helpers unavailable, falling back to stock controls: $($_.Exception.Message)"
}
Write-BootLog 'interop-ready'

if ($script:InteropReady) {
    [TranslateNames.Native]::EnableDpiAwareness()
} else {
    try {
        if ([System.Environment]::OSVersion.Version.Major -ge 10) {
            [System.Windows.Forms.Application]::SetHighDpiMode([System.Windows.Forms.HighDpiMode]::SystemAware)
        }
    } catch { }
}
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)
try {
    [System.Windows.Forms.Application]::SetUnhandledExceptionMode(
        [System.Windows.Forms.UnhandledExceptionMode]::CatchException)
} catch { }

# The process is system-DPI-aware, so at 125/150/200% scaling the font renders
# larger while every hard-coded pixel size below stays at 96-DPI values. That
# clipped label and button captions (20px boxes holding 26px text). Measure the
# real DPI once and scale all fixed metrics through Scale-Px.
$script:DpiScale = 1.0
try {
    $screenGraphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
    try {
        if ($screenGraphics.DpiY -gt 0) {
            $script:DpiScale = [Math]::Round($screenGraphics.DpiY / 96.0, 2)
        }
    } finally {
        $screenGraphics.Dispose()
    }
} catch { }
if ($script:DpiScale -lt 1.0) { $script:DpiScale = 1.0 }
if ($env:TRANSLATENAMES_DPI_SCALE) {
    # Test hook: simulate another display scaling without changing Windows.
    $forcedScale = 0.0
    if ([double]::TryParse($env:TRANSLATENAMES_DPI_SCALE, [ref]$forcedScale) -and $forcedScale -ge 1.0) {
        $script:DpiScale = [Math]::Round($forcedScale, 2)
    }
}

function Scale-Px {
    param([double]$Value)
    return [int][Math]::Round($Value * $script:DpiScale)
}

#endregion

#region ---------------------------------------------------------- Theme

function Test-DarkMode {
    if ($env:TRANSLATENAMES_FORCE_DARK) { return $true }
    if ($env:TRANSLATENAMES_FORCE_LIGHT) { return $false }
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
        return ((Get-ItemProperty -LiteralPath $key -Name 'AppsUseLightTheme' -ErrorAction Stop).AppsUseLightTheme -eq 0)
    } catch {
        return $false
    }
}

$script:IsDark = Test-DarkMode

function New-Rgb { param([int]$R, [int]$G, [int]$B) [System.Drawing.Color]::FromArgb($R, $G, $B) }

$script:Theme = if ($script:IsDark) {
    @{
        Background     = New-Rgb 23 24 27
        Surface        = New-Rgb 32 34 38
        Foreground     = New-Rgb 230 232 235
        Subtle         = New-Rgb 155 161 168
        Border         = New-Rgb 52 55 61
        ControlBack    = New-Rgb 32 34 38
        ControlFore    = New-Rgb 230 232 235
        InputBorder    = New-Rgb 60 64 71
        HeaderBack     = New-Rgb 38 40 45
        HeaderLine     = New-Rgb 52 55 61
        HoverSurface   = New-Rgb 45 48 54
        PressedSurface = New-Rgb 54 58 65
        UnchangedBg    = New-Rgb 58 47 34
        UnchangedFg    = New-Rgb 240 196 138
        SuccessBg      = New-Rgb 30 58 39
        SuccessFg      = New-Rgb 140 224 163
        ErrorBg        = New-Rgb 65 33 36
        ErrorFg        = New-Rgb 255 158 158
        ConflictBg     = New-Rgb 61 52 24
        ConflictFg     = New-Rgb 255 214 107
        EditedBg       = New-Rgb 30 47 72
        EditedFg       = New-Rgb 169 200 255
    }
} else {
    @{
        Background     = New-Rgb 245 246 248
        Surface        = [System.Drawing.Color]::White
        Foreground     = New-Rgb 31 35 40
        Subtle         = New-Rgb 102 112 133
        Border         = New-Rgb 216 220 226
        ControlBack    = [System.Drawing.Color]::White
        ControlFore    = New-Rgb 31 35 40
        InputBorder    = New-Rgb 201 206 214
        HeaderBack     = New-Rgb 240 242 245
        HeaderLine     = New-Rgb 216 220 226
        HoverSurface   = New-Rgb 234 237 241
        PressedSurface = New-Rgb 223 227 233
        UnchangedBg    = New-Rgb 255 246 229
        UnchangedFg    = New-Rgb 154 91 0
        SuccessBg      = New-Rgb 231 246 236
        SuccessFg      = New-Rgb 20 114 47
        ErrorBg        = New-Rgb 253 236 236
        ErrorFg        = New-Rgb 180 35 24
        ConflictBg     = New-Rgb 255 247 214
        ConflictFg     = New-Rgb 138 97 0
        EditedBg       = New-Rgb 232 241 255
        EditedFg       = New-Rgb 29 79 191
    }
}

$script:AccentPrimary = if ($script:IsDark) { New-Rgb 59 130 246 } else { New-Rgb 37 99 235 }
$script:AccentApply   = if ($script:IsDark) { New-Rgb 34 156 78 }  else { New-Rgb 21 128 61 }
$script:AccentUndo    = if ($script:IsDark) { New-Rgb 220 68 68 }  else { New-Rgb 200 40 40 }
$script:AccentNeutral = $script:Theme.Surface

#endregion

#region ---------------------------------------------------------- Language data

# Codes accepted by the Google endpoint. DeepL uses a subset, mapped below.
$script:LangMap = [ordered]@{
    'Auto-Detect'           = 'auto'
    'Afrikaans'             = 'af'
    'Albanian'              = 'sq'
    'Amharic'               = 'am'
    'Arabic'                = 'ar'
    'Armenian'              = 'hy'
    'Assamese'              = 'as'
    'Aymara'                = 'ay'
    'Azerbaijani'           = 'az'
    'Bambara'               = 'bm'
    'Basque'                = 'eu'
    'Belarusian'            = 'be'
    'Bengali'               = 'bn'
    'Bhojpuri'              = 'bho'
    'Bosnian'               = 'bs'
    'Bulgarian'             = 'bg'
    'Catalan'               = 'ca'
    'Cebuano'               = 'ceb'
    'Chichewa'              = 'ny'
    'Chinese (Simplified)'  = 'zh-CN'
    'Chinese (Traditional)' = 'zh-TW'
    'Corsican'              = 'co'
    'Croatian'              = 'hr'
    'Czech'                 = 'cs'
    'Danish'                = 'da'
    'Dhivehi'               = 'dv'
    'Dogri'                 = 'doi'
    'Dutch'                 = 'nl'
    'English'               = 'en'
    'Esperanto'             = 'eo'
    'Estonian'              = 'et'
    'Ewe'                   = 'ee'
    'Filipino'              = 'tl'
    'Finnish'               = 'fi'
    'French'                = 'fr'
    'Frisian'               = 'fy'
    'Galician'              = 'gl'
    'Georgian'              = 'ka'
    'German'                = 'de'
    'Greek'                 = 'el'
    'Guarani'               = 'gn'
    'Gujarati'              = 'gu'
    'Haitian Creole'        = 'ht'
    'Hausa'                 = 'ha'
    'Hawaiian'              = 'haw'
    'Hebrew'                = 'iw'
    'Hindi'                 = 'hi'
    'Hmong'                 = 'hmn'
    'Hungarian'             = 'hu'
    'Icelandic'             = 'is'
    'Igbo'                  = 'ig'
    'Ilocano'               = 'ilo'
    'Indonesian'            = 'id'
    'Irish'                 = 'ga'
    'Italian'               = 'it'
    'Japanese'              = 'ja'
    'Javanese'              = 'jv'
    'Kannada'               = 'kn'
    'Kazakh'                = 'kk'
    'Khmer'                 = 'km'
    'Kinyarwanda'           = 'rw'
    'Konkani'               = 'gom'
    'Korean'                = 'ko'
    'Krio'                  = 'kri'
    'Kurdish (Sorani)'      = 'ckb'
    'Kyrgyz'                = 'ky'
    'Lao'                   = 'lo'
    'Latin'                 = 'la'
    'Latvian'               = 'lv'
    'Lingala'               = 'ln'
    'Lithuanian'            = 'lt'
    'Luganda'               = 'lg'
    'Luxembourgish'         = 'lb'
    'Macedonian'            = 'mk'
    'Maithili'              = 'mai'
    'Malagasy'              = 'mg'
    'Malay'                 = 'ms'
    'Malayalam'             = 'ml'
    'Maltese'               = 'mt'
    'Maori'                 = 'mi'
    'Marathi'               = 'mr'
    'Meiteilon (Manipuri)'  = 'mni-Mtei'
    'Mizo'                  = 'lus'
    'Mongolian'             = 'mn'
    'Myanmar (Burmese)'     = 'my'
    'Nepali'                = 'ne'
    'Norwegian'             = 'no'
    'Odia (Oriya)'          = 'or'
    'Oromo'                 = 'om'
    'Pashto'                = 'ps'
    'Persian'               = 'fa'
    'Polish'                = 'pl'
    'Portuguese'            = 'pt'
    'Punjabi'               = 'pa'
    'Quechua'               = 'qu'
    'Romanian'              = 'ro'
    'Russian'               = 'ru'
    'Samoan'                = 'sm'
    'Sanskrit'              = 'sa'
    'Scots Gaelic'          = 'gd'
    'Sepedi'                = 'nso'
    'Serbian'               = 'sr'
    'Sesotho'               = 'st'
    'Shona'                 = 'sn'
    'Sindhi'                = 'sd'
    'Sinhala'               = 'si'
    'Slovak'                = 'sk'
    'Slovenian'             = 'sl'
    'Somali'                = 'so'
    'Spanish'               = 'es'
    'Sundanese'             = 'su'
    'Swahili'               = 'sw'
    'Swedish'               = 'sv'
    'Tajik'                 = 'tg'
    'Tamil'                 = 'ta'
    'Tatar'                 = 'tt'
    'Telugu'                = 'te'
    'Thai'                  = 'th'
    'Tigrinya'              = 'ti'
    'Tsonga'                = 'ts'
    'Turkish'               = 'tr'
    'Turkmen'               = 'tk'
    'Twi'                   = 'ak'
    'Uyghur'                = 'ug'
    'Ukrainian'             = 'uk'
    'Urdu'                  = 'ur'
    'Uzbek'                 = 'uz'
    'Vietnamese'            = 'vi'
    'Welsh'                 = 'cy'
    'Xhosa'                 = 'xh'
    'Yiddish'               = 'yi'
    'Yoruba'                = 'yo'
    'Zulu'                  = 'zu'
}

$script:CodeToName = @{}
foreach ($entry in $script:LangMap.GetEnumerator()) {
    if (-not $script:CodeToName.ContainsKey($entry.Value)) { $script:CodeToName[$entry.Value] = $entry.Key }
}

$script:CaseModes = @('As returned', 'Title Case', 'Sentence case', 'lower case', 'UPPER CASE')

#endregion

#region ---------------------------------------------------------- Settings and cache

$script:SettingsPath    = Join-Path $script:DataDir 'settings.json'
$script:CachePath       = Join-Path $script:DataDir 'cache.json'
$script:JournalPath     = Join-Path $script:DataDir 'undo-journal.jsonl'
$script:GlossaryPath    = Join-Path $script:DataDir 'glossary.csv'
$script:MaxCacheEntries = 20000

function Initialize-DataDir {
    if (-not (Test-Path -LiteralPath $script:DataDir)) {
        $null = New-Item -ItemType Directory -Path $script:DataDir -Force
    }
}

# Write through a temp file so a crash never leaves a half-written JSON file.
function Set-ContentAtomic {
    param([string]$Path, [string]$Content)
    $directory = [System.IO.Path]::GetDirectoryName($Path)
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        $null = New-Item -ItemType Directory -Path $directory -Force
    }
    $temp = '{0}.{1}.tmp' -f $Path, [System.IO.Path]::GetRandomFileName()
    try {
        [System.IO.File]::WriteAllText($temp, $Content, (New-Object System.Text.UTF8Encoding($false)))
        Move-Item -LiteralPath $temp -Destination $Path -Force
    } finally {
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
    }
}

$script:DefaultSkipFolders = 'node_modules;.git;.svn;.hg;$RECYCLE.BIN;System Volume Information'

$script:DefaultSettings = [ordered]@{
    SettingsVersion   = 2
    SourceLanguage    = 'Auto-Detect'
    TargetLanguage    = 'English'
    Provider          = 'Google'
    CaseMode          = 'As returned'
    Template          = '{translated}'
    ExcludePattern    = ''
    ExcludeFolders    = $script:DefaultSkipFolders
    SkipExtensions    = ''
    DelayMs           = 200
    MaxNameLength     = 120
    MaxDepth          = 0
    IncludeFiles      = $true
    IncludeFolders    = $true
    Recurse           = $true
    IncludeHidden     = $false
    SkipIfTargetLang  = $true
    HideUnchanged     = $false
    WriteCsvLog       = $true
    ProtectTags       = $true
    AutoSuffix        = $true
    BatchRequests     = $true
    Offline           = $false
    GlossaryFile      = ''
    LastFolder        = ''
    RecentFolders     = @()
    ColumnWidths      = @()
    WindowWidth       = 960
    WindowHeight      = 780
}

function Import-Settings {
    $settings = @{}
    foreach ($key in $script:DefaultSettings.Keys) { $settings[$key] = $script:DefaultSettings[$key] }
    try {
        if (Test-Path -LiteralPath $script:SettingsPath) {
            $saved = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($key in @($settings.Keys)) {
                $property = $saved.PSObject.Properties[$key]
                if ($property -and $null -ne $property.Value) { $settings[$key] = $property.Value }
            }
        }
    } catch {
        Write-Warning "Could not read settings, using defaults: $($_.Exception.Message)"
    }
    # Guard against values a future/older version might have written.
    if ([int]$settings.MaxDepth -lt 0) { $settings.MaxDepth = 0 }
    if ([int]$settings.MaxNameLength -lt 20) { $settings.MaxNameLength = 20 }
    if ([int]$settings.MaxNameLength -gt 240) { $settings.MaxNameLength = 240 }
    if ([int]$settings.WindowWidth -lt 640) { $settings.WindowWidth = 960 }
    if ([int]$settings.WindowHeight -lt 480) { $settings.WindowHeight = 780 }
    if ([int]$settings.DelayMs -lt 0) { $settings.DelayMs = 0 }
    return $settings
}

function Export-Settings {
    param($Settings)
    try {
        Initialize-DataDir
        $Settings['SettingsVersion'] = 2
        Set-ContentAtomic -Path $script:SettingsPath -Content ($Settings | ConvertTo-Json -Depth 4)
    } catch {
        Write-Warning "Could not save settings: $($_.Exception.Message)"
    }
}

function Import-TranslationCache {
    $cache = [hashtable]::Synchronized(@{})
    try {
        if (Test-Path -LiteralPath $script:CachePath) {
            $raw = Get-Content -LiteralPath $script:CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($property in $raw.PSObject.Properties) {
                $cache[$property.Name] = [pscustomobject]@{
                    Text     = [string]$property.Value.t
                    Detected = [string]$property.Value.d
                }
            }
        }
    } catch {
        Write-Warning "Could not read translation cache: $($_.Exception.Message)"
    }
    return $cache
}

# Reading the cache is the single most expensive thing at startup once it is
# full (20 000 entries is a 1.2 MB JSON parse, about 0.4 s), and a window that
# is only being looked at does not need it. It is loaded when a scan starts.
function Initialize-TranslationCache {
    if ($script:CacheLoaded) { return }
    $script:Cache             = Import-TranslationCache
    $script:CacheLoaded       = $true
    $script:CacheLoadedCount  = $script:Cache.Count
}

# Nothing new translated means nothing to write: rebuilding a 20 000-entry JSON
# on the way out is otherwise paid on every close.
function Save-TranslationCacheIfChanged {
    if (-not $script:CacheLoaded -or -not $script:Cache) { return }
    if ($script:Cache.Count -eq $script:CacheLoadedCount) { return }
    Export-TranslationCache -Cache $script:Cache
    $script:CacheLoadedCount = $script:Cache.Count
}

function Export-TranslationCache {
    param($Cache)
    try {
        if (-not $Cache -or $Cache.Count -eq 0) { return }
        Initialize-DataDir
        # OrderedDictionary with ordinal keys: [ordered]@{} uses the culture
        # comparer and would merge "cafe" / NFD and case-different entries.
        $snapshot = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::Ordinal)
        $count = 0
        foreach ($key in @($Cache.Keys)) {
            if ($count -ge $script:MaxCacheEntries) { break }
            $value = $Cache[$key]
            $snapshot[$key] = @{ t = $value.Text; d = $value.Detected }
            $count++
        }
        Set-ContentAtomic -Path $script:CachePath -Content ($snapshot | ConvertTo-Json -Depth 4 -Compress)
    } catch {
        Write-Warning "Could not save translation cache: $($_.Exception.Message)"
    }
}

# Glossary file helpers. The reader stays forgiving (comma, semicolon or tab;
# optional header; # comments; optional CaseSensitive column) and understands
# quoted fields, so the in-app editor can save phrases that contain commas,
# semicolons or quotes without breaking the file. The same helpers are the
# single source of truth for reading and writing the glossary.
function Get-GlossaryDelimiter {
    param([string]$Line)
    if ([string]::IsNullOrEmpty($Line)) { return ',' }
    $inQuotes = $false
    $hasTab = $false
    $hasSemi = $false
    foreach ($ch in $Line.ToCharArray()) {
        if ($ch -eq '"') { $inQuotes = -not $inQuotes; continue }
        if ($inQuotes) { continue }
        if ($ch -eq "`t") { $hasTab = $true }
        elseif ($ch -eq ';') { $hasSemi = $true }
    }
    if ($hasTab) { return "`t" }
    if ($hasSemi) { return ';' }
    return ','
}

function Split-GlossaryFields {
    param([string]$Line, [char]$Delimiter = ',')
    $fields = New-Object System.Collections.Generic.List[string]
    $current = New-Object System.Text.StringBuilder
    $inQuotes = $false
    $index = 0
    while ($index -lt $Line.Length) {
        $ch = $Line[$index]
        if ($inQuotes) {
            if ($ch -eq '"') {
                if ($index + 1 -lt $Line.Length -and $Line[$index + 1] -eq '"') {
                    [void]$current.Append('"')
                    $index += 2
                    continue
                }
                $inQuotes = $false
                $index++
                continue
            }
            [void]$current.Append($ch)
            $index++
            continue
        }
        if ($ch -eq '"' -and $current.ToString().Trim().Length -eq 0) {
            [void]$current.Clear()
            $inQuotes = $true
            $index++
            continue
        }
        if ($ch -eq $Delimiter) {
            $fields.Add($current.ToString())
            [void]$current.Clear()
            $index++
            continue
        }
        [void]$current.Append($ch)
        $index++
    }
    $fields.Add($current.ToString())
    return $fields.ToArray()
}

function Format-GlossaryField {
    param([string]$Value)
    $text = if ($null -eq $Value) { '' } else { [string]$Value }
    $needsQuotes = ($text -match '[\",;\t\r\n]') -or $text.StartsWith('#') -or $text.StartsWith(' ')
    if ($needsQuotes) { return '"' + $text.Replace('"', '""') + '"' }
    return $text
}

function ConvertTo-GlossaryCsvLine {
    param([string]$Source, [string]$Target, [bool]$CaseSensitive = $false)
    $flag = if ($CaseSensitive) { 'true' } else { 'false' }
    $left = Format-GlossaryField -Value ([string]$Source).Trim()
    $right = Format-GlossaryField -Value ([string]$Target).Trim()
    return ($left + ',' + $right + ',' + $flag)
}

function Get-GlossaryTemplateLines {
    return @(
        '# Laxi''s Filenames Translator glossary'
        '#'
        '# One term per line:  Source,Target[,CaseSensitive]'
        '#   Source         text as it appears in the original name (a translated segment or a whole base)'
        '#   Target         replacement text'
        '#   CaseSensitive  optional: 1/true/yes to match case exactly'
        '#'
        '# Lines beginning with # are comments and are ignored.'
        '# An exact match wins; other terms are substituted in the translated text.'
        '# The file is reloaded before every preview. Help explains more.'
        ''
        '# Examples (remove the leading # to use):'
        '# One Piece,One Piece,false'
        '# Nakama,Crewmate,false'
        '# Senpai,Senpai,true'
    )
}

# Leading comments and blank lines from an existing glossary, kept when the
# editor rewrites the term lines.
function Get-GlossaryPreamble {
    param([string]$Path)
    $lines = New-Object System.Collections.Generic.List[string]
    try {
        if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return $lines.ToArray() }
        foreach ($line in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)) {
            $trimmed = $line.Trim()
            if ($trimmed.StartsWith('#')) { $lines.Add($line); continue }
            if ([string]::IsNullOrWhiteSpace($trimmed)) { $lines.Add($line); continue }
            break
        }
    } catch { }
    return $lines.ToArray()
}

function Save-GlossaryTerms {
    param([string]$Path, [object[]]$Terms, [string[]]$Preamble)
    $lines = New-Object System.Collections.Generic.List[string]
    if ($Preamble -and @($Preamble).Count -gt 0) {
        foreach ($line in @($Preamble)) { $lines.Add([string]$line) }
    } else {
        foreach ($line in @(Get-GlossaryTemplateLines)) { $lines.Add([string]$line) }
    }
    if ($lines.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($lines[$lines.Count - 1])) { $lines.Add('') }
    foreach ($term in @($Terms)) {
        if (-not $term) { continue }
        $source = ([string]$term.Source).Trim()
        $target = ([string]$term.Target).Trim()
        if ([string]::IsNullOrEmpty($source) -or [string]::IsNullOrEmpty($target)) { continue }
        $lines.Add((ConvertTo-GlossaryCsvLine -Source $source -Target $target -CaseSensitive ([bool]$term.CaseSensitive)))
    }
    Set-ContentAtomic -Path $Path -Content (($lines -join "`r`n") + "`r`n")
}

# Add or update one term in an array of term objects. Source matching ignores
# case so "One Piece" and "one piece" cannot both claim the exact-match slot.
function Merge-GlossaryTerm {
    param([object[]]$Terms, [string]$Source, [string]$Target, [bool]$CaseSensitive = $false)
    $cleanSource = ([string]$Source).Trim()
    $cleanTarget = ([string]$Target).Trim()
    if ([string]::IsNullOrEmpty($cleanSource) -or [string]::IsNullOrEmpty($cleanTarget)) { return $Terms }
    $list = New-Object System.Collections.Generic.List[object]
    $updated = $false
    foreach ($term in @($Terms)) {
        if (-not $term) { continue }
        if ([string]::Equals(([string]$term.Source).Trim(), $cleanSource, [StringComparison]::OrdinalIgnoreCase)) {
            $list.Add([pscustomobject]@{ Source = $cleanSource; Target = $cleanTarget; CaseSensitive = [bool]$CaseSensitive })
            $updated = $true
        } else {
            $list.Add($term)
        }
    }
    if (-not $updated) {
        $list.Add([pscustomobject]@{ Source = $cleanSource; Target = $cleanTarget; CaseSensitive = [bool]$CaseSensitive })
    }
    return $list.ToArray()
}

# Glossary: a plain CSV the user can edit in Excel or through the in-app editor.
function Import-Glossary {
    param([string]$Path = $script:GlossaryPath)
    $terms = New-Object System.Collections.Generic.List[object]
    try {
        if ([string]::IsNullOrWhiteSpace($Path)) { return $terms.ToArray() }
        if (-not (Test-Path -LiteralPath $Path)) {
            Initialize-DataDir
            $templateText = (@(Get-GlossaryTemplateLines) -join "`r`n") + "`r`n"
            Set-ContentAtomic -Path $Path -Content $templateText
            return $terms.ToArray()
        }
        $lineNumber = 0
        $firstTerm = $true
        foreach ($line in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)) {
            $lineNumber++
            $trimmed = $line.Trim()
            if ([string]::IsNullOrWhiteSpace($trimmed) -or $trimmed.StartsWith('#')) { continue }
            $delimiter = Get-GlossaryDelimiter -Line $line
            $fields = @(Split-GlossaryFields -Line $line -Delimiter ([char]$delimiter))
            if ($fields.Count -lt 2) { continue }
            $source = $fields[0].Trim()
            $target = $fields[1].Trim()
            # The header row may follow comment lines, so check the first real
            # row rather than physical line 1.
            if ($firstTerm -and ($source -match '^(?i)source$' -or $target -match '^(?i)target$|^(?i)to$')) { continue }
            $firstTerm = $false
            if ([string]::IsNullOrEmpty($source)) { continue }
            $caseSensitive = $false
            if ($fields.Count -ge 3) { $caseSensitive = ($fields[2].Trim() -match '^(?i:1|true|yes)$') }
            $terms.Add([pscustomobject]@{
                Source        = $source
                Target        = $target
                CaseSensitive = [bool]$caseSensitive
            })
        }
    } catch {
        Write-Warning "Could not read the glossary: $($_.Exception.Message)"
    }
    return $terms.ToArray()
}

# --- Undo journal (JSONL, append-only, crash-safe) --------------------------
# A rename record is appended BEFORE the move happens. A crash in between
# leaves an intent record whose reverse path simply does not exist yet, which
# undo reports and skips; a crash after the move always has a record.

function Add-JournalRecord {
    param([hashtable]$Record)
    try {
        Initialize-DataDir
        $json = $Record | ConvertTo-Json -Depth 4 -Compress
        [System.IO.File]::AppendAllText($script:JournalPath, $json + "`n", (New-Object System.Text.UTF8Encoding($false)))
        return $true
    } catch {
        Write-Warning "Could not write the undo journal: $($_.Exception.Message)"
        return $false
    }
}

function Get-JournalRecords {
    $records = New-Object System.Collections.Generic.List[object]
    try {
        if (-not (Test-Path -LiteralPath $script:JournalPath)) { return $records.ToArray() }
        foreach ($line in [System.IO.File]::ReadAllLines($script:JournalPath, [System.Text.Encoding]::UTF8)) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            try { $record = $line | ConvertFrom-Json } catch { continue }
            if ($record -and $record.PSObject.Properties['op']) { $records.Add($record) }
        }
    } catch { }
    return $records.ToArray()
}

# Pending renames grouped by apply batch, oldest batch first. A rename whose
# id was marked undone/cancelled is dropped, so partial undos stay precise.
function Get-PendingJournalBatches {
    param([object[]]$Records)

    $cancelled = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $undone    = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($record in $Records) {
        $id = [string]$record.id
        if ([string]::IsNullOrEmpty($id)) { continue }
        if ($record.op -eq 'undo')   { [void]$undone.Add($id) }
        if ($record.op -eq 'cancel') { [void]$cancelled.Add($id) }
    }

    $batchOrder = New-Object System.Collections.Generic.List[string]
    $batchEntries = @{}
    foreach ($record in $Records) {
        if ($record.op -ne 'rename') { continue }
        $id = [string]$record.id
        if ([string]::IsNullOrEmpty($id) -or $cancelled.Contains($id) -or $undone.Contains($id)) { continue }
        $batch = [string]$record.batch
        if ([string]::IsNullOrEmpty($batch)) { $batch = 'legacy' }
        if (-not $batchEntries.ContainsKey($batch)) {
            $batchEntries[$batch] = New-Object System.Collections.Generic.List[object]
            $batchOrder.Add($batch)
        }
        $batchEntries[$batch].Add([pscustomobject]@{
            Id           = $id
            BatchId      = $batch
            Directory    = [string]$record.dir
            OriginalLeaf = [string]$record.from
            NewLeaf      = [string]$record.to
            IsContainer  = [bool]$record.folder
            Timestamp    = [string]$record.ts
            Row          = $null
        })
    }

    $batches = New-Object System.Collections.Generic.List[object]
    foreach ($batch in $batchOrder) {
        $entries = $batchEntries[$batch]
        $batches.Add([pscustomobject]@{
            BatchId   = $batch
            Timestamp = if ($entries.Count -gt 0) { $entries[0].Timestamp } else { '' }
            Entries   = $entries
        })
    }
    return $batches.ToArray()
}

# Rewrite the journal keeping only still-pending renames (bounded growth).
function Compress-Journal {
    try {
        $records = Get-JournalRecords
        $batches = Get-PendingJournalBatches -Records $records
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($batch in $batches) {
            foreach ($entry in $batch.Entries) {
                $lines.Add((@{
                    op     = 'rename'
                    id     = $entry.Id
                    batch  = $entry.BatchId
                    dir    = $entry.Directory
                    from   = $entry.OriginalLeaf
                    to     = $entry.NewLeaf
                    folder = $entry.IsContainer
                    ts     = $entry.Timestamp
                } | ConvertTo-Json -Compress))
            }
        }
        if ($lines.Count -eq 0) {
            if (Test-Path -LiteralPath $script:JournalPath) { Remove-Item -LiteralPath $script:JournalPath -Force -ErrorAction SilentlyContinue }
            return
        }
        Set-ContentAtomic -Path $script:JournalPath -Content (($lines -join "`n") + "`n")
    } catch {
        Write-Warning "Could not compress the undo journal: $($_.Exception.Message)"
    }
}

#endregion

#region ---------------------------------------------------------- Shared helpers
# Defined as source text so the background runspace can dot-source the exact
# same implementations the UI thread uses. One definition, no drift.

$script:HelperSource = @'
function Get-PathDepth {
    param([string]$Path)
    return ($Path -split '[\\/]').Count
}

# Prefix paths that are close to MAX_PATH so the Win32 long-path form is used.
function ConvertTo-ExtendedPath {
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) { return $Path }
    if ($Path.Length -lt 248) { return $Path }
    if ($Path.StartsWith('\\?\')) { return $Path }
    if ($Path.StartsWith('\\'))   { return '\\?\UNC\' + $Path.Substring(2) }
    if ($Path -match '^[A-Za-z]:\\') { return '\\?\' + $Path }
    return $Path
}

# Existence check for the planner: System.IO is roughly an order of magnitude
# cheaper than the Test-Path cmdlet, which matters when every row of a large
# queue checks its target path.
function Test-PathExists {
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) { return $false }
    try {
        if ([System.IO.Directory]::Exists($Path)) { return $true }
        return [System.IO.File]::Exists($Path)
    } catch { return $false }
}

function Get-SafeFileName {
    param(
        [string]$Name,
        [int]$MaxLength = 120
    )

    if ([string]::IsNullOrWhiteSpace($Name)) { return '' }

    $reserved = @(
        'CON','PRN','AUX','NUL',
        'COM1','COM2','COM3','COM4','COM5','COM6','COM7','COM8','COM9',
        'LPT1','LPT2','LPT3','LPT4','LPT5','LPT6','LPT7','LPT8','LPT9'
    )

    # Union of the platform set and the fixed Windows set, so behaviour does not
    # depend on which host the script happens to be running under.
    $invalid = [System.IO.Path]::GetInvalidFileNameChars() +
               [char[]]('<', '>', ':', '"', '/', '\', '|', '?', '*')
    $builder = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) {
        if (($invalid -contains $ch) -or ([int]$ch -lt 32)) {
            [void]$builder.Append('_')
        } else {
            [void]$builder.Append($ch)
        }
    }

    $clean = $builder.ToString()
    $clean = [regex]::Replace($clean, '\s+', ' ')
    $clean = [regex]::Replace($clean, '_{2,}', '_')
    $clean = $clean.Trim().Trim('_').Trim()

    if ($MaxLength -gt 0 -and $clean.Length -gt $MaxLength) {
        $clean = Get-SafeTruncate -Text $clean -MaxLength $MaxLength
    }

    # Windows silently strips trailing dots and spaces, which turns a rename
    # into a surprise. Strip them here so the preview shows the truth.
    $clean = $clean.TrimEnd('.', ' ')

    if ([string]::IsNullOrWhiteSpace($clean)) { return '' }

    $stem = $clean
    $dot = $clean.IndexOf('.')
    if ($dot -gt 0) { $stem = $clean.Substring(0, $dot) }
    if ($reserved -contains $stem.ToUpperInvariant()) { $clean = '_' + $clean }

    return $clean
}

function Convert-NameCase {
    param([string]$Text, [string]$Mode)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $textInfo = [System.Globalization.CultureInfo]::InvariantCulture.TextInfo
    switch ($Mode) {
        'Title Case'    { return $textInfo.ToTitleCase($Text.ToLowerInvariant()) }
        'Sentence case' {
            $lower = $Text.ToLowerInvariant()
            return $lower.Substring(0, 1).ToUpperInvariant() + $lower.Substring(1)
        }
        'lower case'    { return $Text.ToLowerInvariant() }
        'UPPER CASE'    { return $Text.ToUpperInvariant() }
        default         { return $Text }
    }
}

# A name that is already in the target language still obeys an explicit
# capitalisation choice; "As returned" (or a mode that changes nothing) leaves
# it alone. Returns '' when the name should stay exactly as it is.
function Get-RecasedName {
    param([string]$Base, [string]$Mode, [int]$MaxLength)
    if ([string]::IsNullOrEmpty($Base)) { return '' }
    $cased = Get-SafeFileName -Name (Convert-NameCase -Text $Base -Mode $Mode) -MaxLength $MaxLength
    if ([string]::IsNullOrWhiteSpace($cased) -or $cased -ceq $Base) { return '' }
    return $cased
}

function Expand-NameTemplate {
    param(
        [string]$Template,
        [string]$Translated,
        [string]$Original,
        [string]$Lang
    )
    if ([string]::IsNullOrWhiteSpace($Template)) { return $Translated }
    $out = $Template
    $out = $out.Replace('{translated}', $Translated)
    $out = $out.Replace('{original}', $Original)
    $out = $out.Replace('{lang}', $Lang)
    return $out
}

# Explain template problems before a scan starts instead of silently producing
# identical or literal names. Blank means "{translated}".
function Get-NameTemplateIssues {
    param([string]$Template)
    $issues = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Template)) { return $issues.ToArray() }
    if ($Template -notmatch '\{translated\}') {
        $issues.Add('it has no {translated} token, so every item would get the same base name')
    }
    $known = @('translated', 'original', 'lang')
    foreach ($match in [regex]::Matches($Template, '\{([A-Za-z]+)\}')) {
        $token = $match.Groups[1].Value.ToLowerInvariant()
        if ($known -notcontains $token) {
            $issues.Add(('unknown token ' + $match.Value + ' (known: {translated}, {original}, {lang})'))
        }
    }
    return $issues.ToArray()
}

function Split-EntryName {
    param([string]$Name, [bool]$IsContainer)
    if ($IsContainer) {
        return [pscustomobject]@{ Base = $Name; Extension = '' }
    }
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Name)
    $ext  = [System.IO.Path]::GetExtension($Name)
    # Dotfiles (".gitignore") have an empty stem; treat the whole thing as the name.
    if ([string]::IsNullOrEmpty($base)) { return [pscustomobject]@{ Base = $Name; Extension = '' } }
    return [pscustomobject]@{ Base = $base; Extension = $ext }
}

# Truncate without splitting a surrogate pair, which produces an invalid name.
function Get-SafeTruncate {
    param([string]$Text, [int]$MaxLength)
    if ([string]::IsNullOrEmpty($Text) -or $MaxLength -le 0 -or $Text.Length -le $MaxLength) { return $Text }
    $cut = $MaxLength
    if ($cut -gt 0 -and $cut -lt $Text.Length -and [char]::IsHighSurrogate($Text[$cut - 1])) { $cut-- }
    if ($cut -le 0) { return '' }
    return $Text.Substring(0, $cut)
}

# Root-relative path with a proper segment boundary, so C:\A never matches C:\AB.
function ConvertTo-RelativePath {
    param([string]$Path, [string]$Root)
    if ([string]::IsNullOrEmpty($Path) -or [string]::IsNullOrEmpty($Root)) { return $Path }
    $r = $Root.TrimEnd('\', '/')
    if ([string]::Equals($Path, $r, [StringComparison]::OrdinalIgnoreCase)) { return '.' }
    foreach ($sep in @('\', '/')) {
        if ($Path.Length -gt $r.Length -and $Path.StartsWith($r + $sep, [StringComparison]::OrdinalIgnoreCase)) {
            $rel = $Path.Substring($r.Length + 1)
            if ([string]::IsNullOrEmpty($rel)) { return '.' }
            return $rel
        }
    }
    return $Path
}

# Compact "where is this" form for the Location column when the queue came from
# several roots: the last two segments, so the column still fits and two roots
# with the same leaf name stay distinguishable.
function Get-ShortFolderPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return '.' }
    $trimmed = $Path.TrimEnd('\', '/')
    if ($trimmed -match '^[A-Za-z]:$') { return $trimmed }
    $parts = @($trimmed -split '[\\/]' | Where-Object { $_ })
    if ($parts.Count -le 2) { return $trimmed }
    return ('...' + '\' + ($parts[($parts.Count - 2)..($parts.Count - 1)] -join '\'))
}

function Test-GlobMatch {
    param([string]$Name, [string]$Pattern)
    if ([string]::IsNullOrWhiteSpace($Name) -or [string]::IsNullOrWhiteSpace($Pattern)) { return $false }
    try { return ($Name -like $Pattern) } catch { return $false }
}

# --- Provider response parsing (pure, so the self-test can feed fixtures) ----

function ConvertFrom-GoogleResponse {
    param($Response)
    $text = ''
    $detected = $null
    if ($null -ne $Response -and $Response.Count -ge 1) {
        $chunks = @($Response[0])
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($chunk in $chunks) {
            if ($null -eq $chunk) { continue }
            if ($chunk.Count -ge 1 -and $null -ne $chunk[0]) { $parts.Add([string]$chunk[0]) }
        }
        $text = -join $parts
    }
    if ($null -ne $Response -and $Response.Count -ge 3 -and $Response[2]) { $detected = [string]$Response[2] }
    return [pscustomobject]@{ Text = $text; Detected = $detected }
}

# Google batch endpoint (translate_a/t) answers each q with [translation, detected].
# A wrapper object avoids PowerShell unrolling a one-item result into a scalar.
function ConvertFrom-GoogleBatchResponse {
    param($Response)
    if ($null -eq $Response -or $Response -is [string]) { return $null }
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($entry in @($Response)) {
        if ($entry -is [string]) {
            $items.Add([pscustomobject]@{ Text = $entry; Detected = $null })
            continue
        }
        if ($entry -isnot [System.Array] -or $entry.Count -lt 1) { return $null }
        $text = if ($null -ne $entry[0]) { [string]$entry[0] } else { '' }
        $detected = $null
        if ($entry.Count -ge 2 -and $null -ne $entry[1]) { $detected = [string]$entry[1] }
        $items.Add([pscustomobject]@{ Text = $text; Detected = $detected })
    }
    return [pscustomobject]@{ Valid = $true; Items = $items.ToArray() }
}

# Split texts into batches that keep the GET URL short and the request count
# low. Each chunk is wrapped so a one-chunk or one-item result is never unrolled.
function Get-BatchTextChunks {
    param([string[]]$Texts, [int]$MaxItems = 24, [int]$MaxEncodedLength = 2500)
    if ($MaxItems -lt 1) { $MaxItems = 1 }
    if ($MaxEncodedLength -lt 64) { $MaxEncodedLength = 64 }
    $chunks = New-Object System.Collections.Generic.List[object]
    $current = New-Object System.Collections.Generic.List[string]
    $size = 0
    foreach ($text in @($Texts)) {
        if ([string]::IsNullOrEmpty($text)) { continue }
        $encoded = [uri]::EscapeDataString($text).Length + 3
        if ($current.Count -gt 0 -and ($current.Count -ge $MaxItems -or ($size + $encoded) -gt $MaxEncodedLength)) {
            $chunks.Add([pscustomobject]@{ Texts = $current.ToArray() })
            $current.Clear()
            $size = 0
        }
        $current.Add($text)
        $size += $encoded
    }
    if ($current.Count -gt 0) { $chunks.Add([pscustomobject]@{ Texts = $current.ToArray() }) }
    return $chunks.ToArray()
}

function ConvertFrom-DeepLResponse {
    param($Response)
    $text = ''
    $detected = $null
    if ($null -ne $Response -and $Response.PSObject.Properties['translations'] -and $Response.translations.Count -ge 1) {
        $first = $Response.translations[0]
        $text = [string]$first.text
        if ($first.PSObject.Properties['detected_source_language']) {
            $detected = ([string]$first.detected_source_language).ToLowerInvariant()
        }
    }
    return [pscustomobject]@{ Text = $text; Detected = $detected }
}

# DeepL language codes differ from Google in a few places. Regional variants
# are target-only: ZH-HANS/ZH-HANT and EN-US/PT-BR are targets, EN/PT/ZH are
# sources. Tagalog (tl) is not silently mapped to Indonesian (id): an
# unsupported language must fail clearly instead of translating the wrong one.
function ConvertTo-DeepLCode {
    param([string]$Code, [switch]$AsTarget)
    if ([string]::IsNullOrWhiteSpace($Code) -or $Code -eq 'auto') { return $null }
    $lower = $Code.ToLowerInvariant()
    if ($lower -eq 'iw') { $lower = 'he' }
    if ($lower -eq 'no') { $lower = 'nb' }
    if ($lower -eq 'zh-cn' -or $lower -eq 'zh-tw') {
        if ($AsTarget) {
            if ($lower -eq 'zh-cn') { return 'ZH-HANS' }
            return 'ZH-HANT'
        }
        return 'ZH'
    }
    if ($AsTarget) {
        if ($lower -eq 'en') { return 'EN-US' }
        if ($lower -eq 'pt') { return 'PT-BR' }
    }
    return $lower.ToUpperInvariant()
}

# HTTP statuses that will not fix themselves with retries.
function Get-ProviderFatalMessage {
    param([int]$Status)
    switch ($Status) {
        400 { return 'Provider rejected the request (HTTP 400). Check the source and target languages and the provider settings.' }
        401 { return 'Authentication failed (HTTP 401). Check the API key.' }
        403 { return 'Authentication failed (HTTP 403). Check the API key.' }
        404 { return 'Provider endpoint not found (HTTP 404). Check the provider settings.' }
        422 { return 'Provider rejected the request (HTTP 422). Check the source and target languages and the provider settings.' }
        456 { return 'Translation quota exceeded (HTTP 456). Check the provider plan or switch provider.' }
    }
    return ''
}

# Swap source and target. Auto-Detect has no language code to swap into the
# target slot, so the last explicit source is used as the new target instead.
function Get-SwappedLanguages {
    param([string]$Source, [string]$Target, [string]$FallbackSource = '')
    if ([string]::IsNullOrWhiteSpace($Target) -or $Target -eq 'Auto-Detect') {
        return [pscustomobject]@{ Ok = $false; Source = $Source; Target = $Target; Message = 'Pick a real target language before swapping.' }
    }
    if ([string]::IsNullOrWhiteSpace($Source) -or $Source -eq 'Auto-Detect') {
        $candidate = [string]$FallbackSource
        if ([string]::IsNullOrWhiteSpace($candidate) -or $candidate -eq 'Auto-Detect') {
            return [pscustomobject]@{ Ok = $false; Source = $Source; Target = $Target; Message = 'Pick a source language first, then Swap can trade it with the target.' }
        }
        if ($candidate -ieq $Target) {
            return [pscustomobject]@{ Ok = $false; Source = $Source; Target = $Target; Message = 'Pick a source language different from the target, then swap.' }
        }
        return [pscustomobject]@{ Ok = $true; Source = $Target; Target = $candidate; Message = '' }
    }
    if ($Source -ieq $Target) {
        return [pscustomobject]@{ Ok = $false; Source = $Source; Target = $Target; Message = 'Source and target are already the same language.' }
    }
    return [pscustomobject]@{ Ok = $true; Source = $Target; Target = $Source; Message = '' }
}

# --- Name segmentation -------------------------------------------------------

# Release-name tags that must survive translation untouched. The bracket rules
# come first so "[Group] 1080p" is captured as a whole.
function Get-ProtectedTagPattern {
    $parts = @(
        '\[[^\]]{0,120}\]'
        '\{[^}]{0,120}\}'
        '\((?:\d{3,4}p|\d{3,4}x\d{3,4}|\d{4}|[A-Z]{2,6})\)'
        '\bS\d{1,2}(?:E\d{1,4})?\b'
        '\bE(?:P)?\d{1,4}\b'
        '\b\d{1,3}x\d{1,3}\b'
        '\b(?:EP|Episode|Vol|Volume|Part|Pt|Season|Disc|CD)\.?\s*\d{1,3}\b'
        '\u7b2c\s*\d{1,4}\s*[\u8bdd\u8a71\u96c6\u5b63\u90e8\u7ae0\u5377]'
        '\b(?:2160p|1080p|720p|480p|360p|4K|8K|UHD|HDR10\+?|HDR|DV|DoVi|SDR)\b'
        '\bx26[45]\b'
        '\bh26[45]\b'
        '\b(?:HEVC|AVC|AV1|VP9)\b'
        '\b(?:10|8|12)bit\b'
        '\b\d{1,2}\s?bits?\b'
        '\b(?:BDRip|BluRay|BDRemux|REMUX|WEBRip|WEB-DL|WEBDL|HDTV|DVDRip|HDRip|DVD|AMZN|NF|DSNP|HMAX|ATVP)\b'
        '\b(?:AAC|AC3|EAC3|DTS(?:-HD)?|TrueHD|FLAC|Atmos|MP3|OPUS)\b'
        '\bDDP?\d?\.?\d?\b'
        '\b(?:PROPER|REPACK|EXTENDED|UNCUT|MULTi|DUAL|SUB|DUB)\b'
    )
    return '(?<protect>' + ($parts -join '|') + ')'
}

function Get-NameSegments {
    param([string]$Name, [bool]$ProtectTags = $true)
    $segments = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrEmpty($Name)) { return $segments.ToArray() }
    if (-not $ProtectTags) {
        $segments.Add([pscustomobject]@{ Text = $Name; Protected = $false })
        return $segments.ToArray()
    }

    $pattern = Get-ProtectedTagPattern
    $last = 0
    foreach ($match in [regex]::Matches($Name, $pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)) {
        if ($match.Length -le 0) { continue }
        if ($match.Index -gt $last) {
            $segments.Add([pscustomobject]@{ Text = $Name.Substring($last, $match.Index - $last); Protected = $false })
        }
        $segments.Add([pscustomobject]@{ Text = $match.Value; Protected = $true })
        $last = $match.Index + $match.Length
    }
    if ($last -lt $Name.Length) {
        $segments.Add([pscustomobject]@{ Text = $Name.Substring($last); Protected = $false })
    }
    if ($segments.Count -eq 0) {
        $segments.Add([pscustomobject]@{ Text = $Name; Protected = $false })
    }
    return $segments.ToArray()
}

# --- Glossary ----------------------------------------------------------------

function Find-GlossaryTerm {
    param([string]$Text, [object[]]$Glossary)
    if ([string]::IsNullOrEmpty($Text) -or -not $Glossary -or $Glossary.Count -eq 0) { return $null }
    foreach ($term in $Glossary) {
        $source = [string]$term.Source
        if ([string]::IsNullOrEmpty($source)) { continue }
        $comparison = if ($term.CaseSensitive) { [StringComparison]::Ordinal } else { [StringComparison]::OrdinalIgnoreCase }
        if ([string]::Equals($Text, $source, $comparison)) { return [string]$term.Target }
    }
    return $null
}

# Compiles the whole glossary into one expression, longest source first. Two
# problems disappear with a single pass: a short term can no longer swallow a
# longer one that starts with it ("Show" eating "Show Name"), and a replacement
# can no longer be replaced again by the term that follows it (Nakama ->
# Crewmate -> Shipmate). It is also one regex scan per name instead of one per
# term. Each alternative carries its own case flag, so a mixed glossary works.
function New-GlossaryPattern {
    param([object[]]$Glossary)
    $terms = @($Glossary | Where-Object {
        -not [string]::IsNullOrEmpty([string]$_.Source) -and
        -not [string]::IsNullOrEmpty([string]$_.Target)
    } | Sort-Object -Property @{ Expression = { ([string]$_.Source).Length } } -Descending)
    if ($terms.Count -eq 0) { return $null }

    $alternatives = New-Object System.Collections.Generic.List[string]
    $targets      = New-Object System.Collections.Generic.List[string]
    foreach ($term in $terms) {
        $escaped = [regex]::Escape([string]$term.Source)
        $scoped  = if ($term.CaseSensitive) { '(?-i:' + $escaped + ')' } else { '(?i:' + $escaped + ')' }
        # The outer group is what the evaluator reads to pick the right target.
        $alternatives.Add('(' + $scoped + ')')
        $targets.Add([string]$term.Target)
    }

    $targetArray = $targets.ToArray()
    # GetNewClosure: .NET calls the delegate from outside this function's scope,
    # so the targets have to travel with it.
    $evaluator = {
        param($match)
        for ($group = 1; $group -lt $match.Groups.Count; $group++) {
            if ($match.Groups[$group].Success) { return $targetArray[$group - 1] }
        }
        return $match.Value
    }.GetNewClosure()
    return [pscustomobject]@{
        Glossary  = $Glossary
        Regex     = New-Object System.Text.RegularExpressions.Regex(($alternatives -join '|'))
        Evaluator = $evaluator
    }
}

function Expand-Glossary {
    param([string]$Text, [object[]]$Glossary)
    if ([string]::IsNullOrEmpty($Text) -or -not $Glossary) { return $Text }
    # The scan hands the same array to every row, so identity is a safe key and
    # the expression is compiled once per glossary load rather than per name.
    $pattern = $script:GlossaryPattern
    if (-not $pattern -or -not [object]::ReferenceEquals($pattern.Glossary, $Glossary)) {
        $pattern = New-GlossaryPattern -Glossary $Glossary
        if (-not $pattern) { return $Text }
        $script:GlossaryPattern = $pattern
    }
    return $pattern.Regex.Replace($Text, $pattern.Evaluator)
}

# --- Rename planner ----------------------------------------------------------
# Resolves every target path before anything moves: honours child-before-parent
# order, reorders chains (A -> B while B is also being renamed), breaks cycles
# with a numeric suffix, and reports rather than silently renaming over a file.

function Get-RenamePlan {
    param(
        [object[]]$Items,
        [bool]$AutoSuffix = $true,
        [int]$MaxSuffix = 999,
        [switch]$NoDiskCheck
    )

    $rows = @($Items)
    if ($rows.Count -eq 0) { return @() }

    $cycleIndexes = New-Object 'System.Collections.Generic.HashSet[int]'

    # Deepest path first, then lexical, so children move before their parents.
    # One precomputed key per row sorts in milliseconds at 20 000 rows, where
    # Sort-Object with calculated properties took seconds.
    $pending = New-Object 'int[]' $rows.Count
    for ($i = 0; $i -lt $rows.Count; $i++) { $pending[$i] = $i }
    if ($rows.Count -gt 1) {
        $sortKeys = New-Object 'string[]' $rows.Count
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $sortKeys[$i] = '{0:D6}|{1}' -f (999999 - [int]$rows[$i].Depth), ([string]$rows[$i].FullPath).ToUpperInvariant()
        }
        [System.Array]::Sort($sortKeys, $pending)
    }

    # Order the queue with path lookups instead of rescanning every row for
    # every step. The old loop was O(n^2) - 1 000 rows took 4 s and 2 000 took
    # 17 s, which froze the window at the end of a scan. A rename is blocked
    # only while its target is still occupied by a row that has not moved yet,
    # so one dictionary of source paths plus one walk per chain is enough.
    $sourceByIndex  = New-Object 'string[]' $rows.Count
    $dirByIndex     = New-Object 'string[]' $rows.Count
    $leafByIndex    = New-Object 'string[]' $rows.Count
    $desiredByIndex = New-Object 'string[]' $rows.Count
    $sourceIndex    = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $source = [string]$rows[$i].FullPath
        $leaf   = [string]$rows[$i].NewName
        $dir    = [System.IO.Path]::GetDirectoryName($source)
        # Join-Path costs tens of microseconds per call, which is seconds of the
        # planning time for a large queue; concatenating is equivalent once the
        # trailing separator is trimmed (a drive root keeps its "C:").
        if ($dir) { $dir = $dir.TrimEnd('\') }
        $sourceByIndex[$i]  = $source
        $dirByIndex[$i]     = $dir
        $leafByIndex[$i]    = $leaf
        $desiredByIndex[$i] = $dir + '\' + $leaf
        $sourceIndex[$source] = $i
    }

    $scheduled = New-Object 'System.Collections.Generic.HashSet[int]'
    $order = New-Object System.Collections.Generic.List[int]

    foreach ($start in $pending) {
        if ($scheduled.Contains($start)) { continue }

        # Fast path: nothing is in the way, so this row can move right now.
        # Building the chain objects below costs more than the check itself,
        # and at 20 000 rows almost no row is ever blocked.
        $first = 0
        $isBlocked = $sourceIndex.TryGetValue($desiredByIndex[$start], [ref]$first) -and
                     $first -ne $start -and -not $scheduled.Contains($first)
        if (-not $isBlocked) {
            [void]$scheduled.Add($start)
            $order.Add($start)
            continue
        }

        # Walk from this row to the head of its blocking chain: the first row
        # whose target is free or whose blocker has already moved. Scheduling
        # that chain backwards frees each path before the next one needs it.
        # Meeting a row twice means a swap cycle, which the suffix logic below
        # breaks; the chain is still scheduled in the same reverse order.
        $chain = New-Object System.Collections.Generic.List[int]
        $inChain = New-Object 'System.Collections.Generic.HashSet[int]'
        $current = $start
        $isCycle = $false
        while (-not $scheduled.Contains($current)) {
            if (-not $inChain.Add($current)) { $isCycle = $true; break }
            $chain.Add($current)
            $blocker = 0
            if ($sourceIndex.TryGetValue($desiredByIndex[$current], [ref]$blocker) -and
                $blocker -ne $current -and -not $scheduled.Contains($blocker)) {
                $current = $blocker
                continue
            }
            break
        }

        for ($position = $chain.Count - 1; $position -ge 0; $position--) {
            $idx = $chain[$position]
            if (-not $scheduled.Add($idx)) { continue }
            $order.Add($idx)
            if ($isCycle) { [void]$cycleIndexes.Add($idx) }
        }
    }

    $taken = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $movedSources = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $plan = New-Object System.Collections.Generic.List[object]

    foreach ($idx in $order) {
        $row = $rows[$idx]
        $source = $sourceByIndex[$idx]
        $dir = $dirByIndex[$idx]
        $desiredLeaf = $leafByIndex[$idx]
        $desired = $desiredByIndex[$idx]
        $finalLeaf = $desiredLeaf
        $note = ''
        $final = $desired
        $conflict = $false

        $caseOnly = ([string]::Equals($desired, $source, [StringComparison]::OrdinalIgnoreCase) -and
                     -not [string]::Equals($desired, $source, [StringComparison]::Ordinal))

        if (-not $caseOnly) {
            $onDisk = $false
            if (-not $NoDiskCheck) {
                # Inlined on purpose: a per-row function call costs more than
                # the two System.IO lookups it would wrap.
                $onDisk = ([System.IO.File]::Exists($desired) -or [System.IO.Directory]::Exists($desired))
                if ($onDisk -and $movedSources.Contains($desired)) { $onDisk = $false }
            }
            if ($onDisk -or $taken.Contains($desired)) { $conflict = $true }
        }

        if ($conflict) {
            if (-not $AutoSuffix) {
                $note = 'Name in use'
                $final = $null
                $finalLeaf = $null
            } else {
                $stem = [System.IO.Path]::GetFileNameWithoutExtension($desiredLeaf)
                $ext  = [System.IO.Path]::GetExtension($desiredLeaf)
                if ([string]::IsNullOrEmpty($stem)) { $stem = $desiredLeaf; $ext = '' }
                $found = $null
                for ($n = 1; $n -le $MaxSuffix; $n++) {
                    $suffixedLeaf = '{0} ({1}){2}' -f $stem, $n, $ext
                    $candidate = $dir + '\' + $suffixedLeaf
                    if ($taken.Contains($candidate)) { continue }
                    if (-not $NoDiskCheck -and -not $movedSources.Contains($candidate) -and
                        ([System.IO.File]::Exists($candidate) -or [System.IO.Directory]::Exists($candidate))) { continue }
                    $found = $candidate
                    break
                }
                if ($found) {
                    $final = $found
                    $finalLeaf = $suffixedLeaf
                    $note = 'Collision resolved with suffix'
                } else {
                    $final = $null
                    $finalLeaf = $null
                    $note = 'No free name'
                }
            }
        }

        if ($final) { [void]$taken.Add($final) }
        [void]$movedSources.Add($source)

        $plan.Add([pscustomobject]@{
            Row        = $row
            Source     = $source
            Target     = $final
            DesiredLeaf = $desiredLeaf
            FinalLeaf  = $finalLeaf
            Note       = $note
            IsBlocked  = ($null -eq $final)
            IsCycle    = $cycleIndexes.Contains($idx)
            IsContainer = [bool]$row.IsContainer
        })
    }

    return $plan.ToArray()
}

# --- Journaled rename transaction -------------------------------------------

function Invoke-EntryRename {
    param(
        [string]$SourcePath,
        [string]$TargetPath,
        [bool]$IsContainer
    )

    $source = ConvertTo-ExtendedPath $SourcePath
    $target = ConvertTo-ExtendedPath $TargetPath

    $sameIgnoringCase = [string]::Equals($SourcePath, $TargetPath, [StringComparison]::OrdinalIgnoreCase)
    $sameExactly      = [string]::Equals($SourcePath, $TargetPath, [StringComparison]::Ordinal)

    if ($sameExactly) { return }

    if ($sameIgnoringCase) {
        # NTFS is case-insensitive, so "foo" -> "Foo" looks like a collision to
        # a naive move. Go via a temporary name instead.
        $parent = [System.IO.Path]::GetDirectoryName($TargetPath)
        $staging = ConvertTo-ExtendedPath (Join-Path $parent ([System.IO.Path]::GetRandomFileName()))
        if ($IsContainer) {
            [System.IO.Directory]::Move($source, $staging)
            [System.IO.Directory]::Move($staging, $target)
        } else {
            [System.IO.File]::Move($source, $staging)
            [System.IO.File]::Move($staging, $target)
        }
        return
    }

    if ($IsContainer) {
        [System.IO.Directory]::Move($source, $target)
    } else {
        [System.IO.File]::Move($source, $target)
    }
}

# Journal first, then move: a crash after the record append is undoable, and a
# failed move is neutralised with a cancel record so undo never chases it.
function Invoke-PlannedRename {
    param(
        [string]$SourcePath,
        [string]$TargetPath,
        [bool]$IsContainer,
        [string]$BatchId = 'manual'
    )

    $directory    = [System.IO.Path]::GetDirectoryName($SourcePath)
    $originalLeaf = [System.IO.Path]::GetFileName($SourcePath)
    $finalLeaf    = [System.IO.Path]::GetFileName($TargetPath)
    $timestamp    = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $id           = [guid]::NewGuid().ToString('N')
    if ([string]::IsNullOrEmpty($BatchId)) { $BatchId = 'manual' }

    $null = Add-JournalRecord @{
        op = 'rename'; id = $id; batch = $BatchId; dir = $directory
        from = $originalLeaf; to = $finalLeaf; folder = [bool]$IsContainer; ts = $timestamp
    }

    try {
        Invoke-EntryRename -SourcePath $SourcePath -TargetPath $TargetPath -IsContainer $IsContainer
        return [pscustomobject]@{
            Ok = $true; Id = $id; BatchId = $BatchId; Directory = $directory
            OriginalLeaf = $originalLeaf; NewLeaf = $finalLeaf
            IsContainer = [bool]$IsContainer; Timestamp = $timestamp; Error = $null
        }
    } catch {
        $null = Add-JournalRecord @{ op = 'cancel'; id = $id }
        return [pscustomobject]@{
            Ok = $false; Id = $id; BatchId = $BatchId; Directory = $directory
            OriginalLeaf = $originalLeaf; NewLeaf = $finalLeaf
            IsContainer = [bool]$IsContainer; Timestamp = $timestamp; Error = $_.Exception.Message
        }
    }
}

function Invoke-PlannedUndo {
    param($Entry)

    $currentPath  = Join-Path ([string]$Entry.Directory) ([string]$Entry.NewLeaf)
    $restoredPath = Join-Path ([string]$Entry.Directory) ([string]$Entry.OriginalLeaf)

    if (-not (Test-Path -LiteralPath $currentPath)) {
        return [pscustomobject]@{ Ok = $false; RestoredPath = $restoredPath; Error = 'Missing (already moved)' }
    }
    try {
        Invoke-EntryRename -SourcePath $currentPath -TargetPath $restoredPath -IsContainer ([bool]$Entry.IsContainer)
        $null = Add-JournalRecord @{ op = 'undo'; id = [string]$Entry.Id }
        return [pscustomobject]@{ Ok = $true; RestoredPath = $restoredPath; Error = $null }
    } catch {
        return [pscustomobject]@{ Ok = $false; RestoredPath = $restoredPath; Error = $_.Exception.Message }
    }
}

# --- Provider pacing / throttling policy (pure, unit-tested) ----------------

# Backoff ladder for a throttled provider. The fourth throttle in a scan window
# trips the circuit breaker instead of sleeping: retrying a block for hours is
# worse than stopping with the cache intact.
function Get-ThrottleDecision {
    param([int]$ThrottleCount, [int]$MaxThrottles = 4)
    $count = if ($ThrottleCount -lt 1) { 1 } else { $ThrottleCount }
    if ($count -ge $MaxThrottles) {
        return [pscustomobject]@{ Fatal = $true; DelayMs = 0 }
    }
    # A 429 from the free endpoint usually clears inside a minute; five seconds
    # was short enough that the retry itself tripped the breaker.
    $base = 60000.0
    if ($env:TRANSLATENAMES_TEST_THROTTLE_BASE_MS) {
        try {
            $override = [int]$env:TRANSLATENAMES_TEST_THROTTLE_BASE_MS
            if ($override -gt 0) { $base = [double]$override }
        } catch { }
    }
    $delay = $base * [Math]::Pow(2, $count - 1)
    if ($delay -gt 180000) { $delay = 180000 }
    return [pscustomobject]@{ Fatal = $false; DelayMs = [int]$delay }
}

function New-ThrottleJitter {
    param([int]$DelayMs)
    if ($DelayMs -le 0) { return 0 }
    $span = [Math]::Max(1, [int]($DelayMs * 0.2))
    return [int](Get-Random -Minimum 0 -Maximum ($span + 1))
}

# Transient slowdowns (503, empty or malformed payloads) keep the backoff
# ladder so a short hiccup is waited out. HTTP 429 and Google's "Sorry..." /
# unusual-traffic page are hard blocks: Get-ThrottleFatalMessage turns those
# into a stop with next steps instead of a long sleep.
function Test-ThrottleSignal {
    param([int]$Status, [string]$Message)
    if ($Status -eq 503) { return $true }
    if ([string]::IsNullOrEmpty($Message)) { return $false }
    return [bool]($Message -match 'unusual traffic|throttl|rate.?limit|captcha|HTML instead|Empty translation returned|Unexpected provider response')
}

# HTTP 429 and Google's "Sorry..." / unusual-traffic page mean the network is
# blocked, not briefly busy. Sleeping through the 60 s / 2 min / 3 min ladder
# leaves the user staring at a stalled scan, so these stop it at once with
# steps that can help. Other transient signals keep the backoff ladder.
function Get-ThrottleFatalMessage {
    param([int]$Status, [string]$Message)
    $text = [string]$Message
    if ($Status -eq 429) {
        return 'The translation provider is throttling this network (HTTP 429). Wait before retrying, raise "Request delay ms", turn on Offline (cached names only), or switch provider. Cached results are kept.'
    }
    if ($text -and ($text -match 'unusual traffic|Too Many Requests|Sorry\.\.\.|\(429\)|HTML instead of JSON|HTML or an unexpected payload')) {
        return 'The translation provider returned a throttling page ("Sorry...") instead of translations. Wait before retrying, raise "Request delay ms", turn on Offline (cached names only), or switch provider. Cached results are kept.'
    }
    return ''
}

# A Google throttle stop is worth offering the browser test: translating one
# word on translate.google.com from the same network often clears the block.
function Test-GoogleThrottleStop {
    param([string]$Provider, [string]$Message)
    if ($Provider -ne 'Google' -or [string]::IsNullOrWhiteSpace($Message)) { return $false }
    return [bool]($Message -match 'throttl|stayed busy')
}
'@

. ([scriptblock]::Create($script:HelperSource))

# Browser helper for Google throttles. The URL carries the language pair that
# is selected in the window, so the page opens ready to translate.
function Get-GoogleTranslateUrl {
    param([string]$SourceName = 'Auto-Detect', [string]$TargetName = 'English')
    $from = if ($script:LangMap.Contains($SourceName)) { [string]$script:LangMap[$SourceName] } else { 'auto' }
    $to = if ($script:LangMap.Contains($TargetName)) { [string]$script:LangMap[$TargetName] } else { 'en' }
    if ($from -ne 'auto' -and $from -notmatch '^[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,8})?$') { $from = 'auto' }
    if ($to -eq 'auto' -or $to -notmatch '^[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,8})?$') { $to = 'en' }
    return 'https://translate.google.com/?sl={0}&tl={1}&op=translate' -f $from, $to
}

# Smoke automation logs the URL instead of launching the user's browser.
function Open-WebUrl {
    param([string]$Url)
    $urlLog = [string]$env:TRANSLATENAMES_SMOKE_URL_LOG
    if ($urlLog) {
        [System.IO.File]::AppendAllText($urlLog, $Url + [Environment]::NewLine)
        return $true
    }
    if ($env:TRANSLATENAMES_SMOKE_APPLY -or $env:TRANSLATENAMES_SMOKE_SETTINGS) { return $false }
    try {
        Start-Process -FilePath $Url
        return $true
    } catch {
        return $false
    }
}

function Open-GoogleTranslate {
    $url = Get-GoogleTranslateUrl -SourceName ([string]$cmbSource.SelectedItem) -TargetName ([string]$cmbTarget.SelectedItem)
    $opened = Open-WebUrl -Url $url
    if (-not $opened -and -not $env:TRANSLATENAMES_SMOKE_URL_LOG -and -not $env:TRANSLATENAMES_SMOKE_APPLY -and -not $env:TRANSLATENAMES_SMOKE_SETTINGS) {
        [void](Show-Message -Text ('Could not open your browser. Open this address yourself:' + [Environment]::NewLine + [Environment]::NewLine + $url) -Title $script:AppName -Icon 'Warning')
    }
    return $opened
}

#endregion

#region ---------------------------------------------------------- Background worker

# Runs inside its own runspace. Everything it needs arrives through $Ctx, a
# synchronized hashtable; results come back through $Ctx.Queue, which the UI
# drains on a timer. Nothing here touches a WinForms object.
$script:ScanWorker = {
    param([hashtable]$Ctx, [int]$WorkerIndex = 0, [int]$WorkerCount = 1)

    $ErrorActionPreference = 'Stop'
    $ProgressPreference    = 'SilentlyContinue'   # Invoke-RestMethod is far slower with it on

    . ([scriptblock]::Create($Ctx.HelperSource))

    function Publish-Message { param($Message) $Ctx.Queue.Enqueue($Message) }

    function Wait-Cancellable {
        param([int]$Milliseconds)
        $remaining = $Milliseconds
        while ($remaining -gt 0 -and -not $Ctx.Cancel) {
            $slice = [Math]::Min(100, $remaining)
            Start-Sleep -Milliseconds $slice
            $remaining -= $slice
        }
    }

    # --- shared pacing and throttle gate (all workers share $Ctx) -----------

    function Enter-CtxLock { [System.Threading.Monitor]::Enter($Ctx.Lock) }
    function Exit-CtxLock { [System.Threading.Monitor]::Exit($Ctx.Lock) }

    function Next-ProcessedCount {
        Enter-CtxLock
        try { $Ctx.Processed = [int]$Ctx.Processed + 1; return [int]$Ctx.Processed }
        finally { Exit-CtxLock }
    }

    # Minimum gap between ANY two live requests across all workers. Parallelism
    # hides latency; it never raises the request rate.
    function Wait-RequestSlot {
        $interval = [int]$Ctx.DelayMs
        if ($interval -le 0) { return }
        $wait = 0
        Enter-CtxLock
        try {
            $now  = [DateTime]::UtcNow
            $next = [DateTime]$Ctx.NextRequestAt
            if ($next -gt $now) { $wait = [int][Math]::Min(30000, ($next - $now).TotalMilliseconds) }
            $base = if ($next -gt $now) { $next } else { $now }
            $Ctx.NextRequestAt = $base.AddMilliseconds($interval)
        } finally { Exit-CtxLock }
        if ($wait -gt 0) { Wait-Cancellable -Milliseconds $wait }
    }

    function Wait-ThrottleGate {
        while (-not $Ctx.Cancel -and -not $Ctx.FatalError) {
            $until = [DateTime]$Ctx.ThrottleUntil
            if ($until -le [DateTime]::UtcNow) {
                Enter-CtxLock
                try {
                    if ([DateTime]$Ctx.ThrottleUntil -le [DateTime]::UtcNow) { $Ctx.ThrottleUntil = [DateTime]::MinValue }
                } finally { Exit-CtxLock }
                break
            }
            $slice = [int][Math]::Min(500, ($until - [DateTime]::UtcNow).TotalMilliseconds)
            if ($slice -lt 50) { $slice = 50 }
            Wait-Cancellable -Milliseconds $slice
        }
        if ([int]$Ctx.ThrottleCount -gt 0) {
            $jitter = Get-Random -Minimum 0 -Maximum 250
            Wait-Cancellable -Milliseconds $jitter
        }
    }

    function Register-ThrottleEvent {
        param([string]$Reason)
        $decision = $null
        $count = 0
        Enter-CtxLock
        try {
            $now = [DateTime]::UtcNow
            if (-not $Ctx.ThrottleWindowStart) { $Ctx.ThrottleWindowStart = $now }
            if (($now - [DateTime]$Ctx.ThrottleWindowStart).TotalMinutes -gt 2) {
                $Ctx.ThrottleCount = 0
                $Ctx.ThrottleWindowStart = $now
            }
            $Ctx.ThrottleCount = [int]$Ctx.ThrottleCount + 1
            $count = [int]$Ctx.ThrottleCount
            $Ctx.SuccessSinceThrottle = 0
            $decision = Get-ThrottleDecision -ThrottleCount $count
            if ($decision.Fatal) {
                if (-not $Ctx.FatalError) {
                    $Ctx.FatalError = 'Translation provider stayed busy (4 slowdowns in 2 minutes). Cached results are kept; retry later, raise "Request delay ms", or switch provider.'
                }
            } else {
                $jitter = New-ThrottleJitter -DelayMs $decision.DelayMs
                $until = $now.AddMilliseconds($decision.DelayMs + $jitter)
                if ($until -gt [DateTime]$Ctx.ThrottleUntil) { $Ctx.ThrottleUntil = $until }
                $Ctx.LastThrottleReason = $Reason
            }
        } finally { Exit-CtxLock }
        if ($decision.Fatal) {
            Publish-Message @{ Kind = 'Warn'; Text = 'Provider stayed busy 4 times; stopping to avoid a longer wait. Cached results are kept.' }
        } else {
            $seconds = [int][Math]::Round($decision.DelayMs / 1000)
            Publish-Message @{ Kind = 'Status'; Text = ("Provider busy; pausing about {0}s (retry {1}/3)." -f $seconds, $count) }
        }
        return $decision
    }

    # Throttle counters must not reset on a single good request: workers can
    # interleave successes and 429s. A healthy run of 20 successes in a row, or
    # two quiet minutes, clears the window instead.
    function Record-RequestSuccess {
        Enter-CtxLock
        try {
            $Ctx.SuccessSinceThrottle = [int]$Ctx.SuccessSinceThrottle + 1
            if ([int]$Ctx.SuccessSinceThrottle -ge 20) {
                $Ctx.ThrottleCount = 0
                $Ctx.ThrottleWindowStart = $null
                $Ctx.ThrottleUntil = [DateTime]::MinValue
                $Ctx.SuccessSinceThrottle = 0
            }
        } finally { Exit-CtxLock }
    }

    function Get-ErrorHttpStatus {
        param($ErrorRecord)
        try {
            if ($ErrorRecord -and $ErrorRecord.Exception -and $ErrorRecord.Exception.PSObject.Properties['Response'] -and $ErrorRecord.Exception.Response) {
                return [int]$ErrorRecord.Exception.Response.StatusCode
            }
        } catch { }
        return 0
    }

    function Get-DeepLCode {
        param([string]$Code, [switch]$AsTarget)
        return (ConvertTo-DeepLCode -Code $Code -AsTarget:$AsTarget)
    }

    function Invoke-GoogleTranslate {
        param([string]$Text, [string]$From, [string]$To, [int]$TimeoutSec)

        $url = 'https://translate.googleapis.com/translate_a/single?client=gtx&sl={0}&tl={1}&dt=t&q={2}' -f `
            [uri]::EscapeDataString($From), [uri]::EscapeDataString($To), [uri]::EscapeDataString($Text)

        if ($env:TRANSLATENAMES_TEST_THROTTLE) {
            throw 'Provider returned HTML instead of JSON (throttled). [test harness]'
        }
        if ($env:TRANSLATENAMES_TEST_NETFAIL) {
            throw 'Unable to connect to the remote server. [test harness]'
        }

        $response = Invoke-RestMethod -Uri $url -Method Get -TimeoutSec $TimeoutSec `
            -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'

        # A blocked gtx endpoint sometimes answers 200 with an HTML page. Treat
        # anything that is not the expected JSON array as a throttle signal.
        if ($response -is [string] -or $response -isnot [System.Array]) {
            throw 'Provider returned HTML or an unexpected payload (throttled).'
        }

        $parsed = ConvertFrom-GoogleResponse -Response $response
        $detected = if ([string]::IsNullOrWhiteSpace($parsed.Detected)) { $From } else { $parsed.Detected }
        return [pscustomobject]@{ Text = $parsed.Text; Detected = $detected }
    }

    function Invoke-DeepLTranslate {
        param([string]$Text, [string]$From, [string]$To, [string]$ApiKey, [int]$TimeoutSec)

        if ([string]::IsNullOrWhiteSpace($ApiKey)) { throw 'DeepL API key is empty.' }
        if ($env:TRANSLATENAMES_TEST_NETFAIL) {
            throw 'Unable to connect to the remote server. [test harness]'
        }

        $endpoint = if ($ApiKey.Trim() -match ':fx$') {
            'https://api-free.deepl.com/v2/translate'
        } else {
            'https://api.deepl.com/v2/translate'
        }

        $payload = @{ text = @($Text); target_lang = (ConvertTo-DeepLCode -Code $To -AsTarget) }
        $sourceCode = ConvertTo-DeepLCode -Code $From
        if ($sourceCode) { $payload['source_lang'] = $sourceCode }

        $body = [System.Text.Encoding]::UTF8.GetBytes(($payload | ConvertTo-Json -Depth 3 -Compress))

        $response = Invoke-RestMethod -Uri $endpoint -Method Post -TimeoutSec $TimeoutSec `
            -Headers @{ Authorization = "DeepL-Auth-Key $($ApiKey.Trim())" } `
            -ContentType 'application/json; charset=utf-8' -Body $body

        if ($response -is [string]) { throw 'Provider returned HTML or an unexpected payload (throttled).' }

        $parsed = ConvertFrom-DeepLResponse -Response $response
        $detected = if ([string]::IsNullOrWhiteSpace($parsed.Detected)) { $From } else { $parsed.Detected }
        return [pscustomobject]@{ Text = $parsed.Text; Detected = $detected }
    }

    # --- Google batch transport --------------------------------------------
    # translate_a/t takes repeated q parameters and answers one [text, detected]
    # pair per q. Batching cuts a large scan from one request per name to one
    # request per ~24 names. Any failure turns batching off for this scan so the
    # single path below keeps its retry, backoff and breaker behaviour.

    function Invoke-GoogleBatchTranslate {
        param([string[]]$Texts, [string]$From, [string]$To, [int]$TimeoutSec)

        $pairs = New-Object System.Collections.Generic.List[string]
        foreach ($text in @($Texts)) {
            $pairs.Add('q=' + [uri]::EscapeDataString([string]$text))
        }
        $url = 'https://translate.googleapis.com/translate_a/t?client=gtx&sl={0}&tl={1}&{2}' -f `
            [uri]::EscapeDataString($From), [uri]::EscapeDataString($To), ($pairs -join '&')
        $response = Invoke-RestMethod -Uri $url -Method Get -TimeoutSec $TimeoutSec `
            -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'

        if ($response -is [string] -or $null -eq $response -or $response -isnot [System.Array]) {
            throw 'Provider returned HTML or an unexpected payload (throttled).'
        }
        $parsed = ConvertFrom-GoogleBatchResponse -Response $response
        if ($null -eq $parsed -or -not $parsed.Valid) {
            throw 'Unexpected provider response.'
        }
        return @($parsed.Items)
    }

    function Test-BatchTransport {
        if ($Ctx.Provider -ne 'Google' -or -not $Ctx.BatchRequests) { return $false }
        if ($Ctx.NoNetwork -or $Ctx.ListOnly) { return $false }
        if ($Ctx.BatchDisabled) { return $false }
        if ($env:TRANSLATENAMES_TEST_THROTTLE -or $env:TRANSLATENAMES_TEST_NETFAIL -or $env:TRANSLATENAMES_TEST_NO_BATCH) { return $false }
        return $true
    }

    function Invoke-GoogleBatchPrefetch {
        param([object[]]$Candidates)
        if (-not (Test-BatchTransport)) { return }

        $pending = New-Object System.Collections.Generic.List[string]
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($candidate in @($Candidates)) {
            $base = [string]$candidate.Base
            if ([string]::IsNullOrEmpty($base) -or -not [regex]::IsMatch($base, '\p{L}')) { continue }
            foreach ($segment in @(Get-NameSegments -Name $base -ProtectTags ([bool]$Ctx.ProtectTags))) {
                if ($segment.Protected -or -not [regex]::IsMatch([string]$segment.Text, '\p{L}')) { continue }
                $raw = [string]$segment.Text
                $core = $raw
                if ($raw -match '^(\s*)(.*?)(\s*)$') { $core = $Matches[2] }
                if ([string]::IsNullOrWhiteSpace($core)) { continue }
                if ($null -ne (Find-GlossaryTerm -Text $core -Glossary $Ctx.Glossary)) { continue }
                $cacheKey = '{0}|{1}|{2}|{3}' -f $Ctx.Provider, $Ctx.From, $Ctx.To, $core
                if ($Ctx.Cache.ContainsKey($cacheKey)) { continue }
                if (-not $seen.Add($core)) { continue }
                $pending.Add($core)
            }
        }
        if ($pending.Count -eq 0) { return }

        foreach ($chunk in @(Get-BatchTextChunks -Texts $pending.ToArray() -MaxItems 24 -MaxEncodedLength 2500)) {
            if ($Ctx.Cancel -or $Ctx.FatalError) { return }
            Wait-ThrottleGate
            Wait-RequestSlot
            if ($Ctx.Cancel -or $Ctx.FatalError) { return }
            try {
                $texts = @($chunk.Texts)
                $results = @(Invoke-GoogleBatchTranslate -Texts $texts -From $Ctx.From -To $Ctx.To -TimeoutSec 20)
                if ($results.Count -ne $texts.Count) {
                    $Ctx.BatchDisabled = $true
                    return
                }
                $stored = 0
                for ($i = 0; $i -lt $texts.Count; $i++) {
                    $result = $results[$i]
                    if ($null -eq $result -or [string]::IsNullOrWhiteSpace([string]$result.Text)) { continue }
                    $detected = [string]$result.Detected
                    if ([string]::IsNullOrWhiteSpace($detected)) {
                        $detected = if ($Ctx.From -eq 'auto') { '' } else { [string]$Ctx.From }
                    }
                    $cacheKey = '{0}|{1}|{2}|{3}' -f $Ctx.Provider, $Ctx.From, $Ctx.To, $texts[$i]
                    $Ctx.Cache[$cacheKey] = [pscustomobject]@{ Text = [string]$result.Text; Detected = $detected }
                    $stored++
                }
                if ($stored -gt 0) {
                    Record-RequestSuccess
                    Enter-CtxLock
                    try { $Ctx.ConsecutiveFailures = 0 } finally { Exit-CtxLock }
                }
            } catch {
                $status = Get-ErrorHttpStatus -ErrorRecord $_
                $throttleFatal = Get-ThrottleFatalMessage -Status $status -Message $_.Exception.Message
                if ($throttleFatal) {
                    Enter-CtxLock
                    try { if (-not $Ctx.FatalError) { $Ctx.FatalError = $throttleFatal } } finally { Exit-CtxLock }
                    return
                }
                $Ctx.BatchDisabled = $true
                return
            }
        }
    }

    function Get-Translation {
        param([string]$Text)

        if ([string]::IsNullOrWhiteSpace($Text)) {
            return [pscustomobject]@{ Text = $Text; Detected = $Ctx.From; FromCache = $true; Failed = $false; Skipped = $false }
        }

        $glossaryHit = Find-GlossaryTerm -Text $Text -Glossary $Ctx.Glossary
        if ($null -ne $glossaryHit) {
            return [pscustomobject]@{ Text = $glossaryHit; Detected = $Ctx.From; FromCache = $true; Failed = $false; Skipped = $false }
        }

        # Cached translations are usable even offline: check the cache before
        # deciding that no provider may be contacted.
        $cacheKey = '{0}|{1}|{2}|{3}' -f $Ctx.Provider, $Ctx.From, $Ctx.To, $Text
        if ($Ctx.Cache.ContainsKey($cacheKey)) {
            $hit = $Ctx.Cache[$cacheKey]
            return [pscustomobject]@{
                Text      = (Expand-Glossary -Text ([string]$hit.Text) -Glossary $Ctx.Glossary)
                Detected  = $hit.Detected
                FromCache = $true
                Failed    = $false
                Skipped   = $false
            }
        }

        if ($Ctx.NoNetwork) {
            return [pscustomobject]@{ Text = $Text; Detected = $Ctx.From; FromCache = $false; Failed = $false; Skipped = $true }
        }

        $lastError = $null
        $failureAttempts = 0
        while (-not $Ctx.Cancel -and -not $Ctx.FatalError) {
            # One global pacing gate and one backoff gate.
            Wait-ThrottleGate
            Wait-RequestSlot
            if ($Ctx.Cancel -or $Ctx.FatalError) { break }
            try {
                $result = if ($Ctx.Provider -eq 'DeepL') {
                    Invoke-DeepLTranslate -Text $Text -From $Ctx.From -To $Ctx.To -ApiKey $Ctx.ApiKey -TimeoutSec 20
                } else {
                    Invoke-GoogleTranslate -Text $Text -From $Ctx.From -To $Ctx.To -TimeoutSec 20
                }

                if ([string]::IsNullOrWhiteSpace($result.Text)) { throw 'Empty translation returned.' }

                Record-RequestSuccess
                Enter-CtxLock
                try { $Ctx.ConsecutiveFailures = 0 } finally { Exit-CtxLock }
                $Ctx.Cache[$cacheKey] = [pscustomobject]@{ Text = $result.Text; Detected = $result.Detected }
                return [pscustomobject]@{
                    Text      = (Expand-Glossary -Text $result.Text -Glossary $Ctx.Glossary)
                    Detected  = $result.Detected
                    FromCache = $false
                    Failed    = $false
                    Skipped   = $false
                }
            }
            catch {
                $lastError = $_
                $status = Get-ErrorHttpStatus -ErrorRecord $_

                # Errors that retries cannot fix (bad key, rejected language,
                # quota) stop the scan immediately with the specific reason.
                $fatalMessage = Get-ProviderFatalMessage -Status $status
                if ($fatalMessage) {
                    Enter-CtxLock
                    try { if (-not $Ctx.FatalError) { $Ctx.FatalError = $fatalMessage } } finally { Exit-CtxLock }
                    break
                }

                # Google's HTTP 429 / "Sorry..." block will not clear in the
                # seconds a scan can wait; fail at once with what to do next.
                $throttleFatal = Get-ThrottleFatalMessage -Status $status -Message $_.Exception.Message
                if ($throttleFatal) {
                    Enter-CtxLock
                    try { if (-not $Ctx.FatalError) { $Ctx.FatalError = $throttleFatal } } finally { Exit-CtxLock }
                    break
                }

                if (Test-ThrottleSignal -Status $status -Message $_.Exception.Message) {
                    $decision = Register-ThrottleEvent -Reason $_.Exception.Message
                    if ($decision.Fatal) { break }
                    continue
                }

                $failureAttempts++
                if ($failureAttempts -ge 3) { break }
                $jitter = Get-Random -Minimum 0 -Maximum 250
                $wait = [int](400 * [Math]::Pow(2, $failureAttempts - 1) + $jitter)
                Wait-Cancellable -Milliseconds $wait
            }
        }

        if ($lastError -and -not $Ctx.FatalError) {
            # One bad name is an ordinary failure; three different names failing
            # every retry in a row means the provider is not reachable. Stop
            # instead of spending minutes on timeouts for the whole folder.
            $stopNow = $false
            Enter-CtxLock
            try {
                $Ctx.ConsecutiveFailures = [int]$Ctx.ConsecutiveFailures + 1
                if ([int]$Ctx.ConsecutiveFailures -ge 3) {
                    $Ctx.FatalError = 'Translation provider failed 3 names in a row. Cached results are kept; check the network, turn on Offline (cached names only), or switch provider.'
                    $stopNow = $true
                }
            } finally { Exit-CtxLock }
            if ($stopNow) {
                Publish-Message @{ Kind = 'Warn'; Text = 'Provider unreachable; stopping after 3 failures in a row.' }
            } else {
                Publish-Message @{ Kind = 'Warn'; Text = "Translation failed for '$Text': $($lastError.Exception.Message)" }
            }
        }
        return [pscustomobject]@{ Text = $Text; Detected = $Ctx.From; FromCache = $false; Failed = $true; Skipped = $false }
    }

    try {
        Publish-Message @{ Kind = 'Status'; Text = 'Scanning folder...' }

        $skipExtensions = @($Ctx.SkipExtensions)
        $excludeFolders = @($Ctx.ExcludeFolders)
        $candidates     = New-Object System.Collections.Generic.List[object]

        # One folder, or the whole set from a multi-select drop. Each root keeps
        # its own prefix, so relative locations and depth stay right per root.
        foreach ($root in @($Ctx.Roots)) {
            if ($Ctx.Cancel) { break }
            $rootPath   = ([string]$root).TrimEnd('\', '/')
            $isFileRoot = -not (Test-Path -LiteralPath $rootPath -PathType Container)
            $rootPrefix = if ($isFileRoot) { [System.IO.Path]::GetDirectoryName($rootPath) } else { $rootPath }

            $scanErrors = $null
            if ($isFileRoot) {
                # A file that was picked on purpose is queued as itself: the
                # include, depth, extension and exclude filters do not apply.
                $entries = @(Get-Item -LiteralPath $rootPath -Force -ErrorAction SilentlyContinue)
            } else {
                $gciParams = @{
                    LiteralPath = $rootPath
                    Force       = $true
                    ErrorAction = 'SilentlyContinue'
                }
                if ($Ctx.Recurse) {
                    $gciParams['Recurse'] = $true
                    if ([int]$Ctx.MaxDepth -gt 0) {
                        # -Depth bounds the walk itself, so an excluded deep tree costs nothing.
                        $gciParams['Depth'] = [int]$Ctx.MaxDepth
                    }
                }
                $entries = @(Get-ChildItem @gciParams -ErrorVariable scanErrors)
            }
            if ($scanErrors -and $scanErrors.Count -gt 0) {
                Publish-Message @{ Kind = 'Warn'; Text = "$($scanErrors.Count) path(s) could not be read (access denied or too long)." }
            }

            foreach ($entry in $entries) {
                if ($Ctx.Cancel) { break }
                $isContainer = $entry.PSIsContainer

                if (-not $isFileRoot) {
                    if ($isContainer -and -not $Ctx.IncludeFolders) { continue }
                    if (-not $isContainer -and -not $Ctx.IncludeFiles) { continue }

                    $attributes = $entry.Attributes
                    if (-not $Ctx.IncludeHidden -and (($attributes -band [System.IO.FileAttributes]::Hidden) -ne 0)) { continue }
                    if (($attributes -band [System.IO.FileAttributes]::System) -ne 0 -and -not $Ctx.IncludeHidden) { continue }
                }
                # Never rename junctions or symlinks; the target is not ours to touch.
                if (($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { continue }

                $relative = ConvertTo-RelativePath -Path $entry.FullName -Root $rootPrefix
                $depth    = Get-PathDepth $relative
                if (-not $isFileRoot -and [int]$Ctx.MaxDepth -gt 0 -and $depth -gt [int]$Ctx.MaxDepth) { continue }

                if (-not $isFileRoot -and $excludeFolders.Count -gt 0) {
                    $pathSegments = @($relative -split '[\\/]')
                    $folderSegments = if ($isContainer) { $pathSegments }
                                      elseif ($pathSegments.Count -gt 1) { @($pathSegments[0..($pathSegments.Count - 2)]) }
                                      else { @() }
                    $excluded = $false
                    foreach ($segmentName in $folderSegments) {
                        foreach ($pattern in $excludeFolders) {
                            if (Test-GlobMatch -Name $segmentName -Pattern $pattern) { $excluded = $true; break }
                        }
                        if ($excluded) { break }
                    }
                    if ($excluded) { continue }
                }

                $split = Split-EntryName -Name $entry.Name -IsContainer $isContainer
                if ([string]::IsNullOrWhiteSpace($split.Base)) { continue }

                if (-not $isFileRoot) {
                    if (-not $isContainer -and $skipExtensions.Count -gt 0) {
                        $ext = $split.Extension.TrimStart('.').ToLowerInvariant()
                        if ($ext -and ($skipExtensions -contains $ext)) { continue }
                    }

                    if ($Ctx.ExcludePattern) {
                        try {
                            # Match the leaf name or the relative path, so a whole subtree
                            # can be excluded with e.g. "^node_modules[\\/]".
                            if ([regex]::IsMatch($split.Base, $Ctx.ExcludePattern, 'IgnoreCase') -or
                                [regex]::IsMatch($relative, $Ctx.ExcludePattern, 'IgnoreCase')) { continue }
                        } catch { }
                    }
                }

                # Relative to one root is useful; with a mixed queue the honest
                # answer is the row's own parent folder.
                $relativeDir = if ($Ctx.MultiRoot) {
                    Get-ShortFolderPath -Path ([System.IO.Path]::GetDirectoryName($entry.FullName))
                } else {
                    [System.IO.Path]::GetDirectoryName($relative)
                }
                if ([string]::IsNullOrEmpty($relativeDir)) { $relativeDir = '.' }

                $candidates.Add([pscustomobject]@{
                    FullName    = $entry.FullName
                    Name        = $entry.Name
                    Base        = $split.Base
                    Extension   = $split.Extension
                    IsContainer = $isContainer
                    Depth       = $depth
                    RelativeDir = $relativeDir
                    Root        = $rootPrefix
                })
            }
        }

        # Deepest first: renaming a child before its parent keeps every queued
        # path valid. The planner reorders chains again before touching disk.
        $ordered = @($candidates | Sort-Object -Property @{ Expression = 'Depth'; Descending = $true }, @{ Expression = 'FullName'; Descending = $false })

        $Ctx.Total = $ordered.Count
        Publish-Message @{ Kind = 'Total'; Value = $ordered.Count }

        # One worker scans and translates; batching hides most of the latency.
        $myCandidates = @($ordered)
        $candidatePosition = -1

        foreach ($candidate in $myCandidates) {
            if ($Ctx.Cancel) { break }
            if ($Ctx.FatalError) { break }
            $candidatePosition++
            # Prefetch the next group of candidates in one or more batch
            # requests; the per-candidate loop below then finds them in the
            # cache, so a cached or failed batch still uses the single path.
            if (($candidatePosition % 24) -eq 0) {
                $groupEnd = [Math]::Min($myCandidates.Count - 1, $candidatePosition + 23)
                Invoke-GoogleBatchPrefetch -Candidates $myCandidates[$candidatePosition..$groupEnd]
                if ($Ctx.Cancel -or $Ctx.FatalError) { break }
            }

            $processed = Next-ProcessedCount
            $base = $candidate.Base

            if ($Ctx.ListOnly) {
                # The list pass: show every candidate under its current name and
                # stop. Nothing is translated until Preview is pressed.
                Publish-Message @{
                    Kind        = 'Item'
                    FullPath    = $candidate.FullName
                    Root        = $candidate.Root
                    RelativeDir = $candidate.RelativeDir
                    Original    = $candidate.Name
                    NewName     = $candidate.Name
                    Extension   = $candidate.Extension
                    IsContainer = $candidate.IsContainer
                    Depth       = $candidate.Depth
                    Detected    = ''
                    State       = 'Queued'
                    Processed   = $processed
                }
                continue
            }

            $state = 'Preview'
            $detected = ''
            $newBase = $base
            $hasLetters = [regex]::IsMatch($base, '\p{L}')

            if (-not $hasLetters) {
                # Nothing to translate in "2024-01-15" or "[1080p]".
                $state = 'Unchanged'
                $detected = '-'
            } else {
                $segments = Get-NameSegments -Name $base -ProtectTags ([bool]$Ctx.ProtectTags)
                $assembled = New-Object System.Text.StringBuilder
                $failed = $false
                $offline = $false
                $translatedRuns = 0
                $firstDetected = $null

                foreach ($segment in $segments) {
                    if ($segment.Protected -or -not [regex]::IsMatch($segment.Text, '\p{L}')) {
                        [void]$assembled.Append($segment.Text)
                        continue
                    }
                    $raw = [string]$segment.Text
                    $lead = ''; $trail = ''; $core = $raw
                    if ($raw -match '^(\s*)(.*?)(\s*)$') {
                        $lead = $Matches[1]; $core = $Matches[2]; $trail = $Matches[3]
                    }
                    if ([string]::IsNullOrWhiteSpace($core)) {
                        [void]$assembled.Append($raw)
                        continue
                    }
                    $result = Get-Translation -Text $core
                    if ($result.Failed) { $failed = $true; break }
                    if ($result.Skipped) { $offline = $true }
                    $translatedRuns++
                    if (-not $firstDetected -and $result.Detected -and $result.Detected -ne $Ctx.From) {
                        $firstDetected = $result.Detected
                    }
                    [void]$assembled.Append($lead).Append([string]$result.Text).Append($trail)
                }

                if ($failed) {
                    $state = 'Failed'
                    $newBase = $base
                } elseif ($offline) {
                    $state = 'Skipped (offline)'
                    $newBase = $base
                } else {
                    $detected = if ($firstDetected) { $firstDetected }
                                elseif ($translatedRuns -eq 0) { '-' }
                                elseif ($Ctx.From -ne 'auto') { $Ctx.From }
                                else { '' }

                    $translated = Convert-NameCase -Text $assembled.ToString() -Mode $Ctx.CaseMode
                    $expanded   = Expand-NameTemplate -Template $Ctx.Template -Translated $translated -Original $base -Lang $detected
                    $expanded   = Expand-Glossary -Text $expanded -Glossary $Ctx.Glossary

                    $newBase = Get-SafeFileName -Name $expanded -MaxLength $Ctx.MaxNameLength

                    if ([string]::IsNullOrWhiteSpace($newBase)) {
                        $state = 'Unchanged'
                        $newBase = $base
                    } elseif ($newBase -ceq $base) {
                        $state = 'Unchanged'
                    } elseif ($Ctx.SkipIfTargetLang -and $detected -and $Ctx.To -ne 'auto' -and
                              $detected.ToLowerInvariant() -eq $Ctx.To.ToLowerInvariant()) {
                        # Already in the target language: the translation is
                        # skipped, but an explicit capitalisation choice still
                        # applies. "As returned" leaves the name alone, because
                        # the conversion is a no-op there.
                        $cased = Get-RecasedName -Base $base -Mode $Ctx.CaseMode -MaxLength $Ctx.MaxNameLength
                        if ($cased) {
                            $newBase = $cased
                        } else {
                            $state = 'Unchanged'
                            $newBase = $base
                        }
                    }
                }
            }

            Publish-Message @{
                Kind        = 'Item'
                FullPath    = $candidate.FullName
                Root        = $candidate.Root
                RelativeDir = $candidate.RelativeDir
                Original    = $candidate.Name
                NewName     = '{0}{1}' -f $newBase, $candidate.Extension
                Extension   = $candidate.Extension
                IsContainer = $candidate.IsContainer
                Depth       = $candidate.Depth
                Detected    = $detected
                State       = $state
                Processed   = $processed
            }
        }
    }
    catch {
        $Ctx.FatalError = $_.Exception.Message
    }
    finally {
        # Only the last worker announces completion, otherwise the UI would stop
        # draining while other workers are still translating.
        $remaining = 0
        Enter-CtxLock
        try {
            $Ctx.WorkersRemaining = [int]$Ctx.WorkersRemaining - 1
            $remaining = [int]$Ctx.WorkersRemaining
        } finally { Exit-CtxLock }
        if ($remaining -le 0) {
            $Ctx.Done = $true
            $Ctx.Queue.Enqueue(@{ Kind = 'Done' })
        }
    }
}

#endregion

#region ---------------------------------------------------------- Headless modes
# -SelfTest exercises the pure logic offline; -Plan runs a full scan and writes
# the proposed renames to CSV without touching a single file.

function Invoke-SelfTest {
    $script:TestPassed = 0
    $script:TestFailed = 0
    $script:TestFailures = New-Object System.Collections.Generic.List[string]

    function Write-TestCheck {
        param([string]$Name, [bool]$Pass, [string]$Detail = '')
        if ($Pass) {
            $script:TestPassed++
            Write-Host ("  PASS  {0}" -f $Name) -ForegroundColor DarkGreen
        } else {
            $script:TestFailed++
            $script:TestFailures.Add($Name)
            Write-Host ("  FAIL  {0}{1}" -f $Name, $(if ($Detail) { "  [$Detail]" } else { '' })) -ForegroundColor Red
        }
    }
    function Test-StringEqual {
        param([string]$Name, [string]$Actual, [string]$Expected)
        Write-TestCheck -Name $Name -Pass ([string]::Equals($Actual, $Expected, [StringComparison]::Ordinal)) -Detail ("expected '{0}' got '{1}'" -f $Expected, $Actual)
    }
    function New-TestFile {
        param([string]$Directory, [string]$Name)
        $path = Join-Path $Directory $Name
        Set-Content -LiteralPath $path -Value 'x' -Encoding ASCII
        return $path
    }
    function New-TestFolder {
        param([string]$Directory, [string]$Name)
        $path = Join-Path $Directory $Name
        $null = New-Item -ItemType Directory -Path $path -Force
        return $path
    }

    Write-Host "$script:AppName $script:AppVersion - offline self-test" -ForegroundColor Cyan
    Write-Host "Safe name sanitising"

    Test-StringEqual 'invalid characters become underscores' (Get-SafeFileName -Name 'a<b>c:d"e/f\g|h?i*j' -MaxLength 120) 'a_b_c_d_e_f_g_h_i_j'
    Test-StringEqual 'reserved device name is prefixed' (Get-SafeFileName -Name 'CON' -MaxLength 120) '_CON'
    Test-StringEqual 'reserved device name keeps extension' (Get-SafeFileName -Name 'COM1.tar.gz' -MaxLength 120) '_COM1.tar.gz'
    Test-StringEqual 'trailing dots and spaces stripped' (Get-SafeFileName -Name 'name... ' -MaxLength 120) 'name'
    Test-StringEqual 'surrounding whitespace stripped' (Get-SafeFileName -Name '  spaced  ' -MaxLength 120) 'spaced'
    Test-StringEqual 'empty input stays empty' (Get-SafeFileName -Name '   ' -MaxLength 120) ''

    $emoji = [char]::ConvertFromUtf32(0x1F600)
    $emojiName = ('a' * 9) + $emoji + 'zzz'
    $emojiTruncated = Get-SafeTruncate -Text $emojiName -MaxLength 10
    $lastCharOk = ($emojiTruncated.Length -gt 0) -and (-not [char]::IsHighSurrogate($emojiTruncated[$emojiTruncated.Length - 1]))
    Write-TestCheck 'truncation never splits a surrogate pair' $lastCharOk ("len={0}" -f $emojiTruncated.Length)
    $safeEmoji = Get-SafeFileName -Name $emojiName -MaxLength 10
    Write-TestCheck 'safe name truncation keeps valid UTF-16' (($safeEmoji.Length -le 10) -and -not [char]::IsHighSurrogate($safeEmoji[$safeEmoji.Length - 1]))

    Write-Host "Name splitting and casing"
    $splitFile = Split-EntryName -Name 'Show.Name.mkv' -IsContainer $false
    Test-StringEqual 'file stem keeps inner dots' $splitFile.Base 'Show.Name'
    Test-StringEqual 'file extension extracted' $splitFile.Extension '.mkv'
    $splitDot = Split-EntryName -Name '.gitignore' -IsContainer $false
    Test-StringEqual 'dotfile is treated as a whole name' $splitDot.Base '.gitignore'
    Test-StringEqual 'dotfile has no extension' $splitDot.Extension ''
    $splitMulti = Split-EntryName -Name 'archive.tar.gz' -IsContainer $false
    Test-StringEqual 'multi-dot only splits the last extension' $splitMulti.Base 'archive.tar'
    $splitFolder = Split-EntryName -Name 'Some Folder' -IsContainer $true
    Test-StringEqual 'folder keeps full name' $splitFolder.Base 'Some Folder'
    Test-StringEqual 'folder has no extension' $splitFolder.Extension ''

    Test-StringEqual 'title case' (Convert-NameCase -Text 'hello world' -Mode 'Title Case') 'Hello World'
    Test-StringEqual 'sentence case' (Convert-NameCase -Text 'HELLO WORLD' -Mode 'Sentence case') 'Hello world'
    Test-StringEqual 'upper case' (Convert-NameCase -Text 'hello' -Mode 'UPPER CASE') 'HELLO'
    Test-StringEqual 'lower case' (Convert-NameCase -Text 'HELLO' -Mode 'lower case') 'hello'
    Test-StringEqual 'unknown mode is a no-op' (Convert-NameCase -Text 'Hello' -Mode 'As returned') 'Hello'
    Test-StringEqual 'target-language name still takes upper case' (Get-RecasedName -Base 'notes' -Mode 'UPPER CASE' -MaxLength 120) 'NOTES'
    Test-StringEqual 'as-returned leaves a target-language name alone' (Get-RecasedName -Base 'notes' -Mode 'As returned' -MaxLength 120) ''
    Write-Host "Languages and swap"
    Test-StringEqual 'Welsh maps to Google code cy' ([string]$script:LangMap['Welsh']) 'cy'
    Test-StringEqual 'Haitian Creole maps to Google code ht' ([string]$script:LangMap['Haitian Creole']) 'ht'
    Test-StringEqual 'code lookup finds a newly added language' ([string]$script:CodeToName['cy']) 'Welsh'
    Write-TestCheck 'language list covers 130+ languages' (@($script:LangMap.Keys).Count -ge 130) ([string]@($script:LangMap.Keys).Count)
    $uniqueCodes = @($script:LangMap.Values | Where-Object { $_ -ne 'auto' } | Sort-Object -Unique)
    Test-StringEqual 'all Google language codes are unique' ([string]$uniqueCodes.Count) ([string](@($script:LangMap.Keys).Count - 1))
    $swap1 = Get-SwappedLanguages -Source 'French' -Target 'English'
    Test-StringEqual 'swap trades explicit source and target' (([string]$swap1.Ok) + '|' + [string]$swap1.Source + '|' + [string]$swap1.Target) 'True|English|French'
    $swap2 = Get-SwappedLanguages -Source 'Auto-Detect' -Target 'English' -FallbackSource 'Spanish'
    Test-StringEqual 'swap uses the last explicit source under Auto-Detect' (([string]$swap2.Ok) + '|' + [string]$swap2.Source + '|' + [string]$swap2.Target) 'True|English|Spanish'
    $swap3 = Get-SwappedLanguages -Source 'Auto-Detect' -Target 'English' -FallbackSource ''
    Write-TestCheck 'swap asks for a source when only Auto-Detect is known' ((-not $swap3.Ok) -and ($swap3.Message -match 'source')) ([string]$swap3.Message)

    Write-Host "Unicode and emoji names"
    function New-Unicode {
        param([int[]]$Codes)
        return (-join ($Codes | ForEach-Object { [char]$_ }))
    }
    $cjkName = New-Unicode @(0x541B, 0x306E, 0x540D, 0x306F, 0x3002)
    Test-StringEqual 'CJK name passes through unchanged' (Get-SafeFileName -Name $cjkName -MaxLength 120) $cjkName
    $rtlName = (New-Unicode @(0x200F)) + (New-Unicode @(0x05E9, 0x05DD) )
    Test-StringEqual 'RTL mark is preserved' (Get-SafeFileName -Name $rtlName -MaxLength 120) $rtlName
    $familyEmoji = [char]::ConvertFromUtf32(0x1F468) + (New-Unicode @(0x200D)) + [char]::ConvertFromUtf32(0x1F469)
    $emojiSafe = Get-SafeFileName -Name $familyEmoji -MaxLength 120
    Test-StringEqual 'ZWJ emoji sequence survives sanitising' $emojiSafe $familyEmoji
    $combining = 'e' + (New-Unicode @(0x0301))
    Test-StringEqual 'combining accent is not stripped' (Get-SafeFileName -Name $combining -MaxLength 120) $combining
    Test-StringEqual 'name of only invalid characters becomes empty' (Get-SafeFileName -Name '???***' -MaxLength 120) ''
    $longName = ('x' * 300)
    Test-StringEqual 'very long input is truncated to the limit' ([string](Get-SafeFileName -Name $longName -MaxLength 120).Length) '120'

    Test-StringEqual 'template tokens expand' (Expand-NameTemplate -Template '{translated} [{original}] {lang}' -Translated 'Hello' -Original 'Original' -Lang 'ja') 'Hello [Original] ja'
    Test-StringEqual 'empty template falls back to translation' (Expand-NameTemplate -Template '' -Translated 'Hello' -Original 'x' -Lang 'ja') 'Hello'
    Test-StringEqual 'valid template has no issues' ([string]@(Get-NameTemplateIssues -Template '{translated} [{original}] {lang}').Count) '0'
    Test-StringEqual 'blank template is allowed' ([string]@(Get-NameTemplateIssues -Template '   ').Count) '0'
    Test-StringEqual 'template without {translated} is flagged' ([string]@(Get-NameTemplateIssues -Template 'Episode').Count) '1'
    $tokenIssues = @(Get-NameTemplateIssues -Template '{translatd}')
    Test-StringEqual 'typo token is flagged (and missing translated)' ([string]$tokenIssues.Count) '2'
    Write-TestCheck 'typo message names the token' ([bool](@($tokenIssues | Where-Object { $_ -match '\{translatd\}' }).Count)) ($tokenIssues -join ' / ')

    Write-Host "Throttling and provider errors"
    Test-StringEqual 'first transient slowdown backs off 60s' ([string](Get-ThrottleDecision -ThrottleCount 1).DelayMs) '60000'
    Test-StringEqual 'second transient slowdown backs off 2m' ([string](Get-ThrottleDecision -ThrottleCount 2).DelayMs) '120000'
    Test-StringEqual 'third transient slowdown is capped at 3m' ([string](Get-ThrottleDecision -ThrottleCount 3).DelayMs) '180000'
    Write-TestCheck 'fourth slowdown trips the circuit breaker' ([bool](Get-ThrottleDecision -ThrottleCount 4).Fatal)
    Test-StringEqual 'backoff is capped at 3 minutes' ([string](Get-ThrottleDecision -ThrottleCount 8 -MaxThrottles 20).DelayMs) '180000'
    Write-TestCheck 'HTTP 503 is a retryable slowdown' ([bool](Test-ThrottleSignal -Status 503 -Message 'x'))
    Write-TestCheck 'HTTP 401 is not a slowdown' ([bool](-not (Test-ThrottleSignal -Status 401 -Message 'unauthorized')))
    $fatal429 = Get-ThrottleFatalMessage -Status 429 -Message 'Too Many Requests'
    Write-TestCheck 'HTTP 429 stops with actionable next steps' (($fatal429 -match 'HTTP 429') -and ($fatal429 -match 'Offline') -and ($fatal429 -match 'Request delay ms')) ([string]$fatal429)
    $fatalSorry = Get-ThrottleFatalMessage -Status 200 -Message 'Provider returned HTML instead of JSON (throttled).'
    Write-TestCheck 'Google Sorry page fails fast with an actionable message' (($fatalSorry -match 'throttling page') -and ($fatalSorry -match 'Offline') -and ($fatalSorry -match 'Request delay ms')) ([string]$fatalSorry)
    $fatalBusy = 'Translation provider stayed busy (4 slowdowns in 2 minutes). Cached results are kept; retry later, raise "Request delay ms", or switch provider.'
    Write-TestCheck 'Google Translate link carries the selected language pair' ((Get-GoogleTranslateUrl -SourceName 'Japanese' -TargetName 'German') -eq 'https://translate.google.com/?sl=ja&tl=de&op=translate') (Get-GoogleTranslateUrl -SourceName 'Japanese' -TargetName 'German')
    Write-TestCheck 'Google Translate link falls back to Auto-Detect and English' ((Get-GoogleTranslateUrl -SourceName 'Unknown' -TargetName 'Unknown') -eq 'https://translate.google.com/?sl=auto&tl=en&op=translate') (Get-GoogleTranslateUrl -SourceName 'Unknown' -TargetName 'Unknown')
    Write-TestCheck 'throttle stop is offered for Google only' ([bool]((Test-GoogleThrottleStop -Provider 'Google' -Message $fatal429) -and (Test-GoogleThrottleStop -Provider 'Google' -Message $fatalBusy) -and -not (Test-GoogleThrottleStop -Provider 'DeepL' -Message $fatal429) -and -not (Test-GoogleThrottleStop -Provider 'Google' -Message 'Authentication failed (HTTP 401). Check the API key.'))) 'provider check'
    Test-StringEqual 'HTTP 401 is an auth failure' (Get-ProviderFatalMessage -Status 401) 'Authentication failed (HTTP 401). Check the API key.'
    Write-TestCheck 'HTTP 400 is reported as a rejected request' ((Get-ProviderFatalMessage -Status 400) -match 'rejected')
    Write-TestCheck 'HTTP 456 is reported as a quota error' ((Get-ProviderFatalMessage -Status 456) -match 'quota')
    Test-StringEqual 'HTTP 500 stays retryable' (Get-ProviderFatalMessage -Status 500) ''
    $jitterOk = $true
    for ($i = 0; $i -lt 20; $i++) {
        $jitter = New-ThrottleJitter -DelayMs 10000
        if ($jitter -lt 0 -or $jitter -gt 2000) { $jitterOk = $false; break }
    }
    Write-TestCheck 'jitter stays within 20 percent' $jitterOk

    Write-Host "Release-tag segmentation"
    $segName = '[SubsPlease] One Piece - 1080p [x265]'
    $segments = Get-NameSegments -Name $segName -ProtectTags $true
    $joined = -join ($segments | ForEach-Object { $_.Text })
    Test-StringEqual 'segments reassemble exactly' $joined $segName
    $protected = @($segments | Where-Object { $_.Protected })
    Write-TestCheck 'brackets and resolution are protected' ($protected.Count -ge 2)
    $translatable = (@($segments | Where-Object { -not $_.Protected }) | ForEach-Object { $_.Text }) -join ''
    Write-TestCheck 'the title stays translatable' ($translatable -match 'One Piece')
    Write-TestCheck 'resolution stays protected' (($protected | ForEach-Object { $_.Text }) -contains '1080p')

    $episode = Get-NameSegments -Name 'Show.Name.S01E02.1080p.WEB-DL' -ProtectTags $true
    $episodeProtected = @($episode | Where-Object { $_.Protected } | ForEach-Object { $_.Text })
    Write-TestCheck 'S01E02 is protected' ($episodeProtected -contains 'S01E02')
    Write-TestCheck 'WEB-DL is protected' (($episodeProtected -contains 'WEB-DL') -or ($episodeProtected -contains 'WEBDL'))
    Write-TestCheck '1080p is protected' ($episodeProtected -contains '1080p')

    $noProtect = Get-NameSegments -Name $segName -ProtectTags $false
    Write-TestCheck 'switching protection off yields one segment' ((@($noProtect).Count -eq 1) -and (-not @($noProtect)[0].Protected))

    Write-Host "Provider response parsing"
    $googleFixture = @(
        @(
            @('What is your name?', 'Konnichiwa', $null, $null, 3, $null, $null, @(), @()),
            @($null, $null, $null, 'Kiminonaha.')
        ),
        $null,
        'ja'
    )
    $parsedGoogle = ConvertFrom-GoogleResponse -Response $googleFixture
    Test-StringEqual 'Google translation parsed' $parsedGoogle.Text 'What is your name?'
    Test-StringEqual 'Google detected language parsed' $parsedGoogle.Detected 'ja'
    $emptyGoogle = ConvertFrom-GoogleResponse -Response @()
    Test-StringEqual 'empty Google response yields empty text' $emptyGoogle.Text ''

    $deeplFixture = [pscustomobject]@{
        translations = @([pscustomobject]@{ text = 'Hallo'; detected_source_language = 'EN' })
    }
    $parsedDeepL = ConvertFrom-DeepLResponse -Response $deeplFixture
    Test-StringEqual 'DeepL translation parsed' $parsedDeepL.Text 'Hallo'
    Test-StringEqual 'DeepL detected language lowered' $parsedDeepL.Detected 'en'

    Write-Host "Batch transport and DeepL codes"
    $batchFixture = @(@('Annual report', 'fr'), @('Spirited Away', 'ja'))
    $parsedBatch = ConvertFrom-GoogleBatchResponse -Response $batchFixture
    Write-TestCheck 'batch response is valid for a pair list' ([bool]($parsedBatch -and $parsedBatch.Valid))
    Test-StringEqual 'batch response keeps one pair per name' ([string]@($parsedBatch.Items).Count) '2'
    Test-StringEqual 'batch response parses text and detected language' (([string]$parsedBatch.Items[1].Text) + '|' + [string]$parsedBatch.Items[1].Detected) 'Spirited Away|ja'
    Write-TestCheck 'batch response rejects HTML text' ($null -eq (ConvertFrom-GoogleBatchResponse -Response '<html>'))
    Write-TestCheck 'batch response rejects a malformed item' ($null -eq (ConvertFrom-GoogleBatchResponse -Response @([pscustomobject]@{ bad = 1 })))
    $chunkSource = @('aa', 'bb', 'cc', 'dd', 'ee')
    $chunks = @(Get-BatchTextChunks -Texts $chunkSource -MaxItems 2 -MaxEncodedLength 2500)
    Test-StringEqual 'batch chunks respect the item limit' ([string]$chunks.Count) '3'
    $chunkCounts = (@($chunks | ForEach-Object { @($_.Texts).Count }) -join ',')
    Test-StringEqual 'batch chunks split as 2,2,1' $chunkCounts '2,2,1'
    $lengthChunks = @(Get-BatchTextChunks -Texts @(('a' * 20), ('b' * 20), ('c' * 20), ('d' * 20), ('e' * 20)) -MaxItems 10 -MaxEncodedLength 50)
    $lengthCounts = (@($lengthChunks | ForEach-Object { @($_.Texts).Count }) -join ',')
    Test-StringEqual 'batch chunks respect the encoded URL budget' $lengthCounts '2,2,1'
    Test-StringEqual 'DeepL simplified Chinese target is ZH-HANS' (ConvertTo-DeepLCode -Code 'zh-CN' -AsTarget) 'ZH-HANS'
    Test-StringEqual 'DeepL traditional Chinese target is ZH-HANT' (ConvertTo-DeepLCode -Code 'zh-TW' -AsTarget) 'ZH-HANT'
    Test-StringEqual 'DeepL Chinese source is ZH' (ConvertTo-DeepLCode -Code 'zh-CN') 'ZH'
    Test-StringEqual 'DeepL English target is EN-US' (ConvertTo-DeepLCode -Code 'en' -AsTarget) 'EN-US'
    Test-StringEqual 'DeepL Portuguese target is PT-BR' (ConvertTo-DeepLCode -Code 'pt' -AsTarget) 'PT-BR'
    Test-StringEqual 'DeepL Hebrew code is HE' (ConvertTo-DeepLCode -Code 'iw') 'HE'
    Test-StringEqual 'DeepL Norwegian code is NB' (ConvertTo-DeepLCode -Code 'no') 'NB'
    Test-StringEqual 'DeepL does not map Tagalog to Indonesian' (ConvertTo-DeepLCode -Code 'tl') 'TL'

    Write-Host "Glossary"
    $glossary = @(
        [pscustomobject]@{ Source = 'One Piece'; Target = 'One Piece'; CaseSensitive = $false }
        [pscustomobject]@{ Source = 'Nakama'; Target = 'Crewmate'; CaseSensitive = $false }
    )
    Test-StringEqual 'exact glossary hit' (Find-GlossaryTerm -Text 'one piece' -Glossary $glossary) 'One Piece'
    Test-StringEqual 'glossary expansion inside text' (Expand-Glossary -Text 'The nakama are here' -Glossary $glossary) 'The Crewmate are here'
    Test-StringEqual 'unknown term passes through' (Expand-Glossary -Text 'Something else' -Glossary $glossary) 'Something else'
    Test-StringEqual 'glossary replaces every occurrence' (Expand-Glossary -Text 'Nakama and nakama' -Glossary $glossary) 'Crewmate and Crewmate'

    # A shorter term must not win over a longer one that starts with it, and a
    # replacement must not be replaced again by the next term in the file.
    $glossaryOrder = @(
        [pscustomobject]@{ Source = 'Show';      Target = 'serial';  CaseSensitive = $false }
        [pscustomobject]@{ Source = 'Show Name'; Target = 'tytul';   CaseSensitive = $false }
    )
    Test-StringEqual 'glossary prefers the longer term' (Expand-Glossary -Text 'Show Name' -Glossary $glossaryOrder) 'tytul'
    Test-StringEqual 'shorter term still applies alone' (Expand-Glossary -Text 'Show' -Glossary $glossaryOrder) 'serial'
    $glossaryChain = @(
        [pscustomobject]@{ Source = 'Nakama';   Target = 'Crewmate'; CaseSensitive = $false }
        [pscustomobject]@{ Source = 'Crewmate'; Target = 'Shipmate'; CaseSensitive = $false }
    )
    Test-StringEqual 'glossary does not chain its own output' (Expand-Glossary -Text 'Nakama' -Glossary $glossaryChain) 'Crewmate'
    $glossaryMixed = @(
        [pscustomobject]@{ Source = 'Senpai'; Target = 'Senpai'; CaseSensitive = $true }
        [pscustomobject]@{ Source = 'Nakama'; Target = 'Crewmate'; CaseSensitive = $false }
    )
    Test-StringEqual 'case-sensitive term ignores other case' (Expand-Glossary -Text 'senpai' -Glossary $glossaryMixed) 'senpai'
    Test-StringEqual 'case-sensitive term matches its own case' (Expand-Glossary -Text 'Senpai' -Glossary $glossaryMixed) 'Senpai'
    Test-StringEqual 'mixed glossary keeps ignoring case' (Expand-Glossary -Text 'NAKAMA' -Glossary $glossaryMixed) 'Crewmate'

    $quotedFields = @(Split-GlossaryFields -Line '"One, Two",Target,"a ""quote"""' -Delimiter ',')
    Test-StringEqual 'glossary parser keeps commas inside quotes' ([string]$quotedFields.Count) '3'
    Test-StringEqual 'glossary parser unquotes doubled quotes' $quotedFields[2] 'a "quote"'
    Test-StringEqual 'glossary writer quotes fields with commas' (ConvertTo-GlossaryCsvLine -Source 'One, Two' -Target 'Ziel' -CaseSensitive $true) '"One, Two",Ziel,true'
    $mergedTerms = @(Merge-GlossaryTerm -Terms @([pscustomobject]@{ Source = 'Alpha'; Target = 'Alt'; CaseSensitive = $false }) -Source 'alpha' -Target 'Neu' -CaseSensitive $true)
    Test-StringEqual 'glossary merge updates a source ignoring case' (([string]$mergedTerms.Count) + '|' + [string]$mergedTerms[0].Target + '|' + [string]$mergedTerms[0].CaseSensitive) '1|Neu|True'
    $glossaryTestPath = Join-Path ([System.IO.Path]::GetTempPath()) ('tn-glossary-' + [guid]::NewGuid().ToString('N') + '.csv')
    try {
        Save-GlossaryTerms -Path $glossaryTestPath -Terms @([pscustomobject]@{ Source = 'One, Two'; Target = 'Eins, Zwei'; CaseSensitive = $false }) -Preamble @('# header')
        $roundTerms = @(Import-Glossary -Path $glossaryTestPath)
        Test-StringEqual 'glossary csv round-trips a quoted term' (([string]$roundTerms.Count) + '|' + $roundTerms[0].Source + '|' + $roundTerms[0].Target) '1|One, Two|Eins, Zwei'
        $savedText = [System.IO.File]::ReadAllText($glossaryTestPath)
        Write-TestCheck 'glossary save keeps the existing header' ($savedText -match '^# header')
    } finally {
        if (Test-Path -LiteralPath $glossaryTestPath) { Remove-Item -LiteralPath $glossaryTestPath -Force -ErrorAction SilentlyContinue }
    }

    Write-Host "Relative paths"
    Test-StringEqual 'relative path strips the root' (ConvertTo-RelativePath -Path 'C:\A\b\c' -Root 'C:\A') 'b\c'
    Test-StringEqual 'root matches itself' (ConvertTo-RelativePath -Path 'C:\A' -Root 'C:\A') '.'
    Test-StringEqual 'sibling with a shared prefix is not rewritten' (ConvertTo-RelativePath -Path 'C:\AB\x' -Root 'C:\A') 'C:\AB\x'

    $testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('translate-names-selftest-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -ItemType Directory -Path $testRoot -Force
    try {
        Write-Host "Rename planner"
        $null = New-TestFile -Directory $testRoot -Name 'alpha.txt'
        $null = New-TestFile -Directory $testRoot -Name 'beta.txt'
        $simpleItems = @(
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'alpha.txt'); NewName = 'Gamma.txt'; IsContainer = $false; Depth = 1 }
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'beta.txt'); NewName = 'Delta.txt'; IsContainer = $false; Depth = 1 }
        )
        $simplePlan = Get-RenamePlan -Items $simpleItems -AutoSuffix $true
        Test-StringEqual 'simple plan covers every item' ([string]$simplePlan.Count) '2'
        Test-StringEqual 'simple plan keeps the requested leaf' ([System.IO.Path]::GetFileName($simplePlan[0].Target)) 'Gamma.txt'

        $null = New-TestFile -Directory $testRoot -Name 'existing.txt'
        $null = New-TestFile -Directory $testRoot -Name 'collide.txt'
        $collideItems = @(
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'collide.txt'); NewName = 'existing.txt'; IsContainer = $false; Depth = 1 }
        )
        $collidePlan = Get-RenamePlan -Items $collideItems -AutoSuffix $true
        Test-StringEqual 'on-disk collision gets a suffix' ([System.IO.Path]::GetFileName($collidePlan[0].Target)) 'existing (1).txt'
        Test-StringEqual 'suffixed collision is annotated' $collidePlan[0].Note 'Collision resolved with suffix'
        $strictPlan = Get-RenamePlan -Items $collideItems -AutoSuffix $false
        Write-TestCheck 'strict mode blocks instead of renaming over a file' ([bool]$strictPlan[0].IsBlocked)

        $null = New-TestFile -Directory $testRoot -Name 'chain-a.txt'
        $null = New-TestFile -Directory $testRoot -Name 'chain-b.txt'
        $chainItems = @(
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'chain-a.txt'); NewName = 'chain-b.txt'; IsContainer = $false; Depth = 1 }
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'chain-b.txt'); NewName = 'chain-c.txt'; IsContainer = $false; Depth = 1 }
        )
        $chainPlan = Get-RenamePlan -Items $chainItems -AutoSuffix $false
        $firstSource = [System.IO.Path]::GetFileName($chainPlan[0].Source)
        Test-StringEqual 'chains are ordered so the target is free first' $firstSource 'chain-b.txt'
        Write-TestCheck 'chain needs no suffix' ([bool]$chainPlan[1].Target)

        $null = New-TestFile -Directory $testRoot -Name 'swap-a.txt'
        $null = New-TestFile -Directory $testRoot -Name 'swap-b.txt'
        $swapItems = @(
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'swap-a.txt'); NewName = 'swap-b.txt'; IsContainer = $false; Depth = 1 }
            [pscustomobject]@{ FullPath = (Join-Path $testRoot 'swap-b.txt'); NewName = 'swap-a.txt'; IsContainer = $false; Depth = 1 }
        )
        $swapPlan = Get-RenamePlan -Items $swapItems -AutoSuffix $true
        $swapTargets = @($swapPlan | ForEach-Object { $_.Target })
        Write-TestCheck 'swap cycle terminates with two distinct targets' (($swapTargets.Count -eq 2) -and ($swapTargets[0] -ne $swapTargets[1]))

        $subFolder = New-TestFolder -Directory $testRoot -Name 'Sub'
        $null = New-TestFile -Directory $subFolder -Name 'inside.txt'
        $deepItems = @(
            [pscustomobject]@{ FullPath = $subFolder; NewName = 'Folder'; IsContainer = $true; Depth = 1 }
            [pscustomobject]@{ FullPath = (Join-Path $subFolder 'inside.txt'); NewName = 'outside.txt'; IsContainer = $false; Depth = 2 }
        )
        $deepPlan = Get-RenamePlan -Items $deepItems -AutoSuffix $true
        Test-StringEqual 'children are planned before their parent' ([System.IO.Path]::GetFileName($deepPlan[0].Source)) 'inside.txt'

        Write-Host "Planner at scale"
        # Regression guard for the scheduler: it used to rescan every row for
        # every step, so 2 000 rows took 17 s and a 20 000-row folder froze for
        # tens of minutes. The bound is deliberately generous - it only has to
        # catch a return to quadratic behaviour (5 000 rows would take > 100 s).
        $scaleCount = 5000
        $scaleItems = New-Object 'object[]' $scaleCount
        for ($i = 0; $i -lt $scaleCount; $i++) {
            $scaleItems[$i] = [pscustomobject]@{
                FullPath    = ($testRoot + ('\scale{0:D5}.txt' -f $i))
                NewName     = ('Renamed {0:D5}.txt' -f $i)
                IsContainer = $false
                Depth       = 1
            }
        }
        $scaleTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $scalePlan = @(Get-RenamePlan -Items $scaleItems -AutoSuffix $true -NoDiskCheck)
        $scaleTimer.Stop()
        Test-StringEqual 'planner covers every row at 5,000 items' ([string]$scalePlan.Count) ([string]$scaleCount)
        Write-TestCheck 'planner stays linear at 5,000 items (< 2000 ms)' ($scaleTimer.ElapsedMilliseconds -lt 2000) ("{0} ms" -f $scaleTimer.ElapsedMilliseconds)
        $scaleTargets = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($entry in $scalePlan) { [void]$scaleTargets.Add([string]$entry.Target) }
        Test-StringEqual 'planner keeps every target distinct at scale' ([string]$scaleTargets.Count) ([string]$scaleCount)

        Write-Host "Journaled rename round-trip"
        $roundDir = New-TestFolder -Directory $testRoot -Name 'roundtrip'
        $null = New-TestFile -Directory $roundDir -Name 'first.txt'
        $null = New-TestFile -Directory $roundDir -Name 'second.txt'
        $oldJournalPath = $script:JournalPath
        $script:JournalPath = Join-Path $testRoot 'roundtrip-journal.jsonl'
        $roundBatch = [guid]::NewGuid().ToString('N')
        $r1 = Invoke-PlannedRename -SourcePath (Join-Path $roundDir 'first.txt') -TargetPath (Join-Path $roundDir 'First.txt') -IsContainer $false -BatchId $roundBatch
        $r2 = Invoke-PlannedRename -SourcePath (Join-Path $roundDir 'second.txt') -TargetPath (Join-Path $roundDir 'Second.txt') -IsContainer $false -BatchId $roundBatch
        Write-TestCheck 'planned renames succeed' ([bool]($r1.Ok -and $r2.Ok))
        Write-TestCheck 'renamed files exist' ((Test-Path -LiteralPath (Join-Path $roundDir 'First.txt')) -and (Test-Path -LiteralPath (Join-Path $roundDir 'Second.txt')))

        $pending = @(Get-PendingJournalBatches -Records (Get-JournalRecords))
        Test-StringEqual 'journal records one pending batch' ([string]$pending.Count) '1'
        Test-StringEqual 'journal records both renames' ([string]$pending[0].Entries.Count) '2'

        # Undo newest-first, exactly as Start-UndoJob orders it.
        $undo1 = Invoke-PlannedUndo -Entry $pending[0].Entries[1]
        $undo2 = Invoke-PlannedUndo -Entry $pending[0].Entries[0]
        Write-TestCheck 'planned undos succeed' ([bool]($undo1.Ok -and $undo2.Ok))
        $restoredNames = @(Get-ChildItem -LiteralPath $roundDir -File | ForEach-Object { $_.Name })
        Write-TestCheck 'original names restored (case exact)' (
            ($restoredNames -ccontains 'first.txt') -and ($restoredNames -ccontains 'second.txt') -and -not ($restoredNames -ccontains 'First.txt')
        ) ($restoredNames -join ',')

        $pending = @(Get-PendingJournalBatches -Records (Get-JournalRecords))
        Test-StringEqual 'journal is empty after a full undo' ([string]$pending.Count) '0'

        $null = New-TestFile -Directory $roundDir -Name 'casefile.txt'
        $caseResult = Invoke-PlannedRename -SourcePath (Join-Path $roundDir 'casefile.txt') -TargetPath (Join-Path $roundDir 'CASEFILE.TXT') -IsContainer $false -BatchId $roundBatch
        $caseLeaf = [System.IO.Path]::GetFileName((Get-ChildItem -LiteralPath $roundDir -File | Where-Object { $_.Name -like 'casefile*' } | Select-Object -First 1).FullName)
        Write-TestCheck 'case-only rename works and keeps the requested case' ([bool]($caseResult.Ok -and $caseLeaf -ceq 'CASEFILE.TXT')) ("leaf='" + $caseLeaf + "'")

        $folderToMove = New-TestFolder -Directory $roundDir -Name 'Fold'
        $null = New-TestFile -Directory $folderToMove -Name 'inner.txt'
        $folderResult = Invoke-PlannedRename -SourcePath $folderToMove -TargetPath (Join-Path $roundDir 'Folder') -IsContainer $true -BatchId $roundBatch
        Write-TestCheck 'folder rename moves the subtree' ([bool]($folderResult.Ok -and (Test-Path -LiteralPath (Join-Path $roundDir 'Folder\inner.txt'))))

        $script:JournalPath = $oldJournalPath

        Write-Host "Undo journal"
        $oldJournal = $script:JournalPath
        $script:JournalPath = Join-Path $testRoot 'journal.jsonl'
        $batchId = [guid]::NewGuid().ToString('N')
        $renameId1 = [guid]::NewGuid().ToString('N')
        $renameId2 = [guid]::NewGuid().ToString('N')
        $null = Add-JournalRecord @{ op = 'rename'; id = $renameId1; batch = $batchId; dir = $testRoot; from = 'one.txt'; to = 'One.txt'; folder = $false; ts = '2026-01-01 00:00:00' }
        $null = Add-JournalRecord @{ op = 'rename'; id = $renameId2; batch = $batchId; dir = $testRoot; from = 'two.txt'; to = 'Two.txt'; folder = $false; ts = '2026-01-01 00:00:01' }
        $journalRecords = Get-JournalRecords
        Test-StringEqual 'journal records round-trip' ([string]$journalRecords.Count) '2'
        $batches = Get-PendingJournalBatches -Records $journalRecords
        Test-StringEqual 'journal groups one batch' ([string]@($batches).Count) '1'
        Test-StringEqual 'journal batch holds both renames' ([string]@($batches)[0].Entries.Count) '2'
        $null = Add-JournalRecord @{ op = 'undo'; id = $renameId1 }
        $batches = Get-PendingJournalBatches -Records (Get-JournalRecords)
        Test-StringEqual 'undone rename leaves the pending set' ([string]@($batches)[0].Entries.Count) '1'
        $null = Add-JournalRecord @{ op = 'cancel'; id = $renameId2 }
        $batches = Get-PendingJournalBatches -Records (Get-JournalRecords)
        Test-StringEqual 'cancelled rename leaves the pending set' ([string]@($batches).Count) '0'
        Compress-Journal
        Test-StringEqual 'compressing an empty journal removes the file' ([string](Test-Path -LiteralPath $script:JournalPath)) 'False'
        $script:JournalPath = $oldJournal

        Write-Host "Corrupt data handling"
        $oldWarningPreference = $WarningPreference
        $WarningPreference = 'SilentlyContinue'
        $savedSettingsPath = $script:SettingsPath
        $savedCachePath    = $script:CachePath

        $script:SettingsPath = Join-Path $testRoot 'settings.json'
        [System.IO.File]::WriteAllText($script:SettingsPath, '{ this is not json', (New-Object System.Text.UTF8Encoding($false)))
        $brokenSettings = Import-Settings
        Test-StringEqual 'corrupt settings fall back to defaults' ([string]$brokenSettings.TargetLanguage) 'English'
        Test-StringEqual 'defaults still expose every settings key' ([string]@($brokenSettings.Keys).Count) ([string]@($script:DefaultSettings.Keys).Count)

        Set-ContentAtomic -Path $script:SettingsPath -Content '{"TargetLanguage":"German","UiMode":"Bogus","MaxDepth":-5}'
        $partialSettings = Import-Settings
        Test-StringEqual 'valid partial settings are applied' ([string]$partialSettings.TargetLanguage) 'German'
        Write-TestCheck 'unknown and removed settings keys are ignored' (-not $partialSettings.ContainsKey('UiMode'))
        Test-StringEqual 'negative max depth is normalised' ([string]$partialSettings.MaxDepth) '0'

        $script:CachePath = Join-Path $testRoot 'cache.json'
        [System.IO.File]::WriteAllText($script:CachePath, 'not json at all', (New-Object System.Text.UTF8Encoding($false)))
        $brokenCache = Import-TranslationCache
        Test-StringEqual 'corrupt translation cache is ignored' ([string]$brokenCache.Count) '0'

        Set-ContentAtomic -Path $script:CachePath -Content '{"Google|auto|en|hello":{"t":"Hallo","d":"de"}}'
        $goodCache = Import-TranslationCache
        Test-StringEqual 'valid cache entries are read back' ([string]$goodCache['Google|auto|en|hello'].Text) 'Hallo'

        $script:SettingsPath = $savedSettingsPath
        $script:CachePath    = $savedCachePath

        # Two pending apply batches: the newest one must be exposed for undo.
        $script:JournalPath = Join-Path $testRoot 'multi-batch.jsonl'
        $batchA = [guid]::NewGuid().ToString('N')
        $batchB = [guid]::NewGuid().ToString('N')
        $null = Add-JournalRecord @{ op = 'rename'; id = [guid]::NewGuid().ToString('N'); batch = $batchA; dir = $testRoot; from = 'a1.txt'; to = 'A1.txt'; folder = $false; ts = '2026-01-01 00:00:00' }
        $null = Add-JournalRecord @{ op = 'rename'; id = [guid]::NewGuid().ToString('N'); batch = $batchB; dir = $testRoot; from = 'b1.txt'; to = 'B1.txt'; folder = $false; ts = '2026-01-02 00:00:00' }
        $batches = @(Get-PendingJournalBatches -Records (Get-JournalRecords))
        Test-StringEqual 'two apply batches are tracked' ([string]$batches.Count) '2'
        Test-StringEqual 'newest batch is ordered last' ([string]$batches[1].Entries[0].BatchId) $batchB
        Test-StringEqual 'oldest batch is ordered first' ([string]$batches[0].Entries[0].BatchId) $batchA

        # Journal corruption: garbage and null lines must be skipped harmlessly.
        [System.IO.File]::AppendAllText($script:JournalPath, "{broken json`n", (New-Object System.Text.UTF8Encoding($false)))
        [System.IO.File]::AppendAllText($script:JournalPath, 'null' + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false)))
        Test-StringEqual 'malformed journal lines are skipped' ([string]@(Get-JournalRecords).Count) '2'

        $script:JournalPath = $oldJournal
        $WarningPreference = $oldWarningPreference
    } finally {
        if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue }
    }

    Write-Host ''
    if ($script:TestFailed -gt 0) {
        Write-Host ("FAILED: {0} passed, {1} failed" -f $script:TestPassed, $script:TestFailed) -ForegroundColor Red
        foreach ($failure in $script:TestFailures) { Write-Host ("  - {0}" -f $failure) -ForegroundColor Red }
    } else {
        Write-Host ("OK: {0} checks passed" -f $script:TestPassed) -ForegroundColor Green
    }
    return $script:TestFailed
}

function Invoke-HeadlessPlan {
    param([string]$Folder, [string]$OutCsv, [switch]$Offline)

    $rootPath = [System.IO.Path]::GetFullPath(([string]$Folder).Trim().Trim('"'))
    if (-not (Test-Path -LiteralPath $rootPath -PathType Container)) {
        throw "Not a folder: $rootPath"
    }

    $settings = Import-Settings
    $glossary = Import-Glossary
    $cache    = Import-TranslationCache
    $cacheBaseline = $cache.Count

    $fromName = if ($From) { $From } else { [string]$settings.SourceLanguage }
    $toName   = if ($To) { $To } else { [string]$settings.TargetLanguage }
    $fromKey  = @($script:LangMap.Keys | Where-Object { $_ -ieq $fromName }) | Select-Object -First 1
    $toKey    = @($script:LangMap.Keys | Where-Object { $_ -ieq $toName }) | Select-Object -First 1
    if (-not $fromKey) { throw "Unknown source language '$fromName'." }
    if (-not $toKey)   { throw "Unknown target language '$toName'." }

    $excludeFolders = @([string]$settings.ExcludeFolders -split '[;]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $skipExtensions = @([string]$settings.SkipExtensions -split '[,;\s]+' | ForEach-Object { $_.Trim().TrimStart('.').ToLowerInvariant() } | Where-Object { $_ })

    $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    $ctx = [hashtable]::Synchronized(@{
        Roots             = @($rootPath)
        MultiRoot         = $false
        Recurse           = [bool]$settings.Recurse
        IncludeFiles      = [bool]$settings.IncludeFiles
        IncludeFolders    = [bool]$settings.IncludeFolders
        IncludeHidden     = [bool]$settings.IncludeHidden
        SkipIfTargetLang  = [bool]$settings.SkipIfTargetLang
        ExcludePattern    = [string]$settings.ExcludePattern
        ExcludeFolders    = $excludeFolders
        SkipExtensions    = $skipExtensions
        MaxDepth          = [int]$settings.MaxDepth
        Template          = [string]$settings.Template
        CaseMode          = [string]$settings.CaseMode
        MaxNameLength     = [int]$settings.MaxNameLength
        DelayMs           = if ($Offline) { 0 } else { [int]$settings.DelayMs }
        Provider          = [string]$settings.Provider
        ApiKey            = ''
        From              = [string]$script:LangMap[$fromKey]
        To                = [string]$script:LangMap[$toKey]
        Cache             = $cache
        HelperSource      = $script:HelperSource
        Queue             = $queue
        ListOnly          = $false
        Cancel            = $false
        Done              = $false
        FatalError        = $null
        Total             = 0
        ProtectTags       = [bool]$settings.ProtectTags
        Glossary          = $glossary
        NoNetwork         = [bool]$Offline
        BatchRequests     = ([bool]$settings.BatchRequests -and -not $Offline)
        BatchDisabled     = $false
        ConsecutiveFailures = 0
        Lock              = (New-Object object)
        Processed         = 0
        WorkersRemaining  = 1
        NextRequestAt     = [DateTime]::MinValue
        ThrottleCount     = 0
        ThrottleUntil     = [DateTime]::MinValue
        ThrottleWindowStart = $null
        SuccessSinceThrottle = 0
        LastThrottleReason = ''
    })

    & $script:ScanWorker $ctx

    $items = New-Object System.Collections.Generic.List[object]
    $fatal = $null
    $message = $null
    while ($ctx.Queue.TryDequeue([ref]$message)) {
        switch ($message.Kind) {
            'Item' { $items.Add($message) }
        }
    }
    $fatal = $ctx.FatalError

    $planInput = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) {
        if ($item.State -eq 'Unchanged' -or $item.State -eq 'Failed' -or $item.State -eq 'Queued') { continue }
        if ([string]::Equals([string]$item.NewName, [string]$item.Original, [StringComparison]::Ordinal)) { continue }
        $planInput.Add([pscustomobject]@{
            FullPath    = $item.FullPath
            NewName     = [string]$item.NewName
            IsContainer = [bool]$item.IsContainer
            Depth       = [int]$item.Depth
        })
    }

    $plan = @()
    if ($planInput.Count -gt 0) {
        $plan = @(Get-RenamePlan -Items $planInput.ToArray() -AutoSuffix ([bool]$settings.AutoSuffix))
    }
    $planBySource = @{}
    foreach ($entry in $plan) { $planBySource[([string]$entry.Source).ToLowerInvariant()] = $entry }

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) {
        $entry = $planBySource[([string]$item.FullPath).ToLowerInvariant()]
        $final = if ($entry -and $entry.Target) { [System.IO.Path]::GetFileName($entry.Target) } else { '' }
        $status = [string]$item.State
        $note = ''
        if ($entry) { $note = [string]$entry.Note }
        if ($entry -and $entry.IsBlocked) { $status = 'Conflict' }
        if ($status -eq 'Skipped (offline)') { $note = 'offline: not translated' }
        $rows.Add([pscustomobject]@{
            Type         = if ($item.IsContainer) { 'Folder' } else { 'File' }
            RelativeDir  = [string]$item.RelativeDir
            OriginalName = [string]$item.Original
            ProposedName = [string]$item.NewName
            FinalName    = $final
            Language     = [string]$item.Detected
            Status       = $status
            Note         = $note
            FullPath     = [string]$item.FullPath
        })
    }

    $targetCsv = if ($OutCsv) { [System.IO.Path]::GetFullPath($OutCsv) } else { Join-Path $script:DataDir 'translate-names-plan.csv' }
    $rows | Export-Csv -LiteralPath $targetCsv -NoTypeInformation -Encoding UTF8

    # Plans used to read cache.json but never write it, so every run translated
    # the same names again. Save new entries after an online plan; offline plans
    # write nothing.
    if (-not $Offline -and $cache.Count -ne $cacheBaseline) {
        Export-TranslationCache -Cache $cache
    }

    if (-not $Quiet) {
        Write-Host ("Plan for {0}" -f $rootPath) -ForegroundColor Cyan
        Write-Host ("  scanned: {0}  to rename: {1}  conflicts: {2}" -f $items.Count, $planInput.Count, @($plan | Where-Object { $_.IsBlocked }).Count)
        Write-Host ("  csv: {0}" -f $targetCsv) -ForegroundColor DarkGray
    }
    if ($fatal) {
        # Always report a stop on standard error, even with -Quiet, so scripts
        # see the reason next to exit code 2.
        [Console]::Error.WriteLine("Translation stopped: $fatal")
        return 2
    }
    return 0
}

if ($SelfTest) {
    $failures = Invoke-SelfTest
    exit ([int]$failures)
}
if ($Plan) {
    try {
        exit (Invoke-HeadlessPlan -Folder $Plan -OutCsv $PlanOut -Offline:$NoNetwork)
    } catch {
        Write-Error $_.Exception.Message
        exit 2
    }
}

#endregion

#region ---------------------------------------------------------- State

$script:Settings       = Import-Settings
$script:Cache          = $null
$script:CacheLoaded    = $false
$script:CacheLoadedCount = 0
Write-BootLog 'state-loaded'
$script:Glossary       = Import-Glossary
$script:RecentFolders  = @()
if ($script:Settings.RecentFolders) {
    $script:RecentFolders = @(@($script:Settings.RecentFolders) | Where-Object { $_ } | ForEach-Object { [string]$_ } | Select-Object -First 8)
}
$script:PathComboUpdating = $false
$script:PreviewItems   = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
$script:UndoJournal    = New-Object System.Collections.Generic.List[object]
$script:UndoBatches    = @()
$script:FinalPlan      = @()
$script:GlossaryPattern = $null
$script:GlossaryRevision = 0
$script:LastExplicitSource = ''
$script:ScanNotice = ''
# target path -> plan entry, so a single-row edit can tell in one lookup whether
# its new name is free without re-planning the whole queue.
$script:PlanIndex      = $null
$script:InstanceMutex  = $null
$script:SortColumn     = -1
$script:SortOrder      = [System.Windows.Forms.SortOrder]::Ascending
$script:Context        = $null
$script:Runspace       = $null
$script:PowerShell     = $null
$script:AsyncHandle    = $null
$script:Workers        = @()
$script:ScanRoot       = ''
# Every path the next preview will scan: one folder in the common case, or the
# whole set from a multi-select drop (folders and single files). Empty means
# "just what the folder box says".
$script:ScanRoots      = @()
$script:ScanMultiRoot  = $false
$script:Job            = $null
$script:Brushes        = @{}
$script:Busy           = $false
$script:BusyActivity   = ''

function Get-ThemeBrush {
    param([System.Drawing.Color]$Color)
    $key = $Color.ToArgb().ToString()
    if (-not $script:Brushes.ContainsKey($key)) {
        $script:Brushes[$key] = New-Object System.Drawing.SolidBrush($Color)
    }
    return $script:Brushes[$key]
}

#endregion

#region ---------------------------------------------------------- Control factories

function New-PlainLabel {
    # QuietLabel ignores double-click: Windows copies a stock Label's text to
    # the clipboard on double-click (SS_NOTIFY static behavior since Vista).
    if ($script:InteropReady) { return New-Object TranslateNames.QuietLabel }
    return New-Object System.Windows.Forms.Label
}

function New-ThemedLabel {
    param([string]$Text, [switch]$Bold, [switch]$Subtle)
    $label = New-PlainLabel
    $label.Text      = $Text
    $label.AutoSize  = $true
    $label.Anchor    = 'Left'
    $label.ForeColor = if ($Subtle) { $script:Theme.Subtle } else { $script:Theme.Foreground }
    $label.Margin    = New-Object System.Windows.Forms.Padding(0, (Scale-Px 5), (Scale-Px 10), (Scale-Px 4))
    if ($Bold) { $label.Font = New-Object System.Drawing.Font('Segoe UI', 9.75, [System.Drawing.FontStyle]::Bold) }
    return $label
}

function New-ThemedTextBox {
    param([string]$Text = '', [switch]$Password)
    $box = New-Object System.Windows.Forms.TextBox
    $box.Text        = $Text
    $box.Dock        = 'Fill'
    $box.BorderStyle = 'FixedSingle'
    $box.BackColor   = $script:Theme.ControlBack
    $box.ForeColor   = $script:Theme.ControlFore
    $box.Margin      = New-Object System.Windows.Forms.Padding(0, (Scale-Px 4), (Scale-Px 12), (Scale-Px 4))
    if ($Password) { $box.UseSystemPasswordChar = $true }
    return $box
}

function New-ThemedCombo {
    param([string[]]$Items, [string]$Selected)
    $combo = New-Object System.Windows.Forms.ComboBox
    $combo.DropDownStyle    = 'DropDownList'
    $combo.FlatStyle        = 'Flat'
    $combo.Dock             = 'Fill'
    $combo.BackColor        = $script:Theme.ControlBack
    $combo.ForeColor        = $script:Theme.ControlFore
    $combo.Margin           = New-Object System.Windows.Forms.Padding(0, (Scale-Px 3), (Scale-Px 12), (Scale-Px 3))
    $combo.IntegralHeight   = $false
    $combo.MaxDropDownItems = 18
    [void]$combo.Items.AddRange([object[]]$Items)
    if ($Selected -and $combo.Items.Contains($Selected)) { $combo.SelectedItem = $Selected }
    elseif ($combo.Items.Count -gt 0) { $combo.SelectedIndex = 0 }
    return $combo
}

function New-ThemedCheckBox {
    param([string]$Text, [bool]$Checked)
    $check = New-Object System.Windows.Forms.CheckBox
    $check.Text      = $Text
    $check.Checked   = $Checked
    $check.AutoSize  = $true
    $check.Anchor    = 'Left'
    $check.ForeColor = $script:Theme.Foreground
    $check.BackColor = [System.Drawing.Color]::Transparent
    $check.Margin    = New-Object System.Windows.Forms.Padding(0, (Scale-Px 4), (Scale-Px 12), (Scale-Px 4))
    return $check
}

function New-ThemedNumeric {
    param([int]$Value, [int]$Minimum, [int]$Maximum, [int]$Increment = 1, [int]$Width = 90)
    $numeric = if ($script:InteropReady) {
        New-Object TranslateNames.WheelNumericUpDown
    } else {
        New-Object System.Windows.Forms.NumericUpDown
    }
    $numeric.Minimum     = $Minimum
    $numeric.Maximum     = $Maximum
    $numeric.Increment   = $Increment
    $numeric.Value       = [Math]::Max($Minimum, [Math]::Min($Maximum, $Value))
    $numeric.BorderStyle = 'FixedSingle'
    $numeric.BackColor   = $script:Theme.ControlBack
    $numeric.ForeColor   = $script:Theme.ControlFore
    $numeric.Width       = (Scale-Px $Width)
    $numeric.Anchor      = 'Left'
    $numeric.Margin      = New-Object System.Windows.Forms.Padding(0, (Scale-Px 3), (Scale-Px 12), (Scale-Px 3))
    return $numeric
}

function Blend-Color {
    param([System.Drawing.Color]$From, [System.Drawing.Color]$To, [double]$Amount)
    if ($Amount -lt 0) { $Amount = 0 }
    if ($Amount -gt 1) { $Amount = 1 }
    $r = [int][Math]::Round($From.R + ($To.R - $From.R) * $Amount)
    $g = [int][Math]::Round($From.G + ($To.G - $From.G) * $Amount)
    $b = [int][Math]::Round($From.B + ($To.B - $From.B) * $Amount)
    return [System.Drawing.Color]::FromArgb($r, $g, $b)
}

function Get-ButtonStyle {
    param([System.Drawing.Color]$Accent)
    $disabledFill = if ($script:IsDark) { New-Rgb 42 45 51 } else { New-Rgb 228 231 236 }
    $disabledText = if ($script:IsDark) { New-Rgb 102 108 117 } else { New-Rgb 152 162 179 }
    if ($Accent.ToArgb() -eq $script:AccentNeutral.ToArgb()) {
        return @{
            Back = $script:Theme.Surface; Fore = $script:Theme.Foreground
            Hover = $script:Theme.HoverSurface; Down = $script:Theme.PressedSurface
            Outlined = $true; Outline = $script:Theme.Border
            Disabled = $disabledFill; DisabledText = $disabledText
        }
    }
    $white = [System.Drawing.Color]::White
    $black = [System.Drawing.Color]::Black
    $hoverTarget = if ($script:IsDark) { $white } else { $black }
    return @{
        Back = $Accent; Fore = $white
        Hover = (Blend-Color -From $Accent -To $hoverTarget -Amount 0.16)
        Down  = (Blend-Color -From $Accent -To $black       -Amount 0.16)
        Outlined = $false; Outline = $Accent
        Disabled = $disabledFill; DisabledText = $disabledText
    }
}

function New-AccentButton {
    param([string]$Text, [System.Drawing.Color]$Accent, [int]$Width = 120, [switch]$Disabled, [switch]$FitText)
    $style = Get-ButtonStyle -Accent $Accent
    $interop = [bool]$script:InteropReady
    $button = if ($interop) { New-Object TranslateNames.ModernButton } else { New-Object System.Windows.Forms.Button }
    $button.Text        = $Text
    $button.AutoSize    = $true
    $button.AutoSizeMode = 'GrowAndShrink'
    $height = if ($interop) { Scale-Px 36 } else { Scale-Px 32 }
    $button.MinimumSize = New-Object System.Drawing.Size((Scale-Px $Width), $height)
    $button.Padding     = New-Object System.Windows.Forms.Padding((Scale-Px 14), (Scale-Px 4), (Scale-Px 14), (Scale-Px 4))
    $button.Margin      = New-Object System.Windows.Forms.Padding(0, 0, (Scale-Px 8), 0)
    $button.Enabled     = -not $Disabled
    $button.BackColor   = $style.Back
    $button.ForeColor   = $style.Fore
    $button.UseVisualStyleBackColor = $false
    if ($interop) {
        $button.CornerRadius      = [int](Scale-Px 6)
        $button.Outlined          = [bool]$style.Outlined
        $button.OutlineColor      = $style.Outline
        $button.HoverColor        = $style.Hover
        $button.DownColor         = $style.Down
        $button.DisabledColor     = $style.Disabled
        $button.DisabledTextColor = $style.DisabledText
    } else {
        $button.FlatStyle = 'Flat'
        $button.FlatAppearance.BorderSize = 0
    }
    return $button
}

#endregion

#region ---------------------------------------------------------- Form

$form = New-Object System.Windows.Forms.Form
$form.Text            = "$script:AppName $script:AppVersion"
$form.Font            = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Regular)
$form.AutoScaleMode   = 'Font'
$form.StartPosition   = 'CenterScreen'
$form.MinimumSize     = New-Object System.Drawing.Size((Scale-Px 820), (Scale-Px 560))
$form.AllowDrop       = $true
$form.BackColor       = $script:Theme.Background
$form.ForeColor       = $script:Theme.Foreground
$form.KeyPreview      = $true
$form.ClientSize      = New-Object System.Drawing.Size(
    [int]$script:Settings.WindowWidth,
    [int]$script:Settings.WindowHeight)

$tooltip = New-Object System.Windows.Forms.ToolTip
$tooltip.AutoPopDelay = 20000
$tooltip.InitialDelay = 400
$tooltip.ReshowDelay  = 100

$root = New-Object System.Windows.Forms.TableLayoutPanel
$root.Dock        = 'Fill'
$root.ColumnCount = 1
$root.RowCount    = 9
$root.Padding     = New-Object System.Windows.Forms.Padding((Scale-Px 16), (Scale-Px 12), (Scale-Px 16), (Scale-Px 10))
$root.BackColor   = $script:Theme.Background
[void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
foreach ($i in 0..4) {
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
}
[void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, (Scale-Px 18))))
[void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

# --- Row 0: header ----------------------------------------------------------
$headerRow = New-Object System.Windows.Forms.TableLayoutPanel
$headerRow.Dock         = 'Fill'
$headerRow.AutoSize     = $true
$headerRow.AutoSizeMode = 'GrowAndShrink'
$headerRow.ColumnCount  = 2
$headerRow.RowCount     = 1
$headerRow.Margin       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
[void]$headerRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$headerRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

$titleFlow = New-Object System.Windows.Forms.FlowLayoutPanel
$titleFlow.Dock          = 'Fill'
$titleFlow.AutoSize      = $true
$titleFlow.AutoSizeMode  = 'GrowAndShrink'
$titleFlow.FlowDirection = 'TopDown'
$titleFlow.WrapContents  = $false
$titleFlow.Margin        = New-Object System.Windows.Forms.Padding(0)

$lblTitle = New-PlainLabel
$lblTitle.Text      = $script:AppName
$lblTitle.AutoSize  = $true
$lblTitle.Font      = New-Object System.Drawing.Font('Segoe UI', 15, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = $script:Theme.Foreground
$lblTitle.Margin    = New-Object System.Windows.Forms.Padding(0)

$lblSubtitle = New-PlainLabel
$lblSubtitle.Text      = 'Rename files and folders in any language'
$lblSubtitle.AutoSize  = $true
$lblSubtitle.ForeColor = $script:Theme.Subtle
$lblSubtitle.Margin    = New-Object System.Windows.Forms.Padding(0, (Scale-Px 2), 0, 0)

[void]$titleFlow.Controls.Add($lblTitle)
[void]$titleFlow.Controls.Add($lblSubtitle)

$headerButtons = New-Object System.Windows.Forms.FlowLayoutPanel
$headerButtons.Dock          = 'Fill'
$headerButtons.AutoSize      = $true
$headerButtons.AutoSizeMode  = 'GrowAndShrink'
$headerButtons.FlowDirection = 'LeftToRight'
$headerButtons.WrapContents  = $false
$headerButtons.Anchor        = 'Right'
$headerButtons.Margin        = New-Object System.Windows.Forms.Padding(0)

$btnOptions = New-AccentButton -Text 'Options' -Accent $script:AccentNeutral -Width 84
$btnHelp    = New-AccentButton -Text 'Help'    -Accent $script:AccentNeutral -Width 64
$btnHelp.Margin = New-Object System.Windows.Forms.Padding(0)
[void]$headerButtons.Controls.Add($btnOptions)
[void]$headerButtons.Controls.Add($btnHelp)

$headerRow.Controls.Add($titleFlow,     0, 0)
$headerRow.Controls.Add($headerButtons, 1, 0)

# --- Row 1: drop zone -------------------------------------------------------
$dropZone = if ($script:InteropReady) {
    New-Object TranslateNames.RoundedPanel
} else {
    New-Object System.Windows.Forms.Panel
}
$dropZone.Dock          = 'Fill'
$dropZone.Height        = (Scale-Px 82)
$dropZone.MinimumSize   = New-Object System.Drawing.Size(0, (Scale-Px 82))
$dropZone.BackColor     = $script:Theme.Surface
$dropZone.Padding       = New-Object System.Windows.Forms.Padding((Scale-Px 2))
$dropZone.Margin        = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
if ($script:InteropReady) {
    $dropZone.CornerRadius    = [int](Scale-Px 10)
    $dropZone.BorderColor     = $script:Theme.Border
    $dropZone.BorderThickness = 1
    $dropZone.Dashed          = $true
}

$dropInner = New-Object System.Windows.Forms.TableLayoutPanel
$dropInner.Dock         = 'Fill'
$dropInner.ColumnCount  = 1
$dropInner.RowCount     = 2
$dropInner.BackColor    = $script:Theme.Surface
$dropInner.Padding      = New-Object System.Windows.Forms.Padding((Scale-Px 14), (Scale-Px 8), (Scale-Px 14), (Scale-Px 8))
$dropInner.Margin       = New-Object System.Windows.Forms.Padding(0)
[void]$dropInner.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$dropInner.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$dropInner.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

$lblDropTitle = New-PlainLabel
$lblDropTitle.Text      = 'Drop folders or files here'
$lblDropTitle.AutoSize  = $true
$lblDropTitle.Font      = New-Object System.Drawing.Font('Segoe UI', 9.75, [System.Drawing.FontStyle]::Bold)
$lblDropTitle.ForeColor = $script:Theme.Foreground
$lblDropTitle.BackColor = $script:Theme.Surface
$lblDropTitle.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 4))

$pathLine = New-Object System.Windows.Forms.TableLayoutPanel
$pathLine.Dock         = 'Fill'
$pathLine.AutoSize     = $true
$pathLine.AutoSizeMode = 'GrowAndShrink'
$pathLine.ColumnCount  = 2
$pathLine.RowCount     = 1
$pathLine.BackColor    = $script:Theme.Surface
$pathLine.Margin       = New-Object System.Windows.Forms.Padding(0)
[void]$pathLine.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$pathLine.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

$txtPath = New-Object System.Windows.Forms.ComboBox
$txtPath.DropDownStyle = 'DropDown'
$txtPath.FlatStyle     = 'Flat'
$txtPath.Dock          = 'Fill'
$txtPath.MaxLength     = 2048
$txtPath.BackColor     = $script:Theme.Surface
$txtPath.ForeColor     = $script:Theme.ControlFore
$txtPath.Text          = [string]$script:Settings.LastFolder
$txtPath.Margin        = New-Object System.Windows.Forms.Padding(0, (Scale-Px 2), (Scale-Px 8), 0)

$btnBrowse = New-AccentButton -Text 'Browse...' -Accent $script:AccentNeutral -Width 92
$btnBrowse.Margin = New-Object System.Windows.Forms.Padding(0)
$btnBrowse.Anchor = 'Left'

$pathLine.Controls.Add($txtPath,   0, 0)
$pathLine.Controls.Add($btnBrowse, 1, 0)
$dropInner.Controls.Add($lblDropTitle, 0, 0)
$dropInner.Controls.Add($pathLine,     0, 1)
$dropZone.Controls.Add($dropInner)

# --- Option controls (live in the Options dialog) ---------------------------
# Created once and kept unparented; the Options dialog attaches the panel while
# it is open and detaches it on close. Settings import/export/reset therefore
# work on one copy of the option state, exactly like the main-window controls.

$languageNames = [string[]]$script:LangMap.Keys

$cmbProvider = New-ThemedCombo -Items @('Google', 'DeepL') -Selected ([string]$script:Settings.Provider)
$cmbSource   = New-ThemedCombo -Items $languageNames -Selected ([string]$script:Settings.SourceLanguage)
$cmbTarget   = New-ThemedCombo -Items $languageNames -Selected ([string]$script:Settings.TargetLanguage)
$cmbCase     = New-ThemedCombo -Items $script:CaseModes -Selected ([string]$script:Settings.CaseMode)
$txtApiKey   = New-ThemedTextBox -Text '' -Password
$txtTemplate = New-ThemedTextBox -Text ([string]$script:Settings.Template)
$txtExclude  = New-ThemedTextBox -Text ([string]$script:Settings.ExcludePattern)
$txtSkipExt  = New-ThemedTextBox -Text ([string]$script:Settings.SkipExtensions)
$txtExcludeFolders = New-ThemedTextBox -Text ([string]$script:Settings.ExcludeFolders)
$numDelay    = New-ThemedNumeric -Value ([int]$script:Settings.DelayMs) -Minimum 0 -Maximum 10000 -Increment 50
$numMaxLen   = New-ThemedNumeric -Value ([int]$script:Settings.MaxNameLength) -Minimum 20 -Maximum 240 -Increment 5
$numDepth    = New-ThemedNumeric -Value ([int]$script:Settings.MaxDepth) -Minimum 0 -Maximum 99 -Increment 1

$lblSource = New-ThemedLabel -Text 'From'
$lblTarget = New-ThemedLabel -Text 'To'
$lblApiKey = New-ThemedLabel -Text 'DeepL key'

$chkOffline    = New-ThemedCheckBox -Text 'Offline (cached only)' -Checked ([bool]$script:Settings.Offline)
$chkBatch      = New-ThemedCheckBox -Text 'Batch Google requests (faster: up to 24 names per request)' -Checked ([bool]$script:Settings.BatchRequests)
$chkSkipTarget = New-ThemedCheckBox -Text 'Skip names already in the target language' -Checked ([bool]$script:Settings.SkipIfTargetLang)
$chkProtect    = New-ThemedCheckBox -Text 'Preserve release tags (S01E02, 1080p, x265, ...)' -Checked ([bool]$script:Settings.ProtectTags)
$chkAutoSuffix = New-ThemedCheckBox -Text 'Auto-suffix name collisions as Name (1)' -Checked ([bool]$script:Settings.AutoSuffix)
$chkFiles      = New-ThemedCheckBox -Text 'Include files' -Checked ([bool]$script:Settings.IncludeFiles)
$chkFolders    = New-ThemedCheckBox -Text 'Include folders' -Checked ([bool]$script:Settings.IncludeFolders)
$chkRecurse    = New-ThemedCheckBox -Text 'Include subfolders' -Checked ([bool]$script:Settings.Recurse)
$chkHidden     = New-ThemedCheckBox -Text 'Include hidden' -Checked ([bool]$script:Settings.IncludeHidden)
$chkCsv        = New-ThemedCheckBox -Text 'Write a CSV rename log on apply' -Checked ([bool]$script:Settings.WriteCsvLog)
$chkHide       = New-ThemedCheckBox -Text 'Hide unchanged' -Checked ([bool]$script:Settings.HideUnchanged)
$btnOpenGoogle = New-AccentButton -Text 'Open Google Translate' -Accent $script:AccentNeutral -Width 150
$btnOpenGoogle.Add_Click({ [void](Open-GoogleTranslate) })
$lblGoogleHint = New-PlainLabel
$lblGoogleHint.Text      = 'Blocked (HTTP 429)? Translate a word at translate.google.com in your browser, then click Preview translations again.'
$lblGoogleHint.AutoSize  = $true
$lblGoogleHint.Font      = New-Object System.Drawing.Font('Segoe UI', 8.75, [System.Drawing.FontStyle]::Regular)
$lblGoogleHint.ForeColor = $script:Theme.Subtle
$lblGoogleHint.BackColor = $script:Theme.Surface
$lblGoogleHint.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 4))

$optionsPanel = New-Object System.Windows.Forms.TableLayoutPanel
$optionsPanel.AutoSize     = $true
$optionsPanel.AutoSizeMode = 'GrowAndShrink'
$optionsPanel.ColumnCount  = 4
$optionsPanel.BackColor    = $script:Theme.Surface
$optionsPanel.ForeColor    = $script:Theme.Foreground
$optionsPanel.Padding      = New-Object System.Windows.Forms.Padding(0)
[void]$optionsPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optionsPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 55)))
[void]$optionsPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$optionsPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 45)))

$script:OptionsRow = 0
function Add-OptionsHeading {
    param([string]$Text)
    $heading = New-PlainLabel
    $heading.Text      = $Text
    $heading.AutoSize  = $true
    $heading.Font      = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $heading.ForeColor = $script:Theme.Foreground
    $heading.BackColor = $script:Theme.Surface
    $heading.Margin    = New-Object System.Windows.Forms.Padding(0, (Scale-Px 14), 0, (Scale-Px 6))
    $row = $script:OptionsRow
    $script:OptionsRow++
    [void]$optionsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    $optionsPanel.Controls.Add($heading, 0, $row)
    $optionsPanel.SetColumnSpan($heading, 4)
}
function Add-OptionsLine {
    # Each line is a list of control / column / column-span triples.
    param([object[]]$Cells)
    $row = $script:OptionsRow
    $script:OptionsRow++
    [void]$optionsPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    for ($i = 0; $i + 2 -lt $Cells.Count; $i += 3) {
        $control = $Cells[$i]
        $column  = [int]$Cells[$i + 1]
        $span    = [int]$Cells[$i + 2]
        if ($control -is [System.Windows.Forms.CheckBox]) { $control.BackColor = $script:Theme.Surface }
        $optionsPanel.Controls.Add($control, $column, $row)
        if ($span -gt 1) { $optionsPanel.SetColumnSpan($control, $span) }
    }
}
function New-OptionsCheckRow {
    # Checkboxes one after another at their natural widths. The main grid's
    # shared columns clipped a long caption whenever a neighbour column was
    # wide, and equal-width columns left gaps; this row spans the full grid.
    param([System.Windows.Forms.CheckBox[]]$Checks)
    $rowPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $rowPanel.FlowDirection = 'LeftToRight'
    $rowPanel.WrapContents  = $false
    $rowPanel.AutoSize      = $true
    $rowPanel.AutoSizeMode  = 'GrowAndShrink'
    $rowPanel.Dock          = 'Top'
    $rowPanel.BackColor     = $script:Theme.Surface
    $rowPanel.Margin        = New-Object System.Windows.Forms.Padding(0)
    foreach ($checkBox in $Checks) {
        $checkBox.BackColor = $script:Theme.Surface
        $checkBox.Margin    = New-Object System.Windows.Forms.Padding(0, (Scale-Px 3), (Scale-Px 10), (Scale-Px 3))
        [void]$rowPanel.Controls.Add($checkBox)
    }
    return $rowPanel
}

$lblTemplateHint = New-PlainLabel
$lblTemplateHint.Text      = 'Tokens: {translated} {original} {lang}. Leave blank for {translated}.'
$lblTemplateHint.AutoSize  = $true
$lblTemplateHint.Font      = New-Object System.Drawing.Font('Segoe UI', 8.75, [System.Drawing.FontStyle]::Regular)
$lblTemplateHint.ForeColor = $script:Theme.Subtle
$lblTemplateHint.BackColor = $script:Theme.Surface
$lblTemplateHint.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 4))

Add-OptionsHeading 'Translation'
Add-OptionsLine @(
    (New-ThemedLabel -Text 'Provider'), 0, 1, $cmbProvider, 1, 1,
    (New-ThemedLabel -Text 'Request delay (ms)'), 2, 1, $numDelay, 3, 1
)
Add-OptionsLine @((New-ThemedLabel -Text 'DeepL key'), 0, 1, $txtApiKey, 1, 3)
Add-OptionsLine @($chkBatch, 0, 4)
Add-OptionsLine @($chkSkipTarget, 0, 4)
Add-OptionsLine @($btnOpenGoogle, 0, 4)
Add-OptionsLine @($lblGoogleHint, 0, 4)

Add-OptionsHeading 'Names'
Add-OptionsLine @(
    (New-ThemedLabel -Text 'Capitalisation'), 0, 1, $cmbCase, 1, 1,
    (New-ThemedLabel -Text 'Max name length'), 2, 1, $numMaxLen, 3, 1
)
Add-OptionsLine @((New-ThemedLabel -Text 'Name template'), 0, 1, $txtTemplate, 1, 3)
Add-OptionsLine @($lblTemplateHint, 0, 4)
Add-OptionsLine @($chkProtect, 0, 4)
Add-OptionsLine @($chkAutoSuffix, 0, 4)

Add-OptionsHeading 'What to scan'
$optionsCheckRow = New-OptionsCheckRow @($chkFiles, $chkFolders, $chkRecurse, $chkHidden)
Add-OptionsLine @($optionsCheckRow, 0, 4)
Add-OptionsLine @(
    (New-ThemedLabel -Text 'Max depth (0 = all)'), 0, 1, $numDepth, 1, 1,
    (New-ThemedLabel -Text 'Skip extensions'), 2, 1, $txtSkipExt, 3, 1
)
Add-OptionsLine @((New-ThemedLabel -Text 'Skip folders'), 0, 1, $txtExcludeFolders, 1, 3)
Add-OptionsLine @((New-ThemedLabel -Text 'Exclude regex'), 0, 1, $txtExclude, 1, 3)

Add-OptionsHeading 'Output'
Add-OptionsLine @($chkCsv, 0, 4)

Write-BootLog 'options-built'

# --- Row 2: languages -------------------------------------------------------
$langRow = New-Object System.Windows.Forms.TableLayoutPanel
$langRow.Dock         = 'Fill'
$langRow.AutoSize     = $true
$langRow.AutoSizeMode = 'GrowAndShrink'
$langRow.ColumnCount  = 6
$langRow.RowCount     = 1
$langRow.Margin       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 36)))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 36)))
[void]$langRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

$btnSwap = New-AccentButton -Text 'Swap' -Accent $script:AccentNeutral -Width 60
$btnSwap.Margin = New-Object System.Windows.Forms.Padding(0, 0, (Scale-Px 12), 0)
$btnSwap.Anchor = 'Left'
$chkOffline.Anchor = 'Right'
$chkOffline.BackColor = $script:Theme.Background

$langRow.Controls.Add($lblSource,   0, 0)
$langRow.Controls.Add($cmbSource,   1, 0)
$langRow.Controls.Add($btnSwap,     2, 0)
$langRow.Controls.Add($lblTarget,   3, 0)
$langRow.Controls.Add($cmbTarget,   4, 0)
$langRow.Controls.Add($chkOffline,  5, 0)

# --- Row 3: actions ---------------------------------------------------------
$actions = New-Object System.Windows.Forms.FlowLayoutPanel
$actions.Dock         = 'Fill'
$actions.AutoSize     = $true
$actions.AutoSizeMode = 'GrowAndShrink'
$actions.Margin       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 10))

$btnPreview = New-AccentButton -Text 'Preview translations' -Accent $script:AccentPrimary -Width 160
$btnApply   = New-AccentButton -Text 'Apply renames'        -Accent $script:AccentApply   -Width 124 -Disabled
$btnUndo    = New-AccentButton -Text 'Undo last apply'      -Accent $script:AccentUndo    -Width 132 -Disabled
$btnCancel  = New-AccentButton -Text 'Cancel'               -Accent $script:AccentNeutral -Width 80  -Disabled
$btnClear   = New-AccentButton -Text 'Clear list'           -Accent $script:AccentNeutral -Width 88
$btnClear.Margin = New-Object System.Windows.Forms.Padding((Scale-Px 14), 0, 0, 0)

foreach ($button in @($btnPreview, $btnApply, $btnUndo, $btnCancel, $btnClear)) {
    [void]$actions.Controls.Add($button)
}

# --- Row 4: filter bar ------------------------------------------------------
$filterRow = New-Object System.Windows.Forms.TableLayoutPanel
$filterRow.Dock         = 'Fill'
$filterRow.AutoSize     = $true
$filterRow.AutoSizeMode = 'GrowAndShrink'
$filterRow.ColumnCount  = 5
$filterRow.RowCount     = 1
$filterRow.Margin       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
[void]$filterRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$filterRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$filterRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$filterRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$filterRow.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

$lblFind = New-ThemedLabel -Text 'Find' -Subtle
$txtFilter = New-ThemedTextBox
$txtFilter.Margin = New-Object System.Windows.Forms.Padding(0, (Scale-Px 2), (Scale-Px 10), (Scale-Px 2))
$chkFailedOnly = New-ThemedCheckBox -Text 'Failed only' -Checked $false
$chkConflictOnly = New-ThemedCheckBox -Text 'Conflicts only' -Checked $false
$chkHide.BackColor = $script:Theme.Background

$filterRow.Controls.Add($lblFind,         0, 0)
$filterRow.Controls.Add($txtFilter,       1, 0)
$filterRow.Controls.Add($chkFailedOnly,   2, 0)
$filterRow.Controls.Add($chkConflictOnly, 3, 0)
$filterRow.Controls.Add($chkHide,         4, 0)

# --- Row 5: results ---------------------------------------------------------
$lvResults = if ($script:InteropReady) {
    New-Object TranslateNames.BufferedListView
} else {
    New-Object System.Windows.Forms.ListView
}
$lvResults.Dock          = 'Fill'
$lvResults.View          = 'Details'
$lvResults.FullRowSelect = $true
$lvResults.GridLines     = $false
$lvResults.HideSelection = $false
$lvResults.BackColor     = $script:Theme.ControlBack
$lvResults.ForeColor     = $script:Theme.ControlFore
$lvResults.BorderStyle   = 'FixedSingle'
$lvResults.Margin        = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 6))
# Default widths total 740 logical pixels, so all seven columns (Status and
# Final target included) fit inside the minimum window width.
[void]$lvResults.Columns.Add('Type', (Scale-Px 62))
[void]$lvResults.Columns.Add('Lang', (Scale-Px 56))
[void]$lvResults.Columns.Add('Location', (Scale-Px 110))
[void]$lvResults.Columns.Add('Original name', (Scale-Px 136))
[void]$lvResults.Columns.Add('New name', (Scale-Px 136))
[void]$lvResults.Columns.Add('Status', (Scale-Px 86))
[void]$lvResults.Columns.Add('Final target', (Scale-Px 154))

$script:ColumnFitExtra = 0
$script:ColumnFillWidths = ''
$script:ColumnFillLastWidth = 0
$script:ColumnFitting = $false
# ClientSizeChanged, not Resize: a vertical scrollbar appearing changes the
# client width without changing the control size. ColumnWidthChanged is not
# used: the header raises it after the width is set, which would wipe the fill.
$lvResults.Add_ClientSizeChanged({ try { Update-ColumnFill } catch { } })
$lvResults.VirtualMode = $true
$script:ViewRows = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
$script:RetrieveCount = 0
$lvResults.Add_RetrieveVirtualItem({
    param($sender, $e)
    if ($e.ItemIndex -ge 0 -and $e.ItemIndex -lt $script:ViewRows.Count) {
        $script:RetrieveCount++
        $e.Item = $script:ViewRows[$e.ItemIndex]
    }
})

$menu        = New-Object System.Windows.Forms.ContextMenuStrip
$menu.BackColor = $script:Theme.ControlBack
$menu.ForeColor = $script:Theme.ControlFore
$menuEdit    = New-Object System.Windows.Forms.ToolStripMenuItem 'Edit new name'
$menuRevert  = New-Object System.Windows.Forms.ToolStripMenuItem 'Reset to translated name'
$menuOpen    = New-Object System.Windows.Forms.ToolStripMenuItem 'Show in Explorer'
$menuRemove  = New-Object System.Windows.Forms.ToolStripMenuItem 'Remove from queue'
$menuCopy    = New-Object System.Windows.Forms.ToolStripMenuItem 'Copy selected rows'
$menuExport  = New-Object System.Windows.Forms.ToolStripMenuItem 'Export preview to CSV...'
$menuEdit.ShortcutKeyDisplayString   = 'F2'
$menuRemove.ShortcutKeyDisplayString = 'Del'
$menuCopy.ShortcutKeyDisplayString   = 'Ctrl+C'
[void]$menu.Items.AddRange(@(
    $menuEdit, $menuRevert, $menuOpen,
    (New-Object System.Windows.Forms.ToolStripSeparator),
    $menuRemove, $menuCopy,
    (New-Object System.Windows.Forms.ToolStripSeparator),
    $menuExport
))
$lvResults.ContextMenuStrip = $menu
Write-BootLog 'list-built'

# --- Rows 6-8: progress, status --------------------------------------------
$progress = if ($script:InteropReady) {
    New-Object TranslateNames.ModernProgressBar
} else {
    New-Object System.Windows.Forms.ProgressBar
}
$progress.Dock   = 'Fill'
$progress.Height = (Scale-Px 8)
$progress.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 6))
if ($script:InteropReady) {
    $progress.TrackColor  = $script:Theme.Border
    $progress.BarColor    = $script:AccentPrimary
    $progress.CornerRadius = [int](Scale-Px 4)
} else {
    $progress.Style = 'Continuous'
}

# Fixed label heights are a classic high-DPI clipping bug: derive them from the
# font so the descenders always fit, and ellipsise instead of cutting words.
$script:LineHeight = [int][Math]::Ceiling($form.Font.GetHeight())

$lblStatus = New-PlainLabel
$lblStatus.Anchor       = 'Left,Right'
$lblStatus.AutoSize     = $false
$lblStatus.AutoEllipsis = $true
$lblStatus.Height       = $script:LineHeight + (Scale-Px 6)
$lblStatus.TextAlign    = 'MiddleLeft'
$lblStatus.ForeColor    = $script:Theme.Foreground
$lblStatus.Text         = 'Drop a folder onto this window, or use Browse.'

$lblHint = New-PlainLabel
$lblHint.Anchor       = 'Left,Right'
$lblHint.AutoSize     = $false
$lblHint.AutoEllipsis = $true
$lblHint.Height       = $script:LineHeight + (Scale-Px 2)
$lblHint.TextAlign    = 'MiddleLeft'
$lblHint.ForeColor    = $script:Theme.Subtle
$lblHint.Text         = 'F5 preview  -  F1 help  -  F2 edit  -  Del remove  -  Esc cancel'

$root.Controls.Add($headerRow, 0, 0)
$root.Controls.Add($dropZone,  0, 1)
$root.Controls.Add($langRow,   0, 2)
$root.Controls.Add($actions,   0, 3)
$root.Controls.Add($filterRow, 0, 4)
$root.Controls.Add($lvResults, 0, 5)
$root.Controls.Add($progress,  0, 6)
$root.Controls.Add($lblStatus, 0, 7)
$root.Controls.Add($lblHint,   0, 8)

$form.Controls.Add($root)

# In-place editor for the "New name" column. A virtual-mode ListView forbids
# LabelEdit (there are no items to edit), so this is a plain TextBox floated
# over the cell that is being changed and taken down again on commit.
$txtCellEdit = New-ThemedTextBox
$txtCellEdit.Dock      = 'None'
$txtCellEdit.Margin    = New-Object System.Windows.Forms.Padding(0)
# AutoSize off so the box takes the exact cell height reported by the ListView
# (the preferred height is two pixels taller than a list row at 150% DPI).
$txtCellEdit.AutoSize  = $false
$txtCellEdit.Font      = New-Object System.Drawing.Font('Segoe UI', 9.75, [System.Drawing.FontStyle]::Regular)
$txtCellEdit.Visible   = $false
$txtCellEdit.TabStop   = $false
$txtCellEdit.AccessibleName = 'New name'
$form.Controls.Add($txtCellEdit)
Write-BootLog 'chrome-added'

$tooltip.SetToolTip($txtPath,     'Folder to scan. Type a path and press Enter, pick a recent folder from the drop-down, or drag folders or files onto the window.')
$tooltip.SetToolTip($btnBrowse,   'Pick a folder to list its contents. Press Preview translations (F5) to translate.')
$tooltip.SetToolTip($btnSwap,     'Trade the source and target languages.')
$tooltip.SetToolTip($chkOffline,  'Only use cached translations. No network requests are sent; uncached names are marked Skipped (offline).')
$tooltip.SetToolTip($txtTemplate, 'Tokens: {translated} {original} {lang}. Leave empty for {translated}. A template without {translated} gives every item the same name - the app warns before scanning.')
$tooltip.SetToolTip($txtExclude,  'Case-insensitive .NET regex matched against the leaf name and the relative path. Example: ^node_modules[\\/]')
$tooltip.SetToolTip($txtSkipExt,  'Extensions to leave alone, comma or space separated. Example: srt, nfo, jpg')
$tooltip.SetToolTip($txtExcludeFolders, 'Folder names to skip (wildcards allowed), separated by semicolons. Whole subtrees are ignored. Clearing this makes the app recurse into node_modules, .git, $RECYCLE.BIN and similar folders - it warns before scanning.')
$tooltip.SetToolTip($numDelay,    'Minimum gap between live requests. Raise it if the provider throttles.')
$tooltip.SetToolTip($btnOpenGoogle, 'Opens translate.google.com in your browser with your current language pair. Translate a word there, then click Preview translations again. This often clears a Google throttle for this network.')
$tooltip.SetToolTip($numMaxLen,   'Maximum length of the translated part of the name, before the extension.')
$tooltip.SetToolTip($numDepth,    'How many folder levels below the selected folder to scan. 0 scans everything.')
$tooltip.SetToolTip($chkBatch,    'Send up to 24 names per Google request instead of one. Falls back to single requests if a batch fails. DeepL and offline scans never batch.')
$tooltip.SetToolTip($chkProtect,  'Keep release tags intact (S01E02, 1080p, x265, WEB-DL, [Group], ...) and translate only the title. Turn off to translate the whole name.')
$tooltip.SetToolTip($chkAutoSuffix, 'On: a taken name becomes "Name (1)". Off: conflicting items are skipped and reported.')
$tooltip.SetToolTip($txtApiKey,   'DeepL auth key. Keys ending in :fx use the free API endpoint. Not written to disk.')
$tooltip.SetToolTip($chkHidden,   'Hidden and system entries are skipped by default. Reparse points are always skipped.')
$tooltip.SetToolTip($btnUndo,     'Reverses the most recent apply, newest rename first. Survives restarts.')
$tooltip.SetToolTip($btnHelp,     'Quick guide, glossary editor, data locations and diagnostics.')
$tooltip.SetToolTip($btnOptions,  'Provider, naming, filters and output settings.')
$tooltip.SetToolTip($btnClear,    'Empty the list and queue. Nothing on disk is touched.')
$tooltip.SetToolTip($btnPreview,  'Translate the queued names and build the rename plan (F5).')
$tooltip.SetToolTip($btnApply,    'Rename the queued items. Every rename is journalled and can be undone.')
$tooltip.SetToolTip($chkHide,     'Hide rows whose name stays the same. Applies to the list view only; Apply still uses the whole queue.')
$tooltip.SetToolTip($chkFailedOnly,   'Show only rows whose translation failed.')
$tooltip.SetToolTip($chkConflictOnly, 'Show only rows whose name collides with the disk or with another row.')
$tooltip.SetToolTip($txtFilter,       'Search across type, language, location, names and status. Ctrl+F focuses this box.')

#endregion

#region ---------------------------------------------------------- Dark-mode polish

if ($script:IsDark) {
    # The ListView header is drawn by comctl32 in light colours regardless of
    # BackColor, so draw it ourselves and let the rows draw normally.
    $lvResults.OwnerDraw = $true
    $lvResults.Add_DrawColumnHeader({
        param($sender, $e)
        $e.Graphics.FillRectangle((Get-ThemeBrush $script:Theme.HeaderBack), $e.Bounds)
        $flags = [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor
                 [System.Windows.Forms.TextFormatFlags]::LeftAndRightPadding -bor
                 [System.Windows.Forms.TextFormatFlags]::EndEllipsis
        [System.Windows.Forms.TextRenderer]::DrawText(
            $e.Graphics, $e.Header.Text, $e.Font, $e.Bounds, $script:Theme.Foreground, $flags)
        $pen = New-Object System.Drawing.Pen($script:Theme.HeaderLine)
        try {
            $e.Graphics.DrawLine($pen, $e.Bounds.Right - 1, $e.Bounds.Top + 4, $e.Bounds.Right - 1, $e.Bounds.Bottom - 4)
        } finally { $pen.Dispose() }
    })
    $lvResults.Add_DrawItem({    param($sender, $e) $e.DrawDefault = $true })
    $lvResults.Add_DrawSubItem({ param($sender, $e) $e.DrawDefault = $true })
}

$form.Add_HandleCreated({
    if ($script:InteropReady -and $script:IsDark) {
        [TranslateNames.Native]::SetDarkTitleBar($form.Handle, $true)
    }
})

#endregion

#region ---------------------------------------------------------- Options dialog

# One layout, one Options dialog. The window stays focused on the common flow;
# provider, naming, filters and output settings are grouped in a modal dialog.

$script:OptionsUpdating = $false

# Make sure the saved window size fits the current display and pin a minimum
# size that still holds every auto-sized row at the current DPI.
function Update-WindowFit {
    try {
        $form.PerformLayout()
        $working = [System.Windows.Forms.Screen]::FromControl($form).WorkingArea
        $frameWidth  = $form.Width - $form.ClientSize.Width
        $frameHeight = $form.Height - $form.ClientSize.Height
        $minW = [Math]::Min((Scale-Px 820), [Math]::Max((Scale-Px 480), $working.Width - $frameWidth - (Scale-Px 40)))
        $minH = [Math]::Min((Scale-Px 560), [Math]::Max((Scale-Px 360), $working.Height - $frameHeight - (Scale-Px 60)))
        $form.MinimumSize = New-Object System.Drawing.Size(($minW + $frameWidth), ($minH + $frameHeight))
        $maxW = [Math]::Max($minW, $working.Width - $frameWidth - (Scale-Px 20))
        $maxH = [Math]::Max($minH, $working.Height - $frameHeight - (Scale-Px 40))
        $newW = [Math]::Min([Math]::Max($form.ClientSize.Width, $minW), $maxW)
        $newH = [Math]::Min([Math]::Max($form.ClientSize.Height, $minH), $maxH)
        if ($newW -ne $form.ClientSize.Width -or $newH -ne $form.ClientSize.Height) {
            $form.ClientSize = New-Object System.Drawing.Size($newW, $newH)
        }
    } catch { }
}

function New-OptionsDialog {
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text            = "$script:AppName - Options"
    $dialog.FormBorderStyle = 'Sizable'
    $dialog.StartPosition   = 'CenterParent'
    $dialog.MinimizeBox     = $false
    $dialog.MaximizeBox     = $false
    $dialog.ShowInTaskbar   = $false
    $dialog.KeyPreview      = $true
    $dialog.BackColor       = $script:Theme.Surface
    $dialog.ForeColor       = $script:Theme.Foreground
    $dialog.Font            = $form.Font
    $dialog.ClientSize      = New-Object System.Drawing.Size((Scale-Px 700), (Scale-Px 670))
    $dialog.MinimumSize     = New-Object System.Drawing.Size((Scale-Px 580), (Scale-Px 380))

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock        = 'Fill'
    $layout.ColumnCount = 1
    $layout.RowCount    = 2
    $layout.BackColor   = $script:Theme.Surface
    [void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $content = New-Object System.Windows.Forms.Panel
    $content.Dock       = 'Fill'
    $content.AutoScroll = $true
    $content.BackColor  = $script:Theme.Surface
    $content.Padding    = New-Object System.Windows.Forms.Padding((Scale-Px 16), (Scale-Px 6), (Scale-Px 16), (Scale-Px 8))
    $content.Name       = 'OptionsContent'

    $optionsPanel.Dock = 'Top'
    $content.Controls.Add($optionsPanel)

    $footer = New-Object System.Windows.Forms.TableLayoutPanel
    $footer.Name         = 'OptionsFooter'
    $footer.Dock         = 'Fill'
    $footer.AutoSize     = $true
    $footer.AutoSizeMode = 'GrowAndShrink'
    $footer.ColumnCount  = 2
    $footer.RowCount     = 1
    $footer.BackColor    = $script:Theme.Surface
    $footer.Padding      = New-Object System.Windows.Forms.Padding((Scale-Px 16), (Scale-Px 8), (Scale-Px 16), (Scale-Px 12))
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $leftButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $leftButtons.Dock         = 'Fill'
    $leftButtons.AutoSize     = $true
    $leftButtons.AutoSizeMode = 'GrowAndShrink'
    $leftButtons.WrapContents = $false
    $leftButtons.Margin       = New-Object System.Windows.Forms.Padding(0)
    $optsExport = New-AccentButton -Text 'Export...'       -Accent $script:AccentNeutral -Width 72
    $optsImport = New-AccentButton -Text 'Import...'       -Accent $script:AccentNeutral -Width 72
    $optsReset  = New-AccentButton -Text 'Reset defaults'  -Accent $script:AccentNeutral -Width 100
    $optsExport.Add_Click({ Export-SettingsFile })
    $optsImport.Add_Click({ [void](Import-SettingsFile) })
    $optsReset.Add_Click({ [void](Reset-AllSettings) })
    foreach ($button in @($optsExport, $optsImport, $optsReset)) { [void]$leftButtons.Controls.Add($button) }

    $rightButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $rightButtons.Dock         = 'Fill'
    $rightButtons.AutoSize     = $true
    $rightButtons.AutoSizeMode = 'GrowAndShrink'
    $rightButtons.WrapContents = $false
    $rightButtons.Margin       = New-Object System.Windows.Forms.Padding(0)
    $optsClose = New-AccentButton -Text 'Close' -Accent $script:AccentPrimary -Width 80
    $optsClose.Margin = New-Object System.Windows.Forms.Padding(0)
    $optsClose.Add_Click({ param($sender, $e) $sender.FindForm().Close() })
    [void]$rightButtons.Controls.Add($optsClose)

    $footer.Controls.Add($leftButtons,  0, 0)
    $footer.Controls.Add($rightButtons, 1, 0)
    $layout.Controls.Add($content, 0, 0)
    $layout.Controls.Add($footer,  0, 1)
    $dialog.Controls.Add($layout)
    $dialog.AcceptButton = $optsClose
    $dialog.CancelButton = $optsClose
    $dialog.Add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -eq 'Escape') { $sender.Close(); $e.Handled = $true }
    })
    $dialog.Add_Shown({
        param($sender, $e)
        if ($script:InteropReady -and $script:IsDark) {
            [TranslateNames.Native]::SetDarkTitleBar($sender.Handle, $true)
        }
        # Fit the dialog to its content and to the display. The content area
        # scrolls on a small screen; the footer stays reachable.
        try {
            $working = [System.Windows.Forms.Screen]::FromControl($sender).WorkingArea
            $frameW = $sender.Width - $sender.ClientSize.Width
            $frameH = $sender.Height - $sender.ClientSize.Height
            $maxClientW = [Math]::Max((Scale-Px 420), $working.Width - $frameW - (Scale-Px 24))
            $maxClientH = [Math]::Max((Scale-Px 320), $working.Height - $frameH - (Scale-Px 24))
            $minClientW = [Math]::Max((Scale-Px 420), $sender.MinimumSize.Width - $frameW)
            $minClientH = [Math]::Max((Scale-Px 320), $sender.MinimumSize.Height - $frameH)
            $hostPanel = $optionsPanel.Parent
            $keyPanel = $null
            if ($hostPanel -and $hostPanel.Parent) {
                foreach ($child in $hostPanel.Parent.Controls) {
                    if ($child.Name -eq 'OptionsFooter') { $keyPanel = $child; break }
                }
            }
            # The What-to-scan row cannot shrink below its captions, so the
            # window minimum width follows that row.
            if ($hostPanel -and $optionsCheckRow -and $chkHidden) {
                # The last checkbox's right edge is the width the row really needs.
                $rowOuterW = $chkHidden.Right + $chkHidden.Margin.Right + $hostPanel.Padding.Horizontal + $frameW + (Scale-Px 8)
                if ($rowOuterW -gt $sender.MinimumSize.Width) {
                    $sender.MinimumSize = New-Object System.Drawing.Size($rowOuterW, $sender.MinimumSize.Height)
                }
                $minClientW = [Math]::Max($minClientW, [Math]::Min(($rowOuterW - $frameW), $maxClientW))
            }
            $newW = [Math]::Min([Math]::Max($sender.ClientSize.Width, $minClientW), $maxClientW)
            if ($newW -ne $sender.ClientSize.Width) {
                $sender.ClientSize = New-Object System.Drawing.Size($newW, $sender.ClientSize.Height)
            }
            if ($hostPanel -and $keyPanel) {
                # Whole content plus footer: no dead space, no hidden rows. A few
                # passes, because losing the scrollbar gives the content more width.
                for ($pass = 0; $pass -lt 4; $pass++) {
                    $sender.PerformLayout()
                    $hostPanel.PerformLayout()
                    $keyPanel.PerformLayout()
                    $optionsPanel.PerformLayout()
                    $needed = $hostPanel.Padding.Top + $optionsPanel.Height + $hostPanel.Padding.Bottom + $keyPanel.Height + (Scale-Px 14)
                    $wantH = [Math]::Min([Math]::Max($needed, $minClientH), $maxClientH)
                    if ($wantH -eq $sender.ClientSize.Height) { break }
                    $sender.ClientSize = New-Object System.Drawing.Size($sender.ClientSize.Width, $wantH)
                }
            }
            if ($sender.Owner -and $sender.StartPosition -eq 'CenterParent') {
                $sender.Location = New-Object System.Drawing.Point(
                    ($sender.Owner.Left + [int](($sender.Owner.Width - $sender.Width) / 2)),
                    ($sender.Owner.Top + [int](($sender.Owner.Height - $sender.Height) / 2)))
            }
        } catch { }
    })
    return $dialog
}

function Detach-OptionsPanel {
    # The option panel belongs to the main window, not the dialog: detach it so
    # disposing the dialog cannot dispose the option controls.
    if ($optionsPanel.Parent) { $optionsPanel.Parent.Controls.Remove($optionsPanel) }
}

function Show-OptionsDialog {
    $dialog = New-OptionsDialog
    try {
        [void]$dialog.ShowDialog($form)
    } finally {
        Detach-OptionsPanel
        Save-CurrentSettings
        $dialog.Dispose()
    }
}

#endregion

#region ---------------------------------------------------------- Status and rows

function Set-Status {
    param([string]$Text)
    $lblStatus.Text = $Text
}

function Set-Progress {
    param([int]$Current, [int]$Total)
    if ($Total -le 0) { $progress.Value = 0; return }
    $percent = [int](($Current / $Total) * 100)
    $progress.Value = [Math]::Max(0, [Math]::Min(100, $percent))
}

$script:StateColors = @{
    'Preview'   = @{ Back = $script:Theme.ControlBack; Fore = $script:Theme.ControlFore }
    'Edited'    = @{ Back = $script:Theme.EditedBg;    Fore = $script:Theme.EditedFg }
    'Unchanged' = @{ Back = $script:Theme.UnchangedBg; Fore = $script:Theme.UnchangedFg }
    'Conflict'  = @{ Back = $script:Theme.ConflictBg;  Fore = $script:Theme.ConflictFg }
    'Failed'    = @{ Back = $script:Theme.ErrorBg;     Fore = $script:Theme.ErrorFg }
    'Missing'   = @{ Back = $script:Theme.ErrorBg;     Fore = $script:Theme.ErrorFg }
    'Error'     = @{ Back = $script:Theme.ErrorBg;     Fore = $script:Theme.ErrorFg }
    'Renamed'   = @{ Back = $script:Theme.SuccessBg;   Fore = $script:Theme.SuccessFg }
    'Restored'  = @{ Back = $script:Theme.ControlBack; Fore = $script:Theme.ControlFore }
    'Queued'    = @{ Back = $script:Theme.ControlBack; Fore = $script:Theme.UnchangedFg }
}

function Set-RowState {
    param(
        [System.Windows.Forms.ListViewItem]$Row,
        [string]$State,
        [string]$Detail
    )
    $Row.Tag.State = $State
    $Row.SubItems[5].Text = if ($Detail) { $Detail } else { $State }
    $colors = if ($script:StateColors.ContainsKey($State)) { $script:StateColors[$State] } else { $script:StateColors['Preview'] }
    $Row.BackColor = $colors.Back
    $Row.ForeColor = $colors.Fore
}

function Get-LanguageDisplay {
    param([string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return '' }
    if ($Code -eq '-') { return '-' }
    if ($script:CodeToName.ContainsKey($Code)) { return $script:CodeToName[$Code] }
    return $Code
}

function New-PreviewRow {
    param($Payload)

    $relative = [string]$Payload.RelativeDir
    if ([string]::IsNullOrEmpty($relative)) {
        try {
            $parent = [System.IO.Path]::GetDirectoryName($Payload.FullPath)
            $root = if ($Payload.Root) { [string]$Payload.Root } else { $script:ScanRoot }
            $relative = ConvertTo-RelativePath -Path $parent -Root $root
        } catch { $relative = '' }
    }
    if ([string]::IsNullOrEmpty($relative)) { $relative = '.' }

    $row = New-Object System.Windows.Forms.ListViewItem($(if ($Payload.IsContainer) { 'Folder' } else { 'File' }))
    [void]$row.SubItems.Add((Get-LanguageDisplay $Payload.Detected))
    [void]$row.SubItems.Add($relative)
    [void]$row.SubItems.Add($Payload.Original)
    [void]$row.SubItems.Add($Payload.NewName)
    [void]$row.SubItems.Add($Payload.State)
    [void]$row.SubItems.Add('')

    $row.Tag = [pscustomobject]@{
        FullPath     = $Payload.FullPath
        Root         = if ($Payload.Root) { [string]$Payload.Root } else { $script:ScanRoot }
        OriginalName = $Payload.Original
        NewName      = $Payload.NewName
        Extension    = $Payload.Extension
        IsContainer  = [bool]$Payload.IsContainer
        Depth        = [int]$Payload.Depth
        BaseState    = $Payload.State
        InitialState = $Payload.State
        State        = $Payload.State
        Translated   = $Payload.NewName
    }

    Set-RowState -Row $row -State $Payload.State
    return $row
}

function Test-RowVisible {
    param([System.Windows.Forms.ListViewItem]$Row)
    if ($chkHide.Checked -and $Row.Tag.BaseState -eq 'Unchanged') { return $false }
    $state = [string]$Row.Tag.State
    if ($chkFailedOnly.Checked -and $state -notin @('Failed', 'Error', 'Missing')) { return $false }
    if ($chkConflictOnly.Checked -and $state -ne 'Conflict') { return $false }
    $needle = [string]$txtFilter.Text
    if (-not [string]::IsNullOrWhiteSpace($needle)) {
        $haystack = (@($Row.SubItems | ForEach-Object { $_.Text }) -join ' | ')
        if ($haystack.IndexOf($needle.Trim(), [StringComparison]::OrdinalIgnoreCase) -lt 0) { return $false }
    }
    return $true
}

# Virtual-mode list plumbing. Rows live in $script:PreviewItems; $script:ViewRows
# holds only the rows currently visible (filter + sort applied), and the native
# ListView asks for an item only when it needs to paint one.
function Get-SelectedRows {
    $rows = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
    if (-not $lvResults.VirtualMode) {
        foreach ($row in $lvResults.SelectedItems) { $rows.Add($row) }
        return $rows.ToArray()
    }
    foreach ($index in $lvResults.SelectedIndices) {
        if ($index -ge 0 -and $index -lt $script:ViewRows.Count) { $rows.Add($script:ViewRows[$index]) }
    }
    return $rows.ToArray()
}

function Sort-ResultsRows {
    param([object[]]$Rows)
    if ($script:SortColumn -lt 0 -or $Rows.Count -le 1) { return $Rows }
    $array = [System.Windows.Forms.ListViewItem[]]$Rows
    if ($script:InteropReady) {
        $comparer = New-Object TranslateNames.NaturalListViewComparer($script:SortColumn, $script:SortOrder)
        [System.Array]::Sort($array, $comparer)
    } else {
        $column = $script:SortColumn
        $descending = $script:SortOrder -eq [System.Windows.Forms.SortOrder]::Descending
        $array = [System.Windows.Forms.ListViewItem[]]@($Rows | Sort-Object -Property @{
            Expression = { if ($_.SubItems.Count -gt $column) { $_.SubItems[$column].Text } else { '' } }
        } -Descending:$descending)
    }
    return $array
}

function Clear-ResultsView {
    try { $lvResults.SelectedIndices.Clear() } catch { }
    $script:ViewRows.Clear()
    $lvResults.VirtualListSize = 0
    $lvResults.Invalidate()
}

function Append-ResultsRows {
    param([object[]]$Rows)
    $added = 0
    foreach ($row in $Rows) {
        if (Test-RowVisible $row) {
            $script:ViewRows.Add($row)
            $added++
        }
    }
    if ($added -gt 0) {
        $lvResults.VirtualListSize = $script:ViewRows.Count
        $lvResults.Invalidate()
    }
}

function Update-ResultsView {
    # Rebuilding the view invalidates the row the editor is floating over.
    if ($script:CellEditRow) { Complete-CellEdit -Cancel }
    $lvResults.BeginUpdate()
    try {
        try { $lvResults.SelectedIndices.Clear() } catch { }
        # Inline the filter predicate: for 20k rows a Where-Object + function call
        # per row costs seconds, while this loop is a few hundred ms.
        $hideUnchanged = [bool]$chkHide.Checked
        $failedOnly    = [bool]$chkFailedOnly.Checked
        $conflictOnly  = [bool]$chkConflictOnly.Checked
        $needle        = ([string]$txtFilter.Text).Trim()
        $hasFilter     = -not [string]::IsNullOrWhiteSpace($needle)
        $visible = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
        foreach ($row in $script:PreviewItems) {
            if ($hideUnchanged -and $row.Tag.BaseState -eq 'Unchanged') { continue }
            $state = [string]$row.Tag.State
            if ($failedOnly -and $state -ne 'Failed' -and $state -ne 'Error' -and $state -ne 'Missing') { continue }
            if ($conflictOnly -and $state -ne 'Conflict') { continue }
            if ($hasFilter) {
                $haystack = (@($row.SubItems | ForEach-Object { $_.Text }) -join ' | ')
                if ($haystack.IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            }
            $visible.Add($row)
        }
        $sorted = @(Sort-ResultsRows -Rows $visible.ToArray())
        $script:ViewRows.Clear()
        foreach ($row in $sorted) { $script:ViewRows.Add($row) }
        $lvResults.VirtualListSize = $script:ViewRows.Count
        $lvResults.Invalidate()
    } finally {
        $lvResults.EndUpdate()
    }
}

function Update-Counts {
    $total = $script:PreviewItems.Count
    if ($total -eq 0) {
        Set-Status 'No items in the queue.'
        return
    }

    # One pass with the filter inlined. The pipeline version (Where-Object plus a
    # function call per row) cost 1.6 s at 20 000 rows, on every edit now that
    # names are edited in the list.
    $hideUnchanged = [bool]$chkHide.Checked
    $failedOnly    = [bool]$chkFailedOnly.Checked
    $conflictOnly  = [bool]$chkConflictOnly.Checked
    $needle        = ([string]$txtFilter.Text).Trim()
    $hasFilter     = -not [string]::IsNullOrWhiteSpace($needle)

    $pending   = 0
    $unchanged = 0
    $conflicts = 0
    $failed    = 0
    $visible   = 0
    foreach ($row in $script:PreviewItems) {
        $state = [string]$row.Tag.State
        switch ($state) {
            'Unchanged' { $unchanged++ }
            'Conflict'  { $conflicts++; $pending++ }
            'Failed'    { $failed++ }
            'Renamed'   { }
            default     { $pending++ }
        }

        if ($hideUnchanged -and $row.Tag.BaseState -eq 'Unchanged') { continue }
        if ($failedOnly -and $state -ne 'Failed' -and $state -ne 'Error' -and $state -ne 'Missing') { continue }
        if ($conflictOnly -and $state -ne 'Conflict') { continue }
        if ($hasFilter) {
            $hit = $false
            foreach ($cell in $row.SubItems) {
                $text = [string]$cell.Text
                if ($text -and $text.IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit = $true; break }
            }
            if (-not $hit) { continue }
        }
        $visible++
    }

    $message = "$total scanned  |  $pending to rename  |  $unchanged unchanged"
    if ($conflicts -gt 0) { $message += "  |  $conflicts name collision(s)" }
    if ($failed -gt 0)    { $message += "  |  $failed translation failure(s)" }
    if ($visible -ne $total) { $message += "  |  showing $visible" }
    Set-Status $message
}

# Resolve the whole batch against the disk before anything moves, and show the
# real final leaf in the "Final target" column. This is the single place that
# decides whether a name will be suffixed, skipped, or reordered as a chain.
function Update-FinalPlan {
    foreach ($row in $script:PreviewItems) {
        # Renamed rows keep the leaf they actually got; others are recomputed.
        if ($row.Tag.State -ne 'Renamed' -and $row.SubItems.Count -gt 6) { $row.SubItems[6].Text = '' }
        if ($row.Tag.State -eq 'Conflict') { Set-RowState -Row $row -State $row.Tag.BaseState }
    }

    $applyRows = @($script:PreviewItems | Where-Object {
        $_.Tag.BaseState -ne 'Unchanged' -and $_.Tag.BaseState -ne 'Failed' -and $_.Tag.BaseState -ne 'Queued' -and $_.Tag.State -ne 'Renamed'
    })

    $script:FinalPlan = @()
    $script:PlanIndex = $null
    if ($applyRows.Count -eq 0) { return }

    $items = @($applyRows | ForEach-Object {
        [pscustomobject]@{
            FullPath    = $_.Tag.FullPath
            NewName     = $_.Tag.NewName
            IsContainer = [bool]$_.Tag.IsContainer
            Depth       = [int]$_.Tag.Depth
            ListRow     = $_
        }
    })

    $plan = @(Get-RenamePlan -Items $items -AutoSuffix ([bool]$chkAutoSuffix.Checked))
    foreach ($entry in $plan) {
        $listRow = $entry.Row.ListRow
        if ($entry.Target) {
            if ($listRow.SubItems.Count -gt 6) { $listRow.SubItems[6].Text = $entry.FinalLeaf }
            if ($entry.Note) { Set-RowState -Row $listRow -State 'Conflict' -Detail ('-> ' + $entry.FinalLeaf) }
        } else {
            if ($listRow.SubItems.Count -gt 6) { $listRow.SubItems[6].Text = $entry.Note }
            Set-RowState -Row $listRow -State 'Conflict' -Detail $entry.Note
        }
    }
    $script:FinalPlan = $plan
    $script:PlanIndex = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $plan) {
        $target = [string]$entry.Target
        if ($target) { $script:PlanIndex[$target] = $entry }
    }
}

#endregion

#region ---------------------------------------------------------- Dialogs

function Show-Message {
    param(
        [string]$Text,
        [string]$Title = $script:AppName,
        [string]$Buttons = 'OK',
        [string]$Icon = 'Information'
    )
    # Automation hook for the end-to-end smoke test only (see Startup).
    if ($env:TRANSLATENAMES_SMOKE_APPLY -or $env:TRANSLATENAMES_SMOKE_SETTINGS) { return [System.Windows.Forms.DialogResult]::Yes }
    return [System.Windows.Forms.MessageBox]::Show($form, $Text, $Title, $Buttons, $Icon)
}

# Themed replacement for Microsoft.VisualBasic InputBox, which is unavailable
# on PowerShell 7 and always renders light.
function Show-InputDialog {
    param(
        [string]$Title,
        [string]$Prompt,
        [string]$Value
    )

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text            = $Title
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.StartPosition   = 'CenterParent'
    $dialog.MinimizeBox     = $false
    $dialog.MaximizeBox     = $false
    $dialog.ClientSize      = New-Object System.Drawing.Size((Scale-Px 560), (Scale-Px 190))
    $dialog.BackColor       = $script:Theme.Background
    $dialog.ForeColor       = $script:Theme.Foreground
    $dialog.Font            = $form.Font

    $label = New-PlainLabel
    $label.Text      = $Prompt
    $label.Location  = New-Object System.Drawing.Point((Scale-Px 14), (Scale-Px 14))
    $label.Size      = New-Object System.Drawing.Size((Scale-Px 532), (Scale-Px 50))
    $label.ForeColor = $script:Theme.Foreground

    $input = New-Object System.Windows.Forms.TextBox
    $input.Text        = $Value
    $input.Location    = New-Object System.Drawing.Point((Scale-Px 14), (Scale-Px 74))
    $input.Size        = New-Object System.Drawing.Size((Scale-Px 532), (Scale-Px 30))
    $input.BorderStyle = 'FixedSingle'
    $input.BackColor   = $script:Theme.ControlBack
    $input.ForeColor   = $script:Theme.ControlFore

    $ok = New-AccentButton -Text 'OK' -Accent $script:AccentPrimary -Width 100
    $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK

    $cancel = New-AccentButton -Text 'Cancel' -Accent $script:AccentNeutral -Width 100
    $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $buttonY = $dialog.ClientSize.Height - (Scale-Px 14) - $ok.Height
    $cancel.Location = New-Object System.Drawing.Point(($dialog.ClientSize.Width - (Scale-Px 14) - $cancel.Width), $buttonY)
    $ok.Location     = New-Object System.Drawing.Point(($cancel.Location.X - $ok.Width - (Scale-Px 10)), $buttonY)

    $dialog.Controls.AddRange(@($label, $input, $ok, $cancel))
    $dialog.AcceptButton = $ok
    $dialog.CancelButton = $cancel
    $dialog.Add_Shown({
        if ($script:InteropReady -and $script:IsDark) {
            [TranslateNames.Native]::SetDarkTitleBar($dialog.Handle, $true)
        }
        $input.SelectAll()
        $input.Focus()
    })

    try {
        if ($dialog.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
            return $input.Text
        }
        return $null
    } finally {
        $dialog.Dispose()
    }
}

function Select-FolderDialog {
    param([string]$Initial)
    $browser = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $browser.Description  = 'Select the folder whose names should be translated'
        $browser.ShowNewFolderButton = $false
        if ($Initial -and (Test-Path -LiteralPath $Initial -PathType Container)) {
            $browser.SelectedPath = $Initial
        }
        if ($browser.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
            return $browser.SelectedPath
        }
        return $null
    } finally {
        $browser.Dispose()
    }
}

# Glossary editor. Works on a copy of the loaded terms; edits reach disk only
# when the user clicks Save glossary.
$script:GlossaryEditTerms   = New-Object System.Collections.Generic.List[object]
$script:GlossaryListView    = $null
$script:GlossarySourceBox   = $null
$script:GlossaryTargetBox   = $null
$script:GlossaryCaseBox     = $null
$script:GlossaryStatus      = $null
$script:GlossaryDialogSaved = $false

function Initialize-GlossaryEditor {
    param([object[]]$Terms = @())
    $script:GlossaryEditTerms = New-Object System.Collections.Generic.List[object]
    foreach ($term in @($Terms)) {
        if ($null -eq $term) { continue }
        $source = [string]$term.Source
        $target = [string]$term.Target
        if ([string]::IsNullOrWhiteSpace($source) -or [string]::IsNullOrWhiteSpace($target)) { continue }
        $script:GlossaryEditTerms.Add([pscustomobject]@{
            Source        = $source
            Target        = $target
            CaseSensitive = [bool]$term.CaseSensitive
        })
    }
}

function Update-GlossaryEditorView {
    param([int]$SelectIndex = -1)
    if (-not $script:GlossaryListView) { return }
    $list = $script:GlossaryListView
    $list.BeginUpdate()
    try {
        $list.Items.Clear()
        foreach ($term in $script:GlossaryEditTerms) {
            $item = New-Object System.Windows.Forms.ListViewItem([string]$term.Source)
            [void]$item.SubItems.Add([string]$term.Target)
            [void]$item.SubItems.Add($(if ($term.CaseSensitive) { 'yes' } else { 'no' }))
            [void]$list.Items.Add($item)
        }
    } finally {
        $list.EndUpdate()
    }
    if ($SelectIndex -ge 0 -and $SelectIndex -lt $list.Items.Count) {
        $list.SelectedItems.Clear()
        $list.Items[$SelectIndex].Selected = $true
        $list.Items[$SelectIndex].Focused = $true
        $list.EnsureVisible($SelectIndex)
    }
}

function Set-GlossaryEditorFields {
    param([int]$Index)
    $source = ''; $target = ''; $case = $false
    if ($Index -ge 0 -and $Index -lt $script:GlossaryEditTerms.Count) {
        $term = $script:GlossaryEditTerms[$Index]
        $source = [string]$term.Source
        $target = [string]$term.Target
        $case = [bool]$term.CaseSensitive
    }
    if ($script:GlossarySourceBox) { $script:GlossarySourceBox.Text = $source }
    if ($script:GlossaryTargetBox) { $script:GlossaryTargetBox.Text = $target }
    if ($script:GlossaryCaseBox) { $script:GlossaryCaseBox.Checked = $case }
}

function Set-GlossaryEditorStatus {
    param([string]$Text)
    if ($script:GlossaryStatus) { $script:GlossaryStatus.Text = $Text }
}

function Add-GlossaryEditorTerm {
    # Add or update one term (same source and case mode = same term).
    param([string]$Source, [string]$Target, [bool]$CaseSensitive = $false)
    $source = $Source.Trim()
    $target = $Target.Trim()
    if (-not $source -or -not $target) { return -1 }
    $index = -1
    for ($i = 0; $i -lt $script:GlossaryEditTerms.Count; $i++) {
        $existing = $script:GlossaryEditTerms[$i]
        if ([string]::Equals([string]$existing.Source, $source, [System.StringComparison]::OrdinalIgnoreCase) -and [bool]$existing.CaseSensitive -eq $CaseSensitive) {
            $index = $i
            break
        }
    }
    if ($index -ge 0) {
        $script:GlossaryEditTerms[$index].Source = $source
        $script:GlossaryEditTerms[$index].Target = $target
    } else {
        $script:GlossaryEditTerms.Add([pscustomobject]@{ Source = $source; Target = $target; CaseSensitive = $CaseSensitive })
        $index = $script:GlossaryEditTerms.Count - 1
    }
    Update-GlossaryEditorView -SelectIndex $index
    Set-GlossaryEditorFields -Index $index
    Set-GlossaryEditorStatus ('{0} term(s) - not saved yet' -f $script:GlossaryEditTerms.Count)
    return $index
}

function Remove-GlossaryEditorTerm {
    param([int]$Index)
    if ($Index -lt 0 -or $Index -ge $script:GlossaryEditTerms.Count) { return $false }
    $script:GlossaryEditTerms.RemoveAt($Index)
    $next = if ($Index -lt $script:GlossaryEditTerms.Count) { $Index } else { $script:GlossaryEditTerms.Count - 1 }
    Update-GlossaryEditorView -SelectIndex $next
    Set-GlossaryEditorFields -Index $next
    Set-GlossaryEditorStatus ('{0} term(s) - not saved yet' -f $script:GlossaryEditTerms.Count)
    return $true
}

function Save-GlossaryEdits {
    param([string]$Path = $script:GlossaryPath)
    $preamble = Get-GlossaryPreamble -Path $Path
    Save-GlossaryTerms -Path $Path -Terms ($script:GlossaryEditTerms.ToArray()) -Preamble $preamble
    return $true
}

function New-GlossaryDialog {
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text            = "$script:AppName - Glossary"
    $dialog.FormBorderStyle = 'Sizable'
    $dialog.StartPosition   = 'CenterParent'
    $dialog.MinimizeBox     = $false
    $dialog.ShowInTaskbar   = $false
    $dialog.KeyPreview      = $true
    $dialog.BackColor       = $script:Theme.Background
    $dialog.ForeColor       = $script:Theme.Foreground
    $dialog.Font            = $form.Font
    $dialog.ClientSize      = New-Object System.Drawing.Size((Scale-Px 680), (Scale-Px 520))
    $dialog.MinimumSize     = New-Object System.Drawing.Size((Scale-Px 540), (Scale-Px 400))

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock        = 'Fill'
    $layout.ColumnCount = 1
    $layout.RowCount    = 4
    $layout.Padding     = New-Object System.Windows.Forms.Padding((Scale-Px 14))
    $layout.BackColor   = $script:Theme.Background
    [void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $listView = New-Object System.Windows.Forms.ListView
    $listView.Dock          = 'Fill'
    $listView.View          = 'Details'
    $listView.FullRowSelect = $true
    $listView.MultiSelect   = $false
    $listView.HideSelection = $false
    $listView.GridLines     = $false
    $listView.BorderStyle   = 'FixedSingle'
    $listView.BackColor     = $script:Theme.ControlBack
    $listView.ForeColor     = $script:Theme.ControlFore
    $listView.Margin        = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
    [void]$listView.Columns.Add('Source', (Scale-Px 220))
    [void]$listView.Columns.Add('Target', (Scale-Px 220))
    [void]$listView.Columns.Add('Case-sensitive', (Scale-Px 100))
    $script:GlossaryListView = $listView

    $hint = New-PlainLabel
    $hint.Text      = 'Terms replace whole words after translation, longest first. Case-sensitive terms match only that exact casing.'
    $hint.AutoSize  = $false
    $hint.Dock      = 'Fill'
    $hint.Height    = (Scale-Px 34)
    $hint.ForeColor = $script:Theme.Subtle
    $hint.BackColor = $script:Theme.Background
    $hint.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 6))

    $fields = New-Object System.Windows.Forms.TableLayoutPanel
    $fields.Dock         = 'Fill'
    $fields.AutoSize     = $true
    $fields.AutoSizeMode = 'GrowAndShrink'
    $fields.ColumnCount  = 4
    $fields.RowCount     = 2
    $fields.BackColor    = $script:Theme.Background
    $fields.Margin       = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 8))
    [void]$fields.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$fields.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    [void]$fields.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$fields.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    [void]$fields.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$fields.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $lblSource = New-ThemedLabel -Text 'Source word(s)'
    $lblTarget = New-ThemedLabel -Text 'Target word(s)'
    $sourceBox = New-ThemedTextBox
    $targetBox = New-ThemedTextBox
    $sourceBox.Margin = New-Object System.Windows.Forms.Padding(0, (Scale-Px 4), (Scale-Px 12), (Scale-Px 4))
    $targetBox.Margin = New-Object System.Windows.Forms.Padding(0, (Scale-Px 4), 0, (Scale-Px 4))
    $script:GlossarySourceBox = $sourceBox
    $script:GlossaryTargetBox = $targetBox

    $caseBox = New-ThemedCheckBox -Text 'Case-sensitive' -Checked $false
    $caseBox.BackColor = $script:Theme.Background
    $script:GlossaryCaseBox = $caseBox

    $status = New-PlainLabel
    $status.Text      = ''
    $status.AutoSize  = $false
    $status.Dock      = 'Fill'
    $status.AutoEllipsis = $true
    $status.TextAlign = 'MiddleRight'
    $status.ForeColor = $script:Theme.Subtle
    $status.BackColor = $script:Theme.Background
    $status.Margin    = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)
    $script:GlossaryStatus = $status

    $fields.Controls.Add($lblSource, 0, 0)
    $fields.Controls.Add($sourceBox, 1, 0)
    $fields.Controls.Add($lblTarget, 2, 0)
    $fields.Controls.Add($targetBox, 3, 0)
    $fields.Controls.Add($caseBox,   0, 1)
    $fields.SetColumnSpan($caseBox, 2)
    $fields.Controls.Add($status,    2, 1)
    $fields.SetColumnSpan($status, 2)

    $actions = New-Object System.Windows.Forms.TableLayoutPanel
    $actions.Dock         = 'Fill'
    $actions.AutoSize     = $true
    $actions.AutoSizeMode = 'GrowAndShrink'
    $actions.ColumnCount  = 2
    $actions.RowCount     = 1
    $actions.BackColor    = $script:Theme.Background
    $actions.Margin       = New-Object System.Windows.Forms.Padding(0)
    [void]$actions.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$actions.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $leftActions = New-Object System.Windows.Forms.FlowLayoutPanel
    $leftActions.Dock         = 'Fill'
    $leftActions.AutoSize     = $true
    $leftActions.AutoSizeMode = 'GrowAndShrink'
    $leftActions.WrapContents = $false
    $leftActions.Margin       = New-Object System.Windows.Forms.Padding(0)

    $rightActions = New-Object System.Windows.Forms.FlowLayoutPanel
    $rightActions.Dock         = 'Fill'
    $rightActions.AutoSize     = $true
    $rightActions.AutoSizeMode = 'GrowAndShrink'
    $rightActions.WrapContents = $false
    $rightActions.Margin       = New-Object System.Windows.Forms.Padding(0)

    $btnAddOrUpdate = New-AccentButton -Text 'Add / Update' -Accent $script:AccentPrimary -Width 112
    $btnRemove      = New-AccentButton -Text 'Remove'       -Accent $script:AccentNeutral -Width 84
    $btnClearFields = New-AccentButton -Text 'Clear fields' -Accent $script:AccentNeutral -Width 100
    $btnSave        = New-AccentButton -Text 'Save glossary' -Accent $script:AccentApply -Width 116
    $btnCancel      = New-AccentButton -Text 'Cancel'       -Accent $script:AccentNeutral -Width 80
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(0)
    foreach ($button in @($btnAddOrUpdate, $btnRemove, $btnClearFields)) { [void]$leftActions.Controls.Add($button) }
    foreach ($button in @($btnSave, $btnCancel)) { [void]$rightActions.Controls.Add($button) }

    $actions.Controls.Add($leftActions,  0, 0)
    $actions.Controls.Add($rightActions, 1, 0)

    $layout.Controls.Add($listView, 0, 0)
    $layout.Controls.Add($hint,     0, 1)
    $layout.Controls.Add($fields,   0, 2)
    $layout.Controls.Add($actions,  0, 3)
    $dialog.Controls.Add($layout)

    $listView.Add_SelectedIndexChanged({
        param($sender, $e)
        if ($sender.SelectedIndices.Count -gt 0) {
            Set-GlossaryEditorFields -Index ([int]$sender.SelectedIndices[0])
        }
    })
    $listView.Add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -eq 'Delete' -and $sender.SelectedIndices.Count -gt 0) {
            [void](Remove-GlossaryEditorTerm -Index ([int]$sender.SelectedIndices[0]))
            $e.Handled = $true
        }
    })
    $btnAddOrUpdate.Add_Click({
        $source = if ($script:GlossarySourceBox) { $script:GlossarySourceBox.Text } else { '' }
        $target = if ($script:GlossaryTargetBox) { $script:GlossaryTargetBox.Text } else { '' }
        if ([string]::IsNullOrWhiteSpace($source) -or [string]::IsNullOrWhiteSpace($target)) {
            Set-GlossaryEditorStatus 'Enter both a source and a target.'
            return
        }
        $case = [bool]($script:GlossaryCaseBox -and $script:GlossaryCaseBox.Checked)
        [void](Add-GlossaryEditorTerm -Source $source -Target $target -CaseSensitive $case)
    })
    $btnRemove.Add_Click({
        $index = -1
        if ($script:GlossaryListView -and $script:GlossaryListView.SelectedIndices.Count -gt 0) {
            $index = [int]$script:GlossaryListView.SelectedIndices[0]
        }
        if ($index -lt 0) { Set-GlossaryEditorStatus 'Select a term to remove.'; return }
        [void](Remove-GlossaryEditorTerm -Index $index)
    })
    $btnClearFields.Add_Click({
        if ($script:GlossaryListView) { $script:GlossaryListView.SelectedItems.Clear() }
        Set-GlossaryEditorFields -Index -1
        Set-GlossaryEditorStatus ('{0} term(s)' -f $script:GlossaryEditTerms.Count)
        if ($script:GlossarySourceBox) { $script:GlossarySourceBox.Focus() }
    })
    $btnSave.Add_Click({
        param($sender, $e)
        try {
            Save-GlossaryEdits | Out-Null
            $script:GlossaryDialogSaved = $true
            $sender.FindForm().Close()
        } catch {
            Set-GlossaryEditorStatus ("Could not save: " + $_.Exception.Message)
        }
    })
    $btnCancel.Add_Click({ param($sender, $e) $sender.FindForm().Close() })
    $dialog.Add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -eq 'Escape') { $sender.Close(); $e.Handled = $true }
    })
    $dialog.Add_Shown({
        param($sender, $e)
        if ($script:InteropReady -and $script:IsDark) {
            [TranslateNames.Native]::SetDarkTitleBar($sender.Handle, $true)
        }
        if ($script:GlossarySourceBox) { $script:GlossarySourceBox.Focus() }
    })
    return $dialog
}

function Show-GlossaryDialog {
    param([object[]]$Terms = @())
    Initialize-GlossaryEditor -Terms $Terms
    $script:GlossaryDialogSaved = $false
    $dialog = New-GlossaryDialog
    try {
        Update-GlossaryEditorView
        Set-GlossaryEditorFields -Index -1
        Set-GlossaryEditorStatus ('{0} term(s)' -f $script:GlossaryEditTerms.Count)
        [void]$dialog.ShowDialog($form)
    } finally {
        $script:GlossaryListView  = $null
        $script:GlossarySourceBox = $null
        $script:GlossaryTargetBox = $null
        $script:GlossaryCaseBox   = $null
        $script:GlossaryStatus    = $null
        $dialog.Dispose()
    }
    return [bool]$script:GlossaryDialogSaved
}

# Help / Info. One window for the quick guide, the glossary entry point, data
# locations and diagnostics.
function New-HelpDialog {
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text            = "$script:AppName $script:AppVersion - Help"
    $dialog.FormBorderStyle = 'Sizable'
    $dialog.StartPosition   = 'CenterParent'
    $dialog.MinimizeBox     = $false
    $dialog.ShowInTaskbar   = $false
    $dialog.KeyPreview      = $true
    $dialog.BackColor       = $script:Theme.Background
    $dialog.ForeColor       = $script:Theme.Foreground
    $dialog.Font            = $form.Font
    $dialog.ClientSize      = New-Object System.Drawing.Size((Scale-Px 900), (Scale-Px 600))
    $dialog.MinimumSize     = New-Object System.Drawing.Size((Scale-Px 700), (Scale-Px 440))

    $about = @(
        ("Version: " + $script:AppVersion)
        ("Windows PowerShell: " + $PSVersionTable.PSVersion.ToString())
        ("Display scale: " + $script:DpiScale + "x")
        ("Provider: " + [string]$script:Settings.Provider + "   Target: " + [string]$script:Settings.TargetLanguage)
        ''
        'Data folder:'
        ('  ' + $script:DataDir)
        ('  settings.json      - window, provider, naming and filter settings')
        ('  glossary.csv       - ' + $script:GlossaryPath)
        ('  cache.json         - cached translations (safe to delete)')
        ('  undo-journal.jsonl - undo history for Apply renames')
        ('  translate-names.log - diagnostics written by Preview and Apply')
        ''
        ('Languages available: ' + $script:LangMap.Count)
        ('Glossary terms loaded: ' + @($script:Glossary).Count)
        ''
        'Command line:'
        '  TranslateNamesApp.ps1 [-Path <folder>] [-Help]'
        '  TranslateNamesApp.ps1 -Plan <folder> [-To <language>] [-From <language>]'
        '  TranslateNamesApp.ps1 -SelfTest [-DataDir <folder>]'
        '  TranslateNamesApp.ps1 -SmokeTest [-Path <folder>]'
        ''
        'This is a single PowerShell script. LaxisFilenamesTranslator.exe only embeds it.'
        'Settings and logs stay in the data folder above; nothing is uploaded'
        'except the names sent to the selected translation provider.'
    )

    $sections = @(
        [pscustomobject]@{ Title = 'Quick start'; Body = @'
1. Drop a folder or files onto the window (or click Browse...). The list
   fills at once - nothing is sent anywhere yet.
2. Check From and To. Auto-Detect guesses the source language per name.
3. Click Preview translations (F5). Each row shows its new name, status
   and final target.
4. Edit any new name in place (double-click or F2), then click
   Apply renames.
5. Renamed too much? Click Undo last apply. It reverses one apply batch.

Nothing on disk changes before Apply renames. Clear list only empties the
window. "Offline (cached only)" translates from the cache and never sends
a network request.
'@ }
        [pscustomobject]@{ Title = 'Preview, apply and undo'; Body = @'
Preview translates the queued names and builds the rename plan. Names
already in the target language are skipped when "Skip names already in the
target language" is on. Rows that would collide show "Conflict"; with
auto-suffix on they become "Name (1)", otherwise they are skipped.

Apply renames deepest paths first, so children move before their parent
folder. Every rename is written to the undo journal; Undo last apply
replays one apply batch in reverse. If something blocks a rename (a file is
open, a name is taken), the row keeps its old name and the status says why.
Apply can also write a CSV log (Options > Output).

Cancel stops the running scan or apply. Names already finished stay in
place and stay journalled, so Undo covers them.
'@ }
        [pscustomobject]@{ Title = 'Options'; Body = @'
Options (top right) holds everything that is not part of the daily flow:

Translation  Provider (Google or DeepL), DeepL key, request delay,
             Batch Google requests, Skip names already in the target language,
             Open Google Translate (test or clear a Google block).
Names        Capitalisation, name template, max length, release tags,
             auto-suffix.
What to scan include files, folders, subfolders and hidden items; max depth;
             skip extensions; skip folders; exclude regex.
Output       Write a CSV rename log on apply.

Name template tokens: {translated} {original} {lang}. Leave the template
empty to use {translated}. "Batch Google requests" sends up to 24 names per
request and falls back to single requests when a batch is refused. DeepL and
offline scans never batch. Export, Import and Reset defaults live at the
bottom of the Options dialog.
'@ }
        [pscustomobject]@{ Title = 'Glossary'; Body = @'
glossary.csv maps source words to fixed target words:

  source,target,case
  Amaterasu,Shrine Light,no
  NASA,NASA,yes

Terms match whole words after translation, longest first. "case = yes"
matches only that exact casing. Use "Edit glossary..." below or edit
glossary.csv by hand: quoted fields and commas inside quotes are supported.
The next Preview loads the saved file.

Press F1 for this window at any time. "Copy diagnostics" puts version,
paths, provider state and the latest log lines on the clipboard.
'@ }
        [pscustomobject]@{ Title = 'Keyboard shortcuts'; Body = @'
F5              preview translations
F1              open this help
F2              edit the selected row's new name
Enter / Tab     in the editor: save and move to the next row
Shift+Tab       in the editor: save and move to the previous row
Esc             in the editor: abandon the change
                otherwise: cancel the scan/apply, or clear the Find box
Delete          remove selected rows from the queue
Ctrl+A          select all rows
Ctrl+C          copy selected rows
Ctrl+Z          undo the last apply
Ctrl+F          focus the Find box
Ctrl+D          copy diagnostics to the clipboard
'@ }
        [pscustomobject]@{ Title = 'Providers and troubleshooting'; Body = @'
Google   No key needed. Batch requests are split automatically; if a batch
         is refused the app returns to single requests.
DeepL    Needs an auth key (Options). Keys ending in :fx use the free API
         endpoint. The app maps its language names to DeepL codes.

429, quota or a "Sorry" page  Translation stops at once. Cached names stay.
                               Click Yes to open Google Translate, translate
                               a word in the browser, then Preview again.
                               Options > Open Google Translate opens it too.
503, timeouts, empty replies  The scan pauses with backoff (5s, 10s, 20s).
                               A fourth event within two minutes stops it.
HTML reply                    Treated as fatal; nothing is renamed.
"Stopped:" in the status bar  Read the message; failed rows cannot be applied.
Offline (cached only)         Uncached names are marked Skipped (offline).
No names in the list          Check the Find box and the three filter boxes.
'@ }
    )

    $sections += [pscustomobject]@{ Title = 'About this install'; Body = ($about -join [Environment]::NewLine) }

    $layout = New-Object System.Windows.Forms.TableLayoutPanel
    $layout.Dock        = 'Fill'
    $layout.ColumnCount = 2
    $layout.RowCount    = 2
    $layout.Padding     = New-Object System.Windows.Forms.Padding((Scale-Px 12))
    $layout.BackColor   = $script:Theme.Background
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$layout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))

    $sectionList = New-Object System.Windows.Forms.ListBox
    $sectionList.Dock           = 'Fill'
    $sectionList.BorderStyle    = 'FixedSingle'
    $sectionList.BackColor      = $script:Theme.ControlBack
    $sectionList.ForeColor      = $script:Theme.ControlFore
    $sectionList.IntegralHeight = $false
    $sectionList.Margin         = New-Object System.Windows.Forms.Padding(0, 0, (Scale-Px 10), (Scale-Px 10))
    foreach ($section in $sections) { [void]$sectionList.Items.Add($section.Title) }
    # The list column follows the widest section title, so no title is cut at
    # 100% scaling or with a different UI font.
    $titleWidth = 0
    foreach ($section in $sections) {
        # Measure with the dialog font: the list is not parented yet, so its
        # own Font is still the smaller system default.
        $measured = [System.Windows.Forms.TextRenderer]::MeasureText($section.Title, $dialog.Font).Width
        if ($measured -gt $titleWidth) { $titleWidth = $measured }
    }
    [void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, [Math]::Max((Scale-Px 190), ($titleWidth + (Scale-Px 24))))))
    [void]$layout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))

    # A plain multi-line TextBox (not RichTextBox): the help text is plain
    # monospace text, and RichTextBox does not paint in DrawToBitmap captures.
    $bodyBox = New-Object System.Windows.Forms.TextBox
    $bodyBox.Multiline   = $true
    $bodyBox.Dock        = 'Fill'
    $bodyBox.ReadOnly    = $true
    $bodyBox.BorderStyle = 'FixedSingle'
    $bodyBox.BackColor   = $script:Theme.ControlBack
    $bodyBox.ForeColor   = $script:Theme.ControlFore
    $bodyBox.Font        = New-Object System.Drawing.Font('Consolas', 9.75, [System.Drawing.FontStyle]::Regular)
    $bodyBox.WordWrap    = $true
    $bodyBox.ScrollBars  = 'Vertical'
    $bodyBox.Margin      = New-Object System.Windows.Forms.Padding(0, 0, 0, (Scale-Px 10))

    $sectionList.Add_SelectedIndexChanged({
        param($sender, $e)
        if ($sender.SelectedIndex -ge 0 -and $script:HelpSections -and $script:HelpBodyBox) {
            $script:HelpBodyBox.Text = $script:HelpSections[$sender.SelectedIndex].Body
            $script:HelpBodyBox.SelectionStart = 0
            $script:HelpBodyBox.SelectionLength = 0
        }
    })
    $script:HelpSections = $sections
    $script:HelpBodyBox  = $bodyBox
    $startIndex = 0
    if ($env:TRANSLATENAMES_SMOKE_HELP_INDEX) {
        try {
            $candidateIndex = [int]$env:TRANSLATENAMES_SMOKE_HELP_INDEX
            if ($candidateIndex -ge 0 -and $candidateIndex -lt $sections.Count) { $startIndex = $candidateIndex }
        } catch { }
    }
    $sectionList.SelectedIndex = $startIndex
    $bodyBox.Text = $sections[$startIndex].Body

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock          = 'Fill'
    $buttons.AutoSize      = $true
    $buttons.AutoSizeMode  = 'GrowAndShrink'
    $buttons.FlowDirection = 'LeftToRight'
    $buttons.WrapContents  = $true
    $buttons.Margin        = New-Object System.Windows.Forms.Padding(0)

    $btnGlossary  = New-AccentButton -Text 'Edit glossary...'  -Accent $script:AccentPrimary -Width 124
    $btnOpenData  = New-AccentButton -Text 'Open data folder' -Accent $script:AccentNeutral -Width 136
    $btnCopyDiag  = New-AccentButton -Text 'Copy diagnostics' -Accent $script:AccentNeutral -Width 136

    $btnGlossary.Add_Click({
        try {
            $current = Import-Glossary
            if (Show-GlossaryDialog -Terms $current) {
                $script:Glossary = Import-Glossary
                $script:GlossaryRevision++
            }
        } catch {
            [void](Show-Message -Text ("Could not open the glossary: " + $_.Exception.Message) -Title 'Glossary' -Icon 'Warning')
        }
    })
    $btnOpenData.Add_Click({
        try {
            Initialize-DataDir
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $script:DataDir)
        } catch { }
    })
    $btnCopyDiag.Add_Click({
        if (Copy-Diagnostics) {
            [void](Show-Message -Text 'Diagnostics copied to the clipboard.' -Title 'Diagnostics' -Icon 'Information')
        }
    })

    $script:HelpButtons = @($btnGlossary, $btnOpenData, $btnCopyDiag)
    foreach ($button in $script:HelpButtons) { [void]$buttons.Controls.Add($button) }

    $layout.Controls.Add($sectionList, 0, 0)
    $layout.Controls.Add($bodyBox,     1, 0)
    $layout.Controls.Add($buttons,     0, 1)
    $layout.SetColumnSpan($buttons, 2)
    $dialog.Controls.Add($layout)

    $dialog.Add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -eq 'Escape') {
            $sender.Close()
            $e.Handled = $true
        }
    })

    return $dialog
}

function Show-HelpDialog {
    $dialog = New-HelpDialog
    try {
        return $dialog.ShowDialog($form)
    } finally {
        $dialog.Dispose()
    }
}

#endregion

#region ---------------------------------------------------------- Rename engine

# Invoke-EntryRename, Resolve-TargetPath, Invoke-PlannedRename and
# Invoke-PlannedUndo live in the shared helper source so the offline self-test
# exercises the exact same transaction code the GUI applies.

#endregion

#region ---------------------------------------------------------- Undo journal

# Load the pending batches from the JSONL journal and expose the newest one in
# $script:UndoJournal (what the Undo button acts on). Older batches stay on
# disk and become undoable once the newest one has been reverted.
function Refresh-UndoState {
    $batches = @(Get-PendingJournalBatches -Records (Get-JournalRecords))
    $script:UndoBatches = @($batches)
    $script:UndoJournal = New-Object System.Collections.Generic.List[object]

    if ($batches.Count -eq 0) { return }

    $latest = $batches[$batches.Count - 1]
    foreach ($entry in $latest.Entries) { $script:UndoJournal.Add($entry) }
}

function Get-UndoBatchSummary {
    if ($script:UndoBatches.Count -eq 0) { return '' }
    $latest = $script:UndoBatches[$script:UndoBatches.Count - 1]
    $older = $script:UndoBatches.Count - 1
    $summary = "Undo available: {0} rename(s) from {1}." -f $latest.Entries.Count, $latest.Timestamp
    if ($older -gt 0) { $summary += " {0} older batch(es) also pending." -f $older }
    return $summary
}

#endregion

#region ---------------------------------------------------------- Worker plumbing

$script:ScanTotal     = 0
$script:ScanProcessed = 0
$script:ScanFinished  = $false
$script:Warnings      = New-Object System.Collections.Generic.List[string]

$timerDrain = New-Object System.Windows.Forms.Timer
$timerDrain.Interval = 75

$timerJob = New-Object System.Windows.Forms.Timer
$timerJob.Interval = 10

function Clear-ScanWorker {
    param([switch]$Abandon)
    # -Abandon is used when the window is closing: waiting on EndInvoke could
    # block for up to the HTTP timeout, and the process is about to exit anyway.
    if (-not $Abandon) {
        foreach ($worker in @($script:Workers)) {
            try {
                if ($worker.PowerShell -and $worker.Handle) { [void]$worker.PowerShell.EndInvoke($worker.Handle) }
            } catch { }
            try { if ($worker.PowerShell) { $worker.PowerShell.Dispose() } } catch { }
            try {
                if ($worker.Runspace) {
                    $worker.Runspace.Close()
                    $worker.Runspace.Dispose()
                }
            } catch { }
        }
    }
    $script:Workers     = @()
    $script:PowerShell  = $null
    $script:Runspace    = $null
    $script:AsyncHandle = $null
}

function Set-BusyState {
    param([bool]$Busy, [string]$Activity = '')
    $script:Busy = $Busy
    $btnPreview.Enabled = -not $Busy
    $btnBrowse.Enabled  = -not $Busy
    $btnCancel.Enabled  = $Busy
    if ($btnClear) { $btnClear.Enabled = -not $Busy }
    if ($Busy) {
        $btnApply.Enabled = $false
        $btnUndo.Enabled  = $false
    } else {
        $pending = @($script:PreviewItems | Where-Object {
            $_.Tag.BaseState -ne 'Unchanged' -and $_.Tag.BaseState -ne 'Failed' -and $_.Tag.BaseState -ne 'Queued' -and $_.Tag.State -ne 'Renamed'
        }).Count
        $btnApply.Enabled = ($pending -gt 0)
        $btnUndo.Enabled  = ($script:UndoJournal.Count -gt 0)
    }
    $script:BusyActivity = $Activity
}

# Refresh the buttons without pretending the window is idle. Row actions used
# to call Set-BusyState -Busy $false, which re-enabled Preview in the middle of
# a scan (starting a second one orphans the running workers) and disabled
# Cancel in the middle of an apply.
function Update-ActionState {
    Set-BusyState -Busy ([bool]$script:Busy) -Activity $script:BusyActivity
}

function Complete-Scan {
    $timerDrain.Stop()
    Clear-ScanWorker

    $fatal = if ($script:Context) { $script:Context.FatalError } else { $null }
    $cancelled = if ($script:Context) { [bool]$script:Context.Cancel } else { $false }
    $listOnly = if ($script:Context) { [bool]$script:Context.ListOnly } else { $false }

    Update-FinalPlan
    Update-ResultsView
    Save-TranslationCacheIfChanged
    Set-Progress 1 1
    Set-BusyState -Busy $false
    $script:ScanNotice = ''
    Update-Counts

    if ($fatal) {
        Set-Status "Stopped: $fatal"
        $providerNow = if ($cmbProvider) { [string]$cmbProvider.SelectedItem } else { [string]$script:Settings.Provider }
        if (Test-GoogleThrottleStop -Provider $providerNow -Message $fatal) {
            $prompt = $fatal + [Environment]::NewLine + [Environment]::NewLine +
                'Google is blocking translation from this network for now. Open Google Translate in your browser, translate one word or sentence there, then click Preview translations again in this app.' + [Environment]::NewLine + [Environment]::NewLine +
                'Yes = open Google Translate in your browser      No = close'
            $answer = Show-Message -Text $prompt -Title 'Google Translate is throttling this network' -Buttons 'YesNo' -Icon 'Warning'
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) { [void](Open-GoogleTranslate) }
        } else {
            [void](Show-Message -Text $fatal -Title 'Translation stopped' -Icon 'Warning')
        }
    } elseif ($cancelled) {
        Set-Status ("Cancelled after {0} item(s)." -f $script:PreviewItems.Count)
    } elseif ($listOnly) {
        Set-Status ("{0} item(s) listed. Press Preview translations (F5) to translate them." -f $script:PreviewItems.Count)
    }

    if ($script:Warnings.Count -gt 0) {
        $lblStatus.Text += "  |  $($script:Warnings.Count) warning(s)"
    }
    $tooltip.SetToolTip($lblStatus, (($script:Warnings | Select-Object -First 20) -join [Environment]::NewLine))

    $script:Context = $null
}

function Receive-WorkerMessages {
    if (-not $script:Context) { $timerDrain.Stop(); return }

    $message = $null
    $newRows = New-Object System.Collections.Generic.List[System.Windows.Forms.ListViewItem]
    $drained = 0

    while ($drained -lt 400 -and $script:Context.Queue.TryDequeue([ref]$message)) {
        $drained++
        switch ($message.Kind) {
            'Total' {
                $script:ScanTotal = [int]$message.Value
                if ($script:ScanTotal -eq 0) { Set-Status 'Nothing matched the current filters.' }
            }
            'Status' {
                $statusText = [string]$message.Text
                if ($statusText -match '^Provider busy') {
                    # Backoff notice: keep it visible on the progress line instead
                    # of letting the next "Translating x of y" overwrite it.
                    $script:ScanNotice = $statusText
                    $tooltip.SetToolTip($lblStatus, $statusText)
                } elseif (-not $script:ScanNotice) {
                    Set-Status $statusText
                }
            }
            'Warn'   { $script:Warnings.Add([string]$message.Text) }
            'Item'   {
                $row = New-PreviewRow $message
                $script:PreviewItems.Add($row)
                if (Test-RowVisible $row) { $newRows.Add($row) }
                $script:ScanProcessed = [Math]::Max([int]$script:ScanProcessed, [int]$message.Processed)
            }
            'Done'   { $script:ScanFinished = $true }
        }
    }

    if ($newRows.Count -gt 0) {
        Append-ResultsRows -Rows $newRows.ToArray()
    }

    if ($script:ScanTotal -gt 0 -and -not $script:ScanFinished) {
        Set-Progress $script:ScanProcessed $script:ScanTotal
        $progressText = "Translating {0} of {1}..." -f $script:ScanProcessed, $script:ScanTotal
        if ($script:ScanNotice) { $progressText += "  |  $($script:ScanNotice)" }
        Set-Status $progressText
    }

    if ($script:ScanFinished) { Complete-Scan }
}

$timerDrain.Add_Tick({
    try {
        Receive-WorkerMessages
    } catch {
        # Never leave the window stuck "busy" because a UI refresh threw.
        $script:Warnings.Add("UI update failed: $($_.Exception.Message)")
        if ($env:TRANSLATENAMES_SMOKE_REPORT) {
            [System.IO.File]::AppendAllText($env:TRANSLATENAMES_SMOKE_REPORT,
                ("TICK ERROR: " + $_.Exception.Message + [Environment]::NewLine + "STACK: " + $_.ScriptStackTrace + [Environment]::NewLine))
        }
        $timerDrain.Stop()
        Clear-ScanWorker -Abandon
        $script:Context = $null
        Set-BusyState -Busy $false
        Set-Status ("Scan failed: {0}" -f $_.Exception.Message)
    }
})

function Clear-Queue {
    # Empty the queue and the list. Nothing on disk is touched.
    if ($script:Context -or $script:Job) { return }
    $script:ScanRoots = @()
    $script:PreviewItems.Clear()
    Clear-ResultsView
    $script:FinalPlan = @()
    $script:PlanIndex = $null
    $script:ScanTotal = 0
    $script:ScanProcessed = 0
    $script:ScanFinished = $false
    $script:SortColumn = -1
    $txtPath.Text = ''
    $progress.Value = 0
    # Update-Counts owns the empty-state message ("No items in the queue.").
    Update-Counts
    Update-ActionState
}

function Start-Scan {
    # -ListOnly enumerates what is there and fills the list without asking the
    # provider anything, so a drop shows its contents before any request is
    # spent.
    param([switch]$ListOnly)

    # One job at a time. A second scan would replace the context the running
    # worker still publishes to and leave it unreachable.
    if ($script:Context -or $script:Job) { return }
    $rootPath = $txtPath.Text.Trim().Trim('"')
    # A queued multi-selection wins over the folder box; otherwise the box is the
    # whole plan. Anything that has since disappeared is dropped silently.
    $roots = @()
    if ($script:ScanRoots.Count -gt 0) { $roots = @($script:ScanRoots) }
    elseif (-not [string]::IsNullOrWhiteSpace($rootPath)) { $roots = @($rootPath) }
    $roots = @($roots | Where-Object { -not [string]::IsNullOrWhiteSpace($_) -and (Test-Path -LiteralPath $_) })
    if ($roots.Count -eq 0) {
        if (-not $ListOnly) {
            [void](Show-Message -Text 'Pick a folder that exists before running a preview.' -Title 'No folder' -Icon 'Warning')
        }
        return
    }
    $folderRoots = @($roots | Where-Object { Test-Path -LiteralPath $_ -PathType Container })

    $protected = New-Object System.Collections.Generic.List[string]
    foreach ($folderRoot in $folderRoots) {
        $reason = Get-ProtectedRootReason -Path $folderRoot
        if ($reason) { $protected.Add(('{0} is {1}' -f $folderRoot, $reason)) }
    }
    if ($protected.Count -gt 0 -and -not $ListOnly) {
        $prompt = (($protected -join "`r`n") + "`r`n`r`nRenaming files there can break Windows or installed applications. Continue only if you really mean it.")
        if ((Show-Message -Text $prompt -Title 'System folder' -Buttons 'YesNo' -Icon 'Warning') -ne [System.Windows.Forms.DialogResult]::Yes) {
            $txtPath.Focus()
            return
        }
    }
    if (-not $chkFiles.Checked -and -not $chkFolders.Checked) {
        [void](Show-Message -Text 'Enable "Include files", "Include folders", or both in Options.' -Title 'Nothing to scan' -Icon 'Warning')
        return
    }
    if ($txtExclude.Text) {
        try { [void][regex]::new($txtExclude.Text) }
        catch {
            [void](Show-Message -Text "That exclude pattern is not a valid regex:`r`n$($_.Exception.Message)" -Title 'Invalid regex' -Icon 'Warning')
            return
        }
    }

    $sourceCode = [string]$script:LangMap[[string]$cmbSource.SelectedItem]
    $targetCode = [string]$script:LangMap[[string]$cmbTarget.SelectedItem]
    if ($targetCode -eq 'auto') {
        [void](Show-Message -Text 'Pick a real target language. Auto-detect only makes sense as a source.' -Title 'Invalid target' -Icon 'Warning')
        return
    }
    $offlineMode = [bool]$chkOffline.Checked
    $batchMode   = [bool]$chkBatch.Checked
    if (-not $ListOnly -and -not $offlineMode -and ([string]$cmbProvider.SelectedItem) -eq 'DeepL' -and [string]::IsNullOrWhiteSpace($txtApiKey.Text)) {
        [void](Show-Message -Text 'DeepL needs an auth key. Open Options and paste one, or switch the provider back to Google.' -Title 'No API key' -Icon 'Warning')
        return
    }

    $templateIssues = @(Get-NameTemplateIssues -Template $txtTemplate.Text)
    if ($templateIssues.Count -gt 0 -and -not $ListOnly) {
        $prompt = "The name template has a problem:`r`n - " + ($templateIssues -join "`r`n - ") + "`r`n`r`nPreview will show the result. Continue?"
        if ((Show-Message -Text $prompt -Title 'Name template' -Buttons 'YesNo' -Icon 'Warning') -ne [System.Windows.Forms.DialogResult]::Yes) {
            $txtTemplate.Focus()
            return
        }
    }
    if ([string]::IsNullOrWhiteSpace($txtExcludeFolders.Text) -and -not $ListOnly) {
        # The defaults exist for a reason: removing them can make the app walk
        # into node_modules or a version-control store. Make that deliberate.
        $prompt = "Skip folders is empty, so node_modules, .git, `$RECYCLE.BIN and similar folders will be included.`r`n`r`nContinue?"
        if ((Show-Message -Text $prompt -Title 'Skip folders is empty' -Buttons 'YesNo' -Icon 'Warning') -ne [System.Windows.Forms.DialogResult]::Yes) {
            $txtExcludeFolders.Focus()
            return
        }
    }

    if (-not $ListOnly) {
        Save-CurrentSettings
        $script:Glossary = Import-Glossary
        # The cache is only needed from here on, not to draw the window.
        Initialize-TranslationCache
    }

    $anchor = if ($folderRoots.Count -gt 0) { [string]$folderRoots[0] } else { Split-Path -Parent ([string]$roots[0]) }
    if (-not $anchor) { $anchor = [string]$roots[0] }
    $script:ScanRoot = ([System.IO.Path]::GetFullPath($anchor)).TrimEnd('\', '/')
    # Location is only meaningfully "relative to the root" when there is exactly
    # one folder; with a mixed queue every row shows its own parent path.
    $script:ScanMultiRoot = ($roots.Count -gt 1 -or $folderRoots.Count -eq 0)
    $script:ScanRoots     = $roots
    $script:PreviewItems.Clear()
    Clear-ResultsView
    $script:Warnings.Clear()
    $script:ScanTotal = 0
    $script:ScanProcessed = 0
    $script:ScanFinished = $false
    $script:ScanNotice = ''
    $script:SortColumn = -1
    $script:FinalPlan = @()
    $script:PlanIndex = $null
    $tooltip.SetToolTip($lblStatus, '')
    $progress.Value = 0

    $skipExtensions = @(
        $txtSkipExt.Text -split '[,;\s]+' |
            Where-Object { $_ } |
            ForEach-Object { $_.Trim().TrimStart('.').ToLowerInvariant() }
    )
    $excludeFolders = @(
        $txtExcludeFolders.Text -split ';' |
            Where-Object { $_ } |
            ForEach-Object { $_.Trim() }
    )

    $script:Context = [hashtable]::Synchronized(@{
        Roots            = $roots
        ListOnly         = [bool]$ListOnly
        MultiRoot        = [bool]$script:ScanMultiRoot
        Recurse          = [bool]$chkRecurse.Checked
        IncludeFiles     = [bool]$chkFiles.Checked
        IncludeFolders   = [bool]$chkFolders.Checked
        IncludeHidden    = [bool]$chkHidden.Checked
        SkipIfTargetLang = [bool]$chkSkipTarget.Checked
        ExcludePattern   = [string]$txtExclude.Text
        ExcludeFolders   = $excludeFolders
        SkipExtensions   = $skipExtensions
        MaxDepth         = [int]$numDepth.Value
        Template         = [string]$txtTemplate.Text
        CaseMode         = [string]$cmbCase.SelectedItem
        MaxNameLength    = [int]$numMaxLen.Value
        DelayMs          = [int]$numDelay.Value
        Provider         = [string]$cmbProvider.SelectedItem
        ApiKey           = [string]$txtApiKey.Text
        From             = $sourceCode
        To               = $targetCode
        Cache            = $script:Cache
        HelperSource     = $script:HelperSource
        Queue            = (New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]')
        Cancel           = $false
        Done             = $false
        FatalError       = $null
        Total            = 0
        ProtectTags      = [bool]$chkProtect.Checked
        Glossary         = @($script:Glossary)
        NoNetwork        = [bool]$offlineMode
        BatchRequests    = [bool]$batchMode
        BatchDisabled    = $false
        ConsecutiveFailures = 0
        Lock             = (New-Object object)
        Processed        = 0
        WorkersRemaining = 1
        NextRequestAt    = [DateTime]::MinValue
        ThrottleCount    = 0
        ThrottleUntil    = [DateTime]::MinValue
        ThrottleWindowStart = $null
        SuccessSinceThrottle = 0
        LastThrottleReason = ''
    })

    # One worker, one queue: batch requests already remove most of the
    # round-trip latency, so parallel workers only added throttle races.
    $script:Workers = @()
    $script:Context.WorkersRemaining = 1
    try {
        $sessionState = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        $workerRunspace = [runspacefactory]::CreateRunspace($sessionState)
        try { $workerRunspace.ApartmentState = 'MTA' } catch { }
        try { $workerRunspace.ThreadOptions = 'ReuseThread' } catch { }
        $workerRunspace.Open()

        $workerPowerShell = [powershell]::Create()
        $workerPowerShell.Runspace = $workerRunspace
        [void]$workerPowerShell.AddScript($script:ScanWorker.ToString()).AddArgument($script:Context).AddArgument(0).AddArgument(1)
        $workerHandle = $workerPowerShell.BeginInvoke()
        $script:Workers += [pscustomobject]@{
            PowerShell = $workerPowerShell
            Runspace   = $workerRunspace
            Handle     = $workerHandle
        }
    } catch {
        if ($script:Context) { $script:Context.Cancel = $true }
        Clear-ScanWorker
        $script:Context = $null
        [void](Show-Message -Text "Could not start the background worker:`r`n$($_.Exception.Message)" -Title 'Startup failed' -Icon 'Error')
        return
    }

    Set-BusyState -Busy $true -Activity 'Scan'
    if ($offlineMode -and -not $ListOnly) { Set-Status 'Scanning folder (offline - cached names only)...' }
    else { Set-Status 'Scanning folder...' }
    $timerDrain.Start()
}

#endregion

#region ---------------------------------------------------------- Apply and undo jobs

# Keep every queued row's absolute path correct after an ancestor folder moves.
function Update-PathsUnder {
    param([string]$OldPath, [string]$NewPath)
    if ([string]::IsNullOrEmpty($OldPath) -or [string]::IsNullOrEmpty($NewPath)) { return }
    $prefix = $OldPath.TrimEnd('\', '/') + '\'
    foreach ($row in $script:PreviewItems) {
        $current = [string]$row.Tag.FullPath
        if ($current.Length -le $prefix.Length) { continue }
        if (-not $current.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
        $suffix = $current.Substring($prefix.Length)
        $row.Tag.FullPath = Join-Path $NewPath $suffix
        $parent = [System.IO.Path]::GetDirectoryName($row.Tag.FullPath)
        $relative = if ($script:ScanMultiRoot) {
            Get-ShortFolderPath -Path $parent
        } else {
            $root = if ($row.Tag.Root) { [string]$row.Tag.Root } else { $script:ScanRoot }
            ConvertTo-RelativePath -Path $parent -Root $root
        }
        if ([string]::IsNullOrEmpty($relative)) { $relative = '.' }
        if ($row.SubItems.Count -gt 2) { $row.SubItems[2].Text = $relative }
    }
}

function Complete-Job {
    $job = $script:Job
    $timerJob.Stop()
    $script:Job = $null
    if (-not $job) { return }

    if ($job.Kind -eq 'Apply') {
        if ($chkCsv.Checked -and $job.Log.Count -gt 0) {
            try {
                Initialize-DataDir
                $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
                $logPath = Join-Path $script:DataDir "rename-log-$stamp.csv"
                $job.Log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8
                $job.LogPath = $logPath
            } catch {
                $script:Warnings.Add("Could not write the CSV log: $($_.Exception.Message)")
            }
        }
        $summary = "Renamed {0} item(s)" -f $job.Renamed
        if ($job.Skipped -gt 0) { $summary += ", {0} skipped" -f $job.Skipped }
        if ($job.Failed -gt 0)  { $summary += ", {0} failed" -f $job.Failed }
        if ($job.Cancel)        { $summary += " (cancelled)" }
        if ($job.LogPath)       { $summary += ". Log: $($job.LogPath)" }
        Set-Status $summary

        Refresh-UndoState
        # Re-attach the in-memory rows so Undo can repaint them without a rescan.
        if ($job.Journal.Count -gt 0) {
            $byId = @{}
            foreach ($entry in $job.Journal) { $byId[$entry.Id] = $entry }
            foreach ($entry in $script:UndoJournal) {
                if ($byId.ContainsKey($entry.Id)) { $entry.Row = $byId[$entry.Id].Row }
            }
        }
    } else {
        Compress-Journal
        Refresh-UndoState
        $summary = "Reverted {0} of {1} rename(s)" -f $job.Renamed, $job.Items.Count
        if ($job.Failed -gt 0) { $summary += ", {0} could not be reverted" -f $job.Failed }
        if ($script:UndoBatches.Count -gt 0) {
            $summary += ". {0} older batch(es) still undoable." -f $script:UndoBatches.Count
        }
        Set-Status $summary
    }

    Update-FinalPlan
    Set-Progress 1 1
    Set-BusyState -Busy $false
    $lvResults.Invalidate()
    Update-Counts
}

function Invoke-ApplyStep {
    param($Job)

    $entry = $Job.Items[$Job.Index]
    $row   = $entry.Row.ListRow
    $source = [string]$row.Tag.FullPath

    if (-not (Test-Path -LiteralPath $source)) {
        $Job.Failed++
        Set-RowState -Row $row -State 'Missing' -Detail 'Missing'
        $Job.Log.Add([pscustomobject]@{ Type = 'Item'; Directory = ''; OriginalName = [System.IO.Path]::GetFileName($source); NewName = ''; Status = 'Failed: missing' })
        return
    }

    if (-not $entry.Target) {
        $Job.Skipped++
        Set-RowState -Row $row -State 'Conflict' -Detail 'Skipped: name in use'
        return
    }

    $target = [string]$entry.Target
    $sourceDir = [System.IO.Path]::GetDirectoryName($source)
    if ([System.IO.Path]::GetDirectoryName($target) -ine $sourceDir) {
        $target = Join-Path $sourceDir ([System.IO.Path]::GetFileName($target))
    }

    if ([string]::Equals($target, $source, [StringComparison]::Ordinal)) {
        Set-RowState -Row $row -State 'Unchanged'
        $row.Tag.BaseState = 'Unchanged'
        return
    }

    $originalLeaf = [System.IO.Path]::GetFileName($source)
    $finalLeaf    = [System.IO.Path]::GetFileName($target)

    # Journal first, then move: see Invoke-PlannedRename.
    $result = Invoke-PlannedRename -SourcePath $source -TargetPath $target -IsContainer ([bool]$entry.IsContainer) -BatchId $Job.BatchId

    if (-not $result.Ok) {
        Set-RowState -Row $row -State 'Error' -Detail 'Error'
        $Job.Failed++
        $script:Warnings.Add("$originalLeaf -> $finalLeaf : $($result.Error)")
        $Job.Log.Add([pscustomobject]@{
            Type         = if ($entry.IsContainer) { 'Folder' } else { 'File' }
            Directory    = $sourceDir
            OriginalName = $originalLeaf
            NewName      = $finalLeaf
            Status       = "Failed: $($result.Error)"
        })
        return
    }

    $row.SubItems[4].Text = $finalLeaf
    if ($row.SubItems.Count -gt 6) { $row.SubItems[6].Text = $finalLeaf }
    $tag = $row.Tag
    $tag.NewName  = $finalLeaf
    $tag.FullPath = $target
    Set-RowState -Row $row -State 'Renamed'
    if ($entry.IsContainer) { Update-PathsUnder -OldPath $source -NewPath $target }

    $journalEntry = [pscustomobject]@{
        Id           = $result.Id
        BatchId      = $Job.BatchId
        Directory    = $sourceDir
        OriginalLeaf = $originalLeaf
        NewLeaf      = $finalLeaf
        IsContainer  = [bool]$entry.IsContainer
        Timestamp    = $result.Timestamp
        Row          = $row
    }
    $script:UndoJournal.Add($journalEntry)
    $Job.Journal.Add($journalEntry)
    $Job.Renamed++

    $Job.Log.Add([pscustomobject]@{
        Type         = if ($entry.IsContainer) { 'Folder' } else { 'File' }
        Directory    = $sourceDir
        OriginalName = $originalLeaf
        NewName      = $finalLeaf
        Status       = 'Renamed'
    })
}

function Invoke-UndoStep {
    param($Job)

    $entry = $Job.Items[$Job.Index]
    $currentPath  = Join-Path $entry.Directory $entry.NewLeaf
    $restoredPath = Join-Path $entry.Directory $entry.OriginalLeaf

    $result = Invoke-PlannedUndo -Entry $entry
    if (-not $result.Ok) {
        if ($result.Error -like 'Missing*') {
            if ($entry.Row) { Set-RowState -Row $entry.Row -State 'Missing' -Detail 'Undo: missing' }
        } else {
            if ($entry.Row) { Set-RowState -Row $entry.Row -State 'Error' -Detail 'Undo failed' }
            $script:Warnings.Add("Undo $($entry.NewLeaf) -> $($entry.OriginalLeaf) : $($result.Error)")
        }
        $Job.Failed++
        return
    }

    $Job.Renamed++
    if ($entry.Row) {
        $tag = $entry.Row.Tag
        $tag.FullPath = $restoredPath
        $entry.Row.SubItems[4].Text = $tag.Translated
        $tag.NewName = $tag.Translated
        if ($entry.Row.SubItems.Count -gt 6) { $entry.Row.SubItems[6].Text = '' }
        Set-RowState -Row $entry.Row -State $tag.BaseState
    }
    if ($entry.IsContainer) { Update-PathsUnder -OldPath $currentPath -NewPath $restoredPath }
}

$timerJob.Add_Tick({
    $job = $script:Job
    if (-not $job) { $timerJob.Stop(); return }

    $budget = 40
    while ($budget -gt 0 -and $job.Index -lt $job.Items.Count -and -not $job.Cancel) {
        if ($job.Kind -eq 'Apply') { Invoke-ApplyStep -Job $job } else { Invoke-UndoStep -Job $job }
        $job.Index++
        $budget--
    }

    Set-Progress $job.Index $job.Items.Count
    Set-Status ("{0} {1} of {2}..." -f $job.Verb, $job.Index, $job.Items.Count)

    if ($job.Cancel -or $job.Index -ge $job.Items.Count) { Complete-Job }
})

function Start-ApplyJob {
    if ($script:Context -or $script:Job) { return }
    Update-FinalPlan
    $plan = @($script:FinalPlan)
    if ($plan.Count -eq 0) {
        [void](Show-Message -Text 'Nothing in the queue needs renaming.' -Title 'Nothing to do' -Icon 'Information')
        return
    }

    $applyable = @($plan | Where-Object { -not $_.IsBlocked })
    $blocked   = @($plan | Where-Object { $_.IsBlocked })
    $suffixed  = @($plan | Where-Object { $_.Note -eq 'Collision resolved with suffix' })

    if ($applyable.Count -eq 0) {
        [void](Show-Message -Text "All $($plan.Count) item(s) collide with a name already on disk. Re-enable auto-suffix or edit the names." -Title 'Nothing to do' -Icon 'Warning')
        return
    }

    $prompt = "Rename $($applyable.Count) item(s)?"
    if ($suffixed.Count -gt 0) {
        $prompt += "`r`n`r`n$($suffixed.Count) name collision(s) will get a numeric suffix (see Final target)."
    }
    if ($blocked.Count -gt 0) {
        $prompt += "`r`n`r`n$($blocked.Count) item(s) will be SKIPPED because auto-suffix is off and the name is in use."
    }
    $prompt += "`r`n`r`nEvery rename is journalled before it happens and can be undone."

    if ((Show-Message -Text $prompt -Title 'Confirm renames' -Buttons 'YesNo' -Icon 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }

    $script:Warnings.Clear()
    $progress.Value = 0

    $script:Job = @{
        Kind    = 'Apply'
        Verb    = 'Renaming'
        Items   = $applyable
        Index   = 0
        Renamed = 0
        Failed  = 0
        Skipped = 0
        Cancel  = $false
        BatchId = [guid]::NewGuid().ToString('N')
        Log     = (New-Object System.Collections.Generic.List[object])
        Journal = (New-Object System.Collections.Generic.List[object])
        LogPath = $null
    }

    Set-BusyState -Busy $true -Activity 'Apply'
    $timerJob.Start()
}

function Start-UndoJob {
    if ($script:Context -or $script:Job) { return }
    if ($script:UndoJournal.Count -eq 0) { return }

    $prompt = "Undo the last $($script:UndoJournal.Count) rename(s)?"
    if ((Show-Message -Text $prompt -Title 'Confirm undo' -Buttons 'YesNo' -Icon 'Question') -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }

    # Reverse order: newest rename first, so nested paths resolve correctly.
    $ordered = New-Object System.Collections.Generic.List[object]
    for ($i = $script:UndoJournal.Count - 1; $i -ge 0; $i--) { $ordered.Add($script:UndoJournal[$i]) }

    $progress.Value = 0
    $script:Job = @{
        Kind    = 'Undo'
        Verb    = 'Reverting'
        Items   = $ordered
        Index   = 0
        Renamed = 0
        Failed  = 0
        Skipped = 0
        Cancel  = $false
        BatchId = ''
        Log     = (New-Object System.Collections.Generic.List[object])
        Journal = (New-Object System.Collections.Generic.List[object])
        LogPath = $null
    }

    Set-BusyState -Busy $true -Activity 'Undo'
    $timerJob.Start()
}

#endregion

#region ---------------------------------------------------------- Settings capture

function Get-CurrentSettings {
    $columnWidths = @()
    if ($lvResults) {
        $columnWidths = @($lvResults.Columns | ForEach-Object { [int]$_.Width })
        # Save the user's widths, not the temporary fill of the last column.
        if ($script:ColumnFitExtra -gt 0 -and $columnWidths.Count -gt 0) {
            $lastIndex = $columnWidths.Count - 1
            $sig = ($columnWidths -join ',')
            $lastUntouched = ([int]$columnWidths[$lastIndex] -eq [int]$script:ColumnFillLastWidth)
            if ($sig -eq $script:ColumnFillWidths -or $lastUntouched) {
                $columnWidths[$lastIndex] = [Math]::Max((Scale-Px 30), ([int]$columnWidths[$lastIndex] - [int]$script:ColumnFitExtra))
            }
        }
    }
    return @{
        SourceLanguage   = [string]$cmbSource.SelectedItem
        TargetLanguage   = [string]$cmbTarget.SelectedItem
        Provider         = [string]$cmbProvider.SelectedItem
        CaseMode         = [string]$cmbCase.SelectedItem
        Template         = [string]$txtTemplate.Text
        ExcludePattern   = [string]$txtExclude.Text
        SkipExtensions   = [string]$txtSkipExt.Text
        DelayMs          = [int]$numDelay.Value
        MaxNameLength    = [int]$numMaxLen.Value
        MaxDepth         = [int]$numDepth.Value
        IncludeFiles     = [bool]$chkFiles.Checked
        IncludeFolders   = [bool]$chkFolders.Checked
        Recurse          = [bool]$chkRecurse.Checked
        IncludeHidden    = [bool]$chkHidden.Checked
        SkipIfTargetLang = [bool]$chkSkipTarget.Checked
        HideUnchanged    = [bool]$chkHide.Checked
        BatchRequests    = [bool]$chkBatch.Checked
        Offline          = [bool]$chkOffline.Checked
        WriteCsvLog      = [bool]$chkCsv.Checked
        ProtectTags      = [bool]$chkProtect.Checked
        AutoSuffix       = [bool]$chkAutoSuffix.Checked
        ExcludeFolders   = [string]$txtExcludeFolders.Text
        LastFolder       = [string]$txtPath.Text
        RecentFolders    = @($script:RecentFolders)
        ColumnWidths     = $columnWidths
        WindowWidth      = [int]$form.ClientSize.Width
        WindowHeight     = [int]$form.ClientSize.Height
    }
}

function Save-CurrentSettings {
    # The API key is deliberately not persisted.
    Export-Settings -Settings (Get-CurrentSettings)
}

# --- settings import/export, recent folders, columns, diagnostics ----------

function ConvertTo-SettingsHashtable {
    param($Raw)
    $settings = @{}
    foreach ($key in $script:DefaultSettings.Keys) { $settings[$key] = $script:DefaultSettings[$key] }
    if ($Raw) {
        foreach ($property in $Raw.PSObject.Properties) {
            if ($settings.ContainsKey($property.Name) -and $null -ne $property.Value) {
                $settings[$property.Name] = $property.Value
            }
        }
    }
    return $settings
}

function Set-ComboValue {
    param($Combo, [string]$Value)
    if (-not $Combo -or [string]::IsNullOrEmpty($Value)) { return }
    for ($i = 0; $i -lt $Combo.Items.Count; $i++) {
        if ([string]$Combo.Items[$i] -ieq $Value) { $Combo.SelectedIndex = $i; return }
    }
}

function Apply-ColumnWidths {
    param($Widths)
    $values = @($Widths)
    if (-not $lvResults -or $values.Count -ne $lvResults.Columns.Count) { return }
    for ($i = 0; $i -lt $values.Count; $i++) {
        $width = [int]$values[$i]
        if ($width -ge (Scale-Px 30)) { $lvResults.Columns[$i].Width = $width }
    }
}

function Update-ColumnFill {
    # Let the last column take the unused width of the list. Without it the
    # header stops at the last column and leaves a blank strip beside the
    # scrollbar, which showed as a white block in dark mode.
    if ($script:ColumnFitting -or -not $lvResults -or $lvResults.Columns.Count -eq 0) { return }
    $script:ColumnFitting = $true
    try {
        $last = $lvResults.Columns[$lvResults.Columns.Count - 1]
        $sig = (@($lvResults.Columns | ForEach-Object { [int]$_.Width }) -join ',')
        if ($script:ColumnFitExtra -gt 0) {
            # Remove the old fill only while the last width is still ours: a
            # manual resize must become the new base, not stack on the fill.
            if ($sig -eq $script:ColumnFillWidths -or $last.Width -eq [int]$script:ColumnFillLastWidth) {
                $base = $last.Width - [int]$script:ColumnFitExtra
                if ($base -ge (Scale-Px 30)) { $last.Width = $base }
            }
        }
        $script:ColumnFitExtra = 0
        $sum = 0
        foreach ($column in $lvResults.Columns) { $sum += [int]$column.Width }
        $extra = $lvResults.ClientSize.Width - $sum
        if ($extra -gt 0) {
            $last.Width = $last.Width + $extra
            $script:ColumnFitExtra = $extra
        }
        $script:ColumnFillWidths = (@($lvResults.Columns | ForEach-Object { [int]$_.Width }) -join ',')
        $script:ColumnFillLastWidth = [int]$last.Width
    } finally {
        $script:ColumnFitting = $false
    }
}

function Update-RecentCombo {
    if (-not $txtPath -or -not ($txtPath -is [System.Windows.Forms.ComboBox])) { return }
    $script:PathComboUpdating = $true
    try {
        $current = [string]$txtPath.Text
        $txtPath.Items.Clear()
        foreach ($entry in @($script:RecentFolders)) {
            if ($entry) { [void]$txtPath.Items.Add([string]$entry) }
        }
        $txtPath.Text = $current
    } finally {
        $script:PathComboUpdating = $false
    }
}

function Add-RecentFolder {
    param([string]$Folder)
    if ([string]::IsNullOrWhiteSpace($Folder)) { return }
    try { $full = [System.IO.Path]::GetFullPath($Folder).TrimEnd('\', '/') } catch { return }
    if (-not (Test-Path -LiteralPath $full -PathType Container)) { return }
    $list = @($script:RecentFolders | Where-Object { $_ -and ($_ -ine $full) })
    $script:RecentFolders = @(@($full) + $list | Select-Object -First 8)
    Update-RecentCombo
}

function Apply-SettingsToControls {
    param($Settings)
    if (-not $Settings) { return }
    # Bulk updates must not fire the per-control handlers (they write status
    # messages, fix up the include guard and so on). The guard is released
    # after every value is in place.
    $script:OptionsUpdating = $true
    try {
        Set-ComboValue $cmbProvider ([string]$Settings.Provider)
        Set-ComboValue $cmbSource ([string]$Settings.SourceLanguage)
        Set-ComboValue $cmbTarget ([string]$Settings.TargetLanguage)
        Set-ComboValue $cmbCase ([string]$Settings.CaseMode)

        $txtTemplate.Text        = [string]$Settings.Template
        $txtExclude.Text         = [string]$Settings.ExcludePattern
        $txtSkipExt.Text         = [string]$Settings.SkipExtensions
        $txtExcludeFolders.Text  = [string]$Settings.ExcludeFolders

        $numDelay.Value  = [decimal][Math]::Max([int]$numDelay.Minimum,  [Math]::Min([int]$numDelay.Maximum,  [int]$Settings.DelayMs))
        $numMaxLen.Value = [decimal][Math]::Max([int]$numMaxLen.Minimum, [Math]::Min([int]$numMaxLen.Maximum, [int]$Settings.MaxNameLength))
        $numDepth.Value  = [decimal][Math]::Max([int]$numDepth.Minimum,  [Math]::Min([int]$numDepth.Maximum,  [int]$Settings.MaxDepth))

        $chkFiles.Checked      = [bool]$Settings.IncludeFiles
        $chkFolders.Checked    = [bool]$Settings.IncludeFolders
        if (-not $chkFiles.Checked -and -not $chkFolders.Checked) { $chkFiles.Checked = $true }
        $chkRecurse.Checked    = [bool]$Settings.Recurse
        $chkHidden.Checked     = [bool]$Settings.IncludeHidden
        $chkSkipTarget.Checked = [bool]$Settings.SkipIfTargetLang
        $chkHide.Checked       = [bool]$Settings.HideUnchanged
        $chkCsv.Checked        = [bool]$Settings.WriteCsvLog
        $chkProtect.Checked    = [bool]$Settings.ProtectTags
        $chkAutoSuffix.Checked = [bool]$Settings.AutoSuffix
        $chkBatch.Checked      = [bool]$Settings.BatchRequests
        $chkOffline.Checked    = [bool]$Settings.Offline
    } finally {
        $script:OptionsUpdating = $false
    }

    $isDeepL = ([string]$cmbProvider.SelectedItem) -eq 'DeepL'
    $txtApiKey.Enabled = $isDeepL
    $lblApiKey.ForeColor = if ($isDeepL) { $script:Theme.Foreground } else { $script:Theme.Subtle }

    $script:RecentFolders = @(@($Settings.RecentFolders) | Where-Object { $_ } | ForEach-Object { [string]$_ } | Select-Object -First 8)
    Update-RecentCombo
    Apply-ColumnWidths $Settings.ColumnWidths
}

function Export-SettingsFile {
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    try {
        $dialog.Filter   = 'Settings JSON (*.json)|*.json'
        $dialog.FileName = 'translate-names-settings.json'
        if ($dialog.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $json = (Get-CurrentSettings | ConvertTo-Json -Depth 5)
        [System.IO.File]::WriteAllText($dialog.FileName, $json, (New-Object System.Text.UTF8Encoding($false)))
        Set-Status ("Settings exported to {0}" -f $dialog.FileName)
    } catch {
        [void](Show-Message -Text "Could not export settings:`r`n$($_.Exception.Message)" -Title 'Export settings' -Icon 'Warning')
    } finally {
        $dialog.Dispose()
    }
}

function Import-SettingsFile {
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dialog.Filter = 'Settings JSON (*.json)|*.json|All files (*.*)|*.*'
        if ($dialog.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) { return $false }
        $raw = Get-Content -LiteralPath $dialog.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($null -eq $raw) { throw 'The file does not contain a settings object.' }
        $merged = ConvertTo-SettingsHashtable $raw
        $answer = Show-Message -Text ("Apply settings from:`r`n{0}`r`n`r`nThe current options will be replaced." -f $dialog.FileName) -Title 'Import settings' -Buttons 'YesNo' -Icon 'Question'
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
        Apply-SettingsToControls $merged
        Save-CurrentSettings
        Update-ResultsView
        Set-Status ("Settings imported from {0}" -f $dialog.FileName)
        return $true
    } catch {
        [void](Show-Message -Text "Could not import settings:`r`n$($_.Exception.Message)" -Title 'Import settings' -Icon 'Warning')
        return $false
    } finally {
        $dialog.Dispose()
    }
}

function Reset-AllSettings {
    $answer = Show-Message -Text "Reset every option to its default value?`r`n`r`nThe undo journal, cache and glossary are not touched." -Title 'Reset settings' -Buttons 'YesNo' -Icon 'Question'
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
    Apply-SettingsToControls $script:DefaultSettings
    Save-CurrentSettings
    Update-ResultsView
    Set-Status 'All options reset to defaults.'
    return $true
}

function Get-DiagnosticsText {
    $lines = New-Object System.Collections.Generic.List[string]
    $diagTitle = $script:AppName + ' diagnostics'
    $lines.Add($diagTitle)
    $lines.Add(('=' * $diagTitle.Length))
    $lines.Add('Version: ' + $script:AppVersion)
    $lines.Add('PowerShell: ' + $PSVersionTable.PSVersion.ToString() + ' (' + $PSVersionTable.PSEdition + ')')
    $lines.Add('OS: ' + [System.Environment]::OSVersion.VersionString)
    $lines.Add('Display scale: ' + $script:DpiScale + 'x')
    $lines.Add('Data folder: ' + $script:DataDir)
    $lines.Add('Settings: ' + $script:SettingsPath)
    $lines.Add('Cache: ' + $script:CachePath)
    $lines.Add('Glossary: ' + $script:GlossaryPath)
    $lines.Add('Journal: ' + $script:JournalPath)
    $lines.Add('')
    $lines.Add('Folder: ' + [string]$txtPath.Text)
    $lines.Add('Provider/target: ' + [string]$cmbProvider.SelectedItem + ' / ' + [string]$cmbSource.SelectedItem + ' -> ' + [string]$cmbTarget.SelectedItem)
    $lines.Add('Template: ' + [string]$txtTemplate.Text)
    $lines.Add('Skip folders: ' + [string]$txtExcludeFolders.Text)
    $lines.Add('Exclude regex: ' + [string]$txtExclude.Text)
    $lines.Add('Skip extensions: ' + [string]$txtSkipExt.Text)
    $lines.Add('Depth: ' + [string]$numDepth.Value + '   Delay: ' + [string]$numDelay.Value)
    $lines.Add('Batch requests: ' + [bool]$chkBatch.Checked + '   Offline: ' + [bool]$chkOffline.Checked)
    $lines.Add('Protect tags: ' + [bool]$chkProtect.Checked + '   Auto suffix: ' + [bool]$chkAutoSuffix.Checked)
    $lines.Add('')
    $lines.Add('Preview rows: ' + $script:PreviewItems.Count)
    $lines.Add('Glossary terms: ' + @($script:Glossary).Count)
    $lines.Add('Undo batches pending: ' + @($script:UndoBatches).Count)
    $lines.Add('Warnings: ' + $script:Warnings.Count)
    if ($script:Warnings.Count -gt 0) {
        foreach ($warning in @($script:Warnings | Select-Object -Last 15)) {
            $lines.Add('  - ' + [string]$warning)
        }
    }
    return ($lines -join "`r`n")
}

function Set-ClipboardText {
    # Windows refuses a clipboard write while another process holds it open
    # ("Requested Clipboard operation did not succeed"). Retrying a few times
    # with a short backoff is the standard fix.
    param([string]$Text, [int]$Attempts = 6)
    for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
        try {
            [System.Windows.Forms.Clipboard]::SetText($Text)
            return $true
        } catch {
            if ($attempt -lt $Attempts) { Start-Sleep -Milliseconds (40 * $attempt) }
        }
    }
    try {
        $data = New-Object System.Windows.Forms.DataObject
        $data.SetData([System.Windows.Forms.DataFormats]::UnicodeText, $Text)
        [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
        return $true
    } catch { }
    return $false
}

function Copy-Diagnostics {
    $text = Get-DiagnosticsText
    if (Set-ClipboardText -Text $text) {
        Set-Status 'Diagnostics copied to the clipboard.'
        return $true
    }
    # Last resort: never lose the information just because the clipboard is busy.
    $fallback = Join-Path ([System.IO.Path]::GetTempPath()) 'translate-names-diagnostics.txt'
    try {
        [System.IO.File]::WriteAllText($fallback, $text, (New-Object System.Text.UTF8Encoding($false)))
        Set-Status ("Clipboard busy; diagnostics saved to {0}" -f $fallback)
        [void](Show-Message -Text ("The clipboard is busy, so the diagnostics were saved to:`r`n{0}`r`n`r`nYou can open that file and copy from it." -f $fallback) -Title 'Diagnostics' -Icon 'Information')
    } catch {
        [void](Show-Message -Text "Could not copy diagnostics and could not write the fallback file." -Title 'Diagnostics' -Icon 'Warning')
    }
    return $false
}

function Get-ProtectedRootReason {
    param([string]$Path)
    try { $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\', '/') } catch { return '' }
    if ($full -match '^[A-Za-z]:$') { return 'a drive root' }
    $roots = @($env:SystemRoot, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData, $env:windir)
    foreach ($root in $roots) {
        if ([string]::IsNullOrWhiteSpace($root)) { continue }
        $clean = $root.TrimEnd('\', '/')
        if ($full -ieq $clean -or $full.StartsWith($clean + '\', [StringComparison]::OrdinalIgnoreCase)) {
            return ('inside ' + $clean)
        }
    }
    return ''
}


#endregion

#region ---------------------------------------------------------- Row actions

# --- In-place editing of the "New name" column ------------------------------
# LabelEdit is unavailable in virtual mode (there are no items to edit), so the
# editor is a TextBox floated over the cell. Enter and Tab commit and step down
# the list, Shift+Tab steps up, Esc abandons the edit. Reviewing fifty rows is
# one pass instead of fifty dialogs.

$script:CellEditRow = $null

# A single edit usually changes nothing else: the new name is free, the row was
# already in the plan and stays in it. That case is a dictionary lookup plus one
# disk check instead of re-planning the whole queue, which costs seconds at
# 20 000 rows and is what every Enter in the inline editor used to pay.
function Update-SingleRowPlan {
    param([System.Windows.Forms.ListViewItem]$Row, [string]$Name)

    if (-not $script:PlanIndex -or $script:PlanIndex.Count -eq 0) { return $false }
    if ($Row.Tag.BaseState -eq 'Unchanged' -or $Row.Tag.State -eq 'Renamed') { return $false }

    $entry = $null
    foreach ($candidate in $script:FinalPlan) {
        if ([object]::ReferenceEquals($candidate.Row.ListRow, $Row)) { $entry = $candidate; break }
    }
    if (-not $entry) { return $false }

    $parent = [System.IO.Path]::GetDirectoryName([string]$Row.Tag.FullPath)
    if ([string]::IsNullOrEmpty($parent)) { return $false }
    $target = $parent + '\' + $Name

    # Taken by another row, or still on disk (which also covers chains, where a
    # queued row has not vacated its old name yet): let the planner decide.
    $owner = $null
    if ($script:PlanIndex.TryGetValue($target, [ref]$owner) -and -not [object]::ReferenceEquals($owner, $entry)) { return $false }
    if (Test-PathExists $target) { return $false }

    $oldTarget = [string]$entry.Target
    $entry.Target    = $target
    $entry.FinalLeaf = $Name
    if ($oldTarget -and $script:PlanIndex.ContainsKey($oldTarget)) { [void]$script:PlanIndex.Remove($oldTarget) }
    $script:PlanIndex[$target] = $entry

    if ($Row.SubItems.Count -gt 6) { $Row.SubItems[6].Text = $Name }
    return $true
}

function Apply-RowNewName {
    param([System.Windows.Forms.ListViewItem]$Row, [string]$Name)
    $tag = $Row.Tag
    $tag.NewName = $Name
    $Row.SubItems[4].Text = $Name
    $tag.BaseState = if ($Name -ceq $tag.OriginalName) { 'Unchanged' } else { 'Edited' }
    Set-RowState -Row $Row -State $tag.BaseState

    if (-not (Update-SingleRowPlan -Row $Row -Name $Name)) { Update-FinalPlan }
    Update-Counts
    Update-ActionState
    $lvResults.Invalidate()
}

# Client-area bounds of the cell the editor has to cover. Falls back to the item
# rectangle plus the widths of the columns before it where the native call is
# unavailable.
function Get-CellEditBounds {
    param([System.Windows.Forms.ListViewItem]$Row)
    $index = -1
    try { $index = $script:ViewRows.IndexOf($Row) } catch { }
    if ($index -lt 0) { return [System.Drawing.Rectangle]::Empty }

    $bounds = [System.Drawing.Rectangle]::Empty
    if ($script:InteropReady) {
        try { $bounds = [TranslateNames.Native]::GetCellBounds($lvResults, $index, 4) } catch { }
    }
    if ($bounds.Width -le 0 -or $bounds.Height -le 0) {
        $item = $lvResults.GetItemRect($index)
        if ($item.Width -le 0) { return [System.Drawing.Rectangle]::Empty }
        $left = $item.Left
        for ($column = 0; $column -lt 4 -and $column -lt $lvResults.Columns.Count; $column++) {
            $left += $lvResults.Columns[$column].Width
        }
        $width = if ($lvResults.Columns.Count -gt 4) { $lvResults.Columns[4].Width } else { (Scale-Px 210) }
        $bounds = New-Object System.Drawing.Rectangle($left, $item.Top, $width, $item.Height)
    }
    return $bounds
}

# Which visible row is under a client point. HitTest cannot be trusted in
# virtual mode, and row heights are uniform, so walk down from the top row.
function Get-RowAtPoint {
    param([System.Drawing.Point]$Point)
    if ($script:ViewRows.Count -eq 0) { return $null }
    $index = 0
    try { if ($lvResults.TopItem) { $index = [int]$lvResults.TopItem.Index } } catch { }
    $index = [Math]::Max(0, [Math]::Min($index, $script:ViewRows.Count - 1))

    $guard = 0
    while ($index -lt $script:ViewRows.Count -and $guard -lt 400) {
        $guard++
        $rect = $lvResults.GetItemRect($index)
        if ($rect.Height -le 0) { $index++; continue }
        if ($Point.Y -lt $rect.Top) { return $null }
        if ($Point.Y -lt $rect.Bottom) {
            return [pscustomobject]@{ Row = $script:ViewRows[$index]; Index = $index; Bounds = $rect }
        }
        $index++
    }
    return $null
}

function Start-CellEdit {
    param([System.Windows.Forms.ListViewItem]$Row)

    if (-not $Row) { return }
    if ($script:Job) {
        Set-Status 'A rename job is running; editing is paused until it finishes.'
        return
    }
    if ($script:Context) {
        Set-Status 'Wait for the preview to finish before editing names.'
        return
    }
    if ($Row.Tag.State -eq 'Renamed') {
        Set-Status 'That item has already been renamed. Undo first to change it.'
        return
    }
    if ($txtCellEdit.Visible) { Complete-CellEdit }

    $index = $script:ViewRows.IndexOf($Row)
    if ($index -lt 0) { return }
    try {
        $lvResults.EnsureVisible($index)
        $lvResults.SelectedIndices.Clear()
        [void]$lvResults.SelectedIndices.Add($index)
        [System.Windows.Forms.Application]::DoEvents()
    } catch { }

    $bounds = Get-CellEditBounds -Row $Row
    if ($bounds.Width -le 4 -or $bounds.Height -le 0) { return }
    $corner = $lvResults.PointToScreen((New-Object System.Drawing.Point($bounds.X, $bounds.Y)))
    $origin = $form.PointToClient($corner)

    $value = [string]$Row.Tag.NewName
    $txtCellEdit.Bounds = New-Object System.Drawing.Rectangle($origin.X, $origin.Y, $bounds.Width, $bounds.Height)
    $txtCellEdit.Text   = $value
    $script:CellEditRow = $Row
    $txtCellEdit.Visible = $true
    $txtCellEdit.BringToFront()
    [void]$txtCellEdit.Focus()

    # Preselect the name but not the extension: that is the part people change.
    $extension = [System.IO.Path]::GetExtension($value)
    $selectLength = if ($extension -and $extension.Length -lt $value.Length) { $value.Length - $extension.Length } else { $value.Length }
    $txtCellEdit.Select(0, [Math]::Max(0, $selectLength))
}

function Complete-CellEdit {
    param([switch]$Cancel, [int]$Advance = 0)

    $row = $script:CellEditRow
    $script:CellEditRow = $null
    $text = [string]$txtCellEdit.Text
    try { $txtCellEdit.Visible = $false } catch { }
    if (-not $row) { return }

    if (-not $Cancel) {
        $trimmed = $text.Trim()
        if (-not [string]::IsNullOrWhiteSpace($trimmed)) {
            $safe = Get-SafeFileName -Name $trimmed -MaxLength 240
            if ([string]::IsNullOrWhiteSpace($safe)) {
                Set-Status 'That name is empty once invalid characters are removed.'
            } elseif ($safe -cne [string]$row.Tag.NewName) {
                Apply-RowNewName -Row $row -Name $safe
                if ($safe -cne $trimmed) { Set-Status ("Name adjusted to what Windows accepts: " + $safe) }
            }
        }
    }

    if ($Advance -ne 0) {
        $index = $script:ViewRows.IndexOf($row)
        $next = $index + $Advance
        if ($index -ge 0 -and $next -ge 0 -and $next -lt $script:ViewRows.Count) {
            Start-CellEdit -Row $script:ViewRows[$next]
            return
        }
    }
    try { [void]$lvResults.Focus() } catch { }
}

function Edit-SelectedRow {
    if ($script:Job) {
        Set-Status 'A rename job is running; editing is paused until it finishes.'
        return
    }
    $selected = @(Get-SelectedRows)
    if ($selected.Count -ne 1) { return }
    Start-CellEdit -Row $selected[0]
}

function Reset-SelectedRows {
    if ($script:Job) {
        Set-Status 'A rename job is running; editing is paused until it finishes.'
        return
    }
    $selected = @(Get-SelectedRows)
    if ($selected.Count -eq 0) { return }
    foreach ($row in $selected) {
        $tag = $row.Tag
        if ($tag.State -eq 'Renamed') { continue }
        $tag.NewName   = $tag.Translated
        $tag.BaseState = $tag.InitialState
        $row.SubItems[4].Text = $tag.Translated
        Set-RowState -Row $row -State $tag.BaseState
    }
    Update-FinalPlan
    Update-Counts
    Update-ActionState
    $lvResults.Invalidate()
}

function Remove-SelectedRows {
    if ($script:Job) {
        Set-Status 'A rename job is running; editing is paused until it finishes.'
        return
    }
    $selected = @(Get-SelectedRows)
    if ($selected.Count -eq 0) { return }
    foreach ($row in $selected) { [void]$script:PreviewItems.Remove($row) }
    Update-ResultsView
    Update-FinalPlan
    Update-Counts
    Update-ActionState
}

function Copy-SelectedRows {
    $selected = @(Get-SelectedRows)
    if ($selected.Count -eq 0) { return }
    $lines = foreach ($row in $selected) {
        ($row.SubItems | ForEach-Object { $_.Text }) -join "`t"
    }
    if (-not (Set-ClipboardText -Text ($lines -join [Environment]::NewLine))) {
        Set-Status 'Clipboard busy; could not copy the selected rows.'
    }
}

function Export-PreviewCsv {
    if ($script:PreviewItems.Count -eq 0) { return }
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    try {
        $dialog.Filter   = 'CSV file (*.csv)|*.csv'
        $dialog.FileName = 'translate-names-preview.csv'
        if ($dialog.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $rows = foreach ($row in $script:PreviewItems) {
            [pscustomobject]@{
                Type         = $row.SubItems[0].Text
                Language     = $row.SubItems[1].Text
                Location     = $row.SubItems[2].Text
                OriginalName = $row.SubItems[3].Text
                NewName      = $row.SubItems[4].Text
                Status       = $row.SubItems[5].Text
                FinalTarget  = if ($row.SubItems.Count -gt 6) { $row.SubItems[6].Text } else { '' }
                FullPath     = $row.Tag.FullPath
            }
        }
        $rows | Export-Csv -LiteralPath $dialog.FileName -NoTypeInformation -Encoding UTF8
        Set-Status "Preview exported to $($dialog.FileName)"
    } catch {
        [void](Show-Message -Text "Export failed:`r`n$($_.Exception.Message)" -Title 'Export failed' -Icon 'Warning')
    } finally {
        $dialog.Dispose()
    }
}

function Show-SelectedInExplorer {
    $selected = @(Get-SelectedRows)
    if ($selected.Count -ne 1) { return }
    $path = $selected[0].Tag.FullPath
    if (-not (Test-Path -LiteralPath $path)) { return }
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $path) } catch { }
}

# Turn a multi-selection into the list of things to scan: folders stay folders,
# files stay files, a folder inside another selected folder is dropped (it would
# otherwise be scanned twice), and duplicates disappear.
function Get-DroppedRoots {
    param([string[]]$Paths)
    $files = New-Object System.Collections.Generic.List[string]
    $folders = New-Object System.Collections.Generic.List[string]

    foreach ($path in @($Paths)) {
        if ([string]::IsNullOrWhiteSpace($path)) { continue }
        $full = $null
        try { $full = [System.IO.Path]::GetFullPath($path).TrimEnd('\', '/') } catch { continue }
        if ([string]::IsNullOrWhiteSpace($full)) { continue }
        if (Test-Path -LiteralPath $full -PathType Container) { $folders.Add($full) }
        elseif (Test-Path -LiteralPath $full -PathType Leaf) { $files.Add($full) }
    }

    $result = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

    foreach ($folder in $folders) {
        $covered = $false
        foreach ($other in $folders) {
            if ($other -eq $folder) { continue }
            if ($folder.StartsWith(($other + '\'), [StringComparison]::OrdinalIgnoreCase)) { $covered = $true; break }
        }
        if (-not $covered -and $seen.Add($folder)) { $result.Add($folder) }
    }
    foreach ($file in $files) {
        # A file inside a folder that is also selected would be scanned twice.
        $inside = $false
        foreach ($folder in $folders) {
            if ($file.StartsWith(($folder + '\'), [StringComparison]::OrdinalIgnoreCase)) { $inside = $true; break }
        }
        if (-not $inside -and $seen.Add($file)) { $result.Add($file) }
    }
    return $result.ToArray()
}

# Queue every path from a multi-select drop. The folder box keeps showing a real
# folder (so recents and re-running still work); the queued set is what the scan
# actually walks, and the status line says so.
function Set-ScanRoots {
    param([string[]]$Paths)

    if ($script:Context -or $script:Job) {
        Set-Status 'A job is running; finish or cancel it before choosing another folder.'
        return
    }
    $roots = @(Get-DroppedRoots -Paths $Paths)
    if ($roots.Count -eq 0) { return }

    if ($roots.Count -eq 1 -and (Test-Path -LiteralPath $roots[0] -PathType Container)) {
        Set-FolderPath $roots[0]
        return
    }

    $folderRoots = @($roots | Where-Object { Test-Path -LiteralPath $_ -PathType Container })
    $anchor = if ($folderRoots.Count -gt 0) { [string]$folderRoots[0] }
              elseif (Test-Path -LiteralPath $roots[0] -PathType Container) { [string]$roots[0] }
              else { Split-Path -Parent ([string]$roots[0]) }

    $script:ScanRoots     = $roots
    $script:ScanMultiRoot = $true
    if ($anchor) { $script:ScanRoot = ([System.IO.Path]::GetFullPath($anchor)).TrimEnd('\', '/') }

    $script:PathComboUpdating = $true
    try { $txtPath.Text = $script:ScanRoot } finally { $script:PathComboUpdating = $false }
    Add-RecentFolder $script:ScanRoot
    $script:PreviewItems.Clear()
    Clear-ResultsView
    $script:SortColumn = -1
    $progress.Value = 0
    Update-ActionState

    $folderCount = $folderRoots.Count
    $fileCount = $roots.Count - $folderCount
    $parts = @()
    if ($folderCount -gt 0) { $parts += ('{0} folder(s)' -f $folderCount) }
    if ($fileCount -gt 0)   { $parts += ('{0} file(s)' -f $fileCount) }
    Set-Status ('Queued {0}: {1}. Press F5 or click Preview translations.' -f $roots.Count, ($parts -join ', '))
}

function Set-FolderPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    # A drop or a typed path during a scan/apply would clear the queue the
    # running job is working from.
    if ($script:Context -or $script:Job) {
        Set-Status 'A job is running; finish or cancel it before choosing another folder.'
        return
    }
    $resolved = $Path
    if (Test-Path -LiteralPath $Path -PathType Leaf) { $resolved = Split-Path -Parent $Path }
    # Mixed separators (C:\Folder/Sub) or a relative path break the prefix match
    # that makes Location relative; store one canonical full path instead.
    try { $resolved = [System.IO.Path]::GetFullPath($resolved) } catch { }
    if (-not (Test-Path -LiteralPath $resolved -PathType Container)) { return }

    $script:ScanRoots      = @($resolved)
    $script:ScanMultiRoot  = $false
    $script:PathComboUpdating = $true
    try { $txtPath.Text = $resolved } finally { $script:PathComboUpdating = $false }
    Add-RecentFolder $resolved
    $script:PreviewItems.Clear()
    Clear-ResultsView
    $script:SortColumn = -1
    $progress.Value = 0
    Update-ActionState
    Set-Status 'Folder selected. Press F5 or click Preview translations.'
}

#endregion

#region ---------------------------------------------------------- Event wiring

$btnPreview.Add_Click({ Start-Scan })
$btnClear.Add_Click({ Clear-Queue })
$btnApply.Add_Click({ Start-ApplyJob })
$btnUndo.Add_Click({ Start-UndoJob })
$btnOptions.Add_Click({ Show-OptionsDialog })
$btnHelp.Add_Click({
    [void](Show-HelpDialog)
    $script:Glossary = Import-Glossary
})

$btnSwap.Add_Click({
    $swap = Get-SwappedLanguages -Source ([string]$cmbSource.SelectedItem) -Target ([string]$cmbTarget.SelectedItem) -FallbackSource ([string]$script:LastExplicitSource)
    if (-not $swap.Ok) {
        Set-Status ([string]$swap.Message)
        return
    }
    Set-ComboValue $cmbSource ([string]$swap.Source)
    Set-ComboValue $cmbTarget ([string]$swap.Target)
    if ([string]$swap.Source -ne 'Auto-Detect') { $script:LastExplicitSource = [string]$swap.Source }
    Set-Status ("Languages swapped: {0} -> {1}." -f $swap.Source, $swap.Target)
})

$cmbSource.Add_SelectedIndexChanged({
    $selected = [string]$cmbSource.SelectedItem
    if ($selected -and $selected -ne 'Auto-Detect') { $script:LastExplicitSource = $selected }
})

$btnCancel.Add_Click({
    if ($script:Context) { $script:Context.Cancel = $true }
    if ($script:Job)     { $script:Job.Cancel = $true }
    $btnCancel.Enabled = $false
    Set-Status 'Cancelling...'
})

$btnBrowse.Add_Click({
    $selected = Select-FolderDialog -Initial $txtPath.Text
    if ($selected) {
        # Selecting a folder lists its contents without spending requests;
        # translating still waits for Preview/F5.
        Set-FolderPath $selected
        Start-Scan -ListOnly
    }
})

$txtPath.Add_SelectedIndexChanged({
    if ($script:PathComboUpdating) { return }
    $selected = [string]$txtPath.SelectedItem
    if ($selected) {
        Set-FolderPath $selected
        Start-Scan -ListOnly
    }
})

$txtPath.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq 'Enter') {
        Set-FolderPath $txtPath.Text
        Start-Scan -ListOnly
        $e.Handled = $true
        $e.SuppressKeyPress = $true
    }
})

$cmbProvider.Add_SelectedIndexChanged({
    $isDeepL = ([string]$cmbProvider.SelectedItem) -eq 'DeepL'
    $txtApiKey.Enabled = $isDeepL
    $lblApiKey.ForeColor = if ($isDeepL) { $script:Theme.Foreground } else { $script:Theme.Subtle }
})

$chkOffline.Add_CheckedChanged({
    if ($script:OptionsUpdating) { return }
    if ($chkOffline.Checked) { Set-Status 'Offline mode: only cached translations will be used.' }
    else { Set-Status 'Online mode: new names will be translated.' }
})

# Files and folders cannot both be off: the second one to be cleared turns the
# other one back on, so a scan cannot silently match nothing.
foreach ($chkInclude in @($chkFiles, $chkFolders)) {
    $chkInclude.Add_CheckedChanged({
        if ($script:OptionsUpdating) { return }
        if (-not $chkFiles.Checked -and -not $chkFolders.Checked) {
            if ($this -eq $chkFiles) { $chkFolders.Checked = $true } else { $chkFiles.Checked = $true }
            Set-Status 'Kept one item type selected so something is included.'
        }
    })
}

foreach ($filterControl in @($chkHide, $chkFailedOnly, $chkConflictOnly)) {
    $filterControl.Add_CheckedChanged({ Update-ResultsView; Update-Counts })
}
$txtFilter.Add_TextChanged({ Update-ResultsView; Update-Counts })

$lvResults.Add_ColumnClick({
    param($sender, $e)
    if ($e.Column -eq $script:SortColumn) {
        $script:SortOrder = if ($script:SortOrder -eq [System.Windows.Forms.SortOrder]::Ascending) {
            [System.Windows.Forms.SortOrder]::Descending
        } else {
            [System.Windows.Forms.SortOrder]::Ascending
        }
    } else {
        $script:SortColumn = $e.Column
        $script:SortOrder  = [System.Windows.Forms.SortOrder]::Ascending
    }
    # Virtual mode has no ListViewItemSorter: sort the visible model instead.
    Update-ResultsView
})

$lvResults.Add_DoubleClick({
    param($sender, $e)
    $hit = Get-RowAtPoint -Point $e.Location
    if (-not $hit) { return }
    # Clicks past the "New name" column (Status, Final target) are not edits.
    $bounds = Get-CellEditBounds -Row $hit.Row
    if ($bounds.Width -gt 4 -and $e.X -gt $bounds.Right) { return }
    Start-CellEdit -Row $hit.Row
})

$lvResults.Add_KeyDown({
    param($sender, $e)
    switch ($e.KeyCode) {
        'F2'     { Edit-SelectedRow;   $e.Handled = $true }
        'Delete' { Remove-SelectedRows; $e.Handled = $true }
        'A'      {
            if ($e.Control) {
                $lvResults.BeginUpdate()
                try {
                    $lvResults.SelectedIndices.Clear()
                    for ($i = 0; $i -lt $lvResults.VirtualListSize; $i++) { [void]$lvResults.SelectedIndices.Add($i) }
                } finally { $lvResults.EndUpdate() }
                $e.Handled = $true
                $e.SuppressKeyPress = $true
            }
        }
        'C'      { if ($e.Control) { Copy-SelectedRows; $e.Handled = $true; $e.SuppressKeyPress = $true } }
    }
})

# Inline editor: Enter and Tab commit and walk down the list, Shift+Tab walks
# up, Esc abandons the edit, and clicking anywhere else commits.
$txtCellEdit.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq 'Enter' -or $e.KeyCode -eq 'Tab') {
        Complete-CellEdit -Advance $(if ($e.Shift) { -1 } else { 1 })
        $e.Handled = $true
        $e.SuppressKeyPress = $true
    } elseif ($e.KeyCode -eq 'Escape') {
        Complete-CellEdit -Cancel
        $e.Handled = $true
        $e.SuppressKeyPress = $true
    }
})

$txtCellEdit.Add_LostFocus({
    if ($script:CellEditRow) { Complete-CellEdit }
})

# Anything that moves the rows out from under the editor has to close it first.
$lvResults.Add_MouseWheel({ if ($script:CellEditRow) { Complete-CellEdit -Cancel } })
$lvResults.Add_Resize({ if ($script:CellEditRow) { Complete-CellEdit } })
$lvResults.Add_ColumnWidthChanged({ if ($script:CellEditRow) { Complete-CellEdit -Cancel } })

$menuEdit.Add_Click({ Edit-SelectedRow })
$menuRevert.Add_Click({ Reset-SelectedRows })
$menuOpen.Add_Click({ Show-SelectedInExplorer })
$menuRemove.Add_Click({ Remove-SelectedRows })
$menuCopy.Add_Click({ Copy-SelectedRows })
$menuExport.Add_Click({ Export-PreviewCsv })

$menu.Add_Opening({
    param($sender, $e)
    $selectedCount = @(Get-SelectedRows).Count
    $hasSelection = $selectedCount -gt 0
    $single       = $selectedCount -eq 1
    # Editing is paused while a rename batch runs: the job works from the plan
    # captured at Start-ApplyJob, so a change now would not be applied.
    $editable     = -not [bool]$script:Job
    $menuEdit.Enabled   = ($single -and $editable)
    $menuRevert.Enabled = ($hasSelection -and $editable)
    $menuOpen.Enabled   = $single
    $menuRemove.Enabled = ($hasSelection -and $editable)
    $menuCopy.Enabled   = $hasSelection
    $menuExport.Enabled = ($script:PreviewItems.Count -gt 0)
})

function Set-DropHighlight {
    param([bool]$Active)
    if (-not $script:InteropReady -or -not $dropZone) { return }
    $dropZone.BorderColor = if ($Active) { $script:AccentPrimary } else { $script:Theme.Border }
    $dropZone.BorderThickness = if ($Active) { 2 } else { 1 }
    $dropZone.Invalidate()
}

$form.Add_DragEnter({
    param($sender, $e)
    if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        Set-DropHighlight -Active $true
    } else {
        $e.Effect = [System.Windows.Forms.DragDropEffects]::None
    }
})

$form.Add_DragLeave({
    Set-DropHighlight -Active $false
})

$form.Add_DragDrop({
    param($sender, $e)
    Set-DropHighlight -Active $false
    $paths = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
    if (-not $paths -or $paths.Count -eq 0) { return }
    # One folder behaves as before; several folders and files are queued
    # together, so a multi-selection in Explorer is one preview.
    Set-ScanRoots -Paths ([string[]]$paths)
    # A drop lists the contents right away (no requests are sent) and leaves
    # the translation itself to Preview/F5.
    Start-Scan -ListOnly
})

$form.Add_KeyDown({
    param($sender, $e)
    # While a cell is being edited the keystrokes belong to the editor: only Esc
    # is handled here, so Ctrl+Z cannot start an undo mid-edit and F5 cannot
    # start a scan over the top of it.
    if ($script:CellEditRow) {
        if ($e.KeyCode -eq 'Escape') {
            Complete-CellEdit -Cancel
            $e.Handled = $true
        }
        return
    }
    if ($e.Control -and $e.KeyCode -eq 'Z') {
        if ($btnUndo.Enabled) { Start-UndoJob }
        $e.Handled = $true
    } elseif ($e.Control -and $e.KeyCode -eq 'F') {
        $txtFilter.Focus()
        $txtFilter.SelectAll()
        $e.Handled = $true
    } elseif ($e.Control -and $e.KeyCode -eq 'D') {
        Copy-Diagnostics
        $e.Handled = $true
    } elseif ($e.KeyCode -eq 'F5') {
        if ($btnPreview.Enabled) { Start-Scan }
        $e.Handled = $true
    } elseif ($e.KeyCode -eq 'F1') {
        [void](Show-HelpDialog)
        $script:Glossary = Import-Glossary
        $e.Handled = $true
    } elseif ($e.KeyCode -eq 'Escape') {
        if ($txtFilter.Focused -and $txtFilter.Text) {
            $txtFilter.Clear()
            $e.Handled = $true
        } elseif ($btnCancel.Enabled) {
            $btnCancel.PerformClick()
            $e.Handled = $true
        }
    }
})

Write-BootLog 'form-built'
$form.Add_Shown({
    Write-BootLog 'window-shown'
    # One-time fit: make sure the auto-sized chrome plus a usable results list
    # fits the window, then pin the minimum size so it cannot be shrunk back
    # into a clipped bottom row at high DPI.
    if (-not $script:LayoutFitted) {
        $script:LayoutFitted = $true
        Update-WindowFit
    }

    # -Help: show the guide once, then leave (useful for shortcuts).
    if ($Help -and -not $script:StartupHelpShown) {
        $script:StartupHelpShown = $true
        [void](Show-HelpDialog)
        $form.Close()
    }
})

$form.Add_FormClosing({
    param($sender, $e)
    if ($script:Context -or $script:Job) {
        $answer = Show-Message -Text 'A job is still running. Stop it and close?' -Title 'Job in progress' -Buttons 'YesNo' -Icon 'Question'
        if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
            $e.Cancel = $true
            return
        }
    }
    if ($script:Context) { $script:Context.Cancel = $true }
    if ($script:Job)     { $script:Job.Cancel = $true }
    $timerDrain.Stop()
    $timerJob.Stop()
    # Do not wait for an in-flight HTTP request here; the process exits next.
    Clear-ScanWorker -Abandon
    Save-CurrentSettings
    Save-TranslationCacheIfChanged
    Compress-Journal
})

$form.Add_FormClosed({
    foreach ($brush in $script:Brushes.Values) { try { $brush.Dispose() } catch { } }
    try { $timerDrain.Dispose() } catch { }
    try { $timerJob.Dispose() }   catch { }
    try { $tooltip.Dispose() }    catch { }
    if ($script:InstanceMutex) {
        try { [void]$script:InstanceMutex.ReleaseMutex() } catch { }
        try { $script:InstanceMutex.Dispose() } catch { }
        $script:InstanceMutex = $null
    }
})

[System.Windows.Forms.Application]::add_ThreadException({
    param($sender, $e)
    [void][System.Windows.Forms.MessageBox]::Show(
        "Something went wrong, but the app is still running.`r`n`r`n$($e.Exception.Message)",
        $script:AppName, 'OK', 'Warning')
})

#endregion

#region ---------------------------------------------------------- Startup

$txtApiKey.Enabled = (([string]$cmbProvider.SelectedItem) -eq 'DeepL')
$lblApiKey.ForeColor = if ($txtApiKey.Enabled) { $script:Theme.Foreground } else { $script:Theme.Subtle }

# Remember the last concrete source so Swap still works when the source box is
# on Auto-Detect: the old target becomes the source, this one the new target.
$script:LastExplicitSource = ''
$savedSource = [string]$script:Settings.SourceLanguage
if ($savedSource -and $savedSource -ne 'Auto-Detect' -and $script:LangMap.ContainsKey($savedSource)) {
    $script:LastExplicitSource = $savedSource
}

# Keep one snapshot per app version in the data folder, so a bad edit to the
# script can always be compared against (or restored from) the last good copy.
try {
    if (Test-Path -LiteralPath $script:ScriptPath) {
        $versionsDir = Join-Path $script:DataDir 'versions'
        $snapshot = Join-Path $versionsDir ("TranslateNamesApp-{0}.ps1" -f $script:AppVersion)
        if (-not (Test-Path -LiteralPath $snapshot)) {
            if (-not (Test-Path -LiteralPath $versionsDir)) { $null = New-Item -ItemType Directory -Path $versionsDir -Force }
            Copy-Item -LiteralPath $script:ScriptPath -Destination $snapshot -Force
        }
    }
} catch { }

# Single instance: two windows applying renames to the same tree would race.
# Automation runs are exempt: a real window holding the lock would otherwise
# activate itself and swallow the run before any report is written.
$smokeMode = [bool]($env:TRANSLATENAMES_SMOKE_APPLY -or $env:TRANSLATENAMES_SMOKE_HELP -or
                      $env:TRANSLATENAMES_SMOKE_SETTINGS -or $env:TRANSLATENAMES_SMOKE_VIRTUAL -or
                      $env:TRANSLATENAMES_SMOKE_EDIT -or $env:TRANSLATENAMES_SMOKE_GLOSSARY)
try {
    if ($smokeMode) {
        Write-BootLog 'mutex-skipped-smoke'
    } else {
        $script:InstanceMutex = New-Object System.Threading.Mutex($false, 'Local\TranslateNamesApp-2')
        $acquired = $false
        try { $acquired = $script:InstanceMutex.WaitOne(0) }
        catch [System.Threading.AbandonedMutexException] { $acquired = $true }
        if (-not $acquired) {
            $activated = $false
            if ($script:InteropReady) {
                $activated = [TranslateNames.Native]::ActivateWindow("$script:AppName $script:AppVersion")
            }
            if ($activated) {
                $script:InstanceMutex.Dispose()
                $script:InstanceMutex = $null
                Write-BootLog 'mutex-activated-return'
                return
            }
            # The mutex is held but there is no window to activate: a previous
            # run died without releasing it. Refusing to start forever would be
            # worse than the tiny chance of two windows, so continue unlocked.
            try { $script:InstanceMutex.Dispose() } catch { }
            $script:InstanceMutex = $null
            Write-BootLog 'mutex-stale-continue'
        } else {
            Write-BootLog 'mutex-acquired'
        }
    }
} catch {
    # A mutex failure must never stop the app from starting.
    $script:InstanceMutex = $null
}

Update-RecentCombo
Apply-ColumnWidths $script:Settings.ColumnWidths
try { Update-ColumnFill } catch { }

if ($InitialPath) {
    # Context menu or command line with a folder: load it, but leave the scan
    # to the user (F5 or Preview translations).
    Set-FolderPath $InitialPath
} elseif ($script:Settings.LastFolder -and (Test-Path -LiteralPath ([string]$script:Settings.LastFolder) -PathType Container)) {
    $txtPath.Text = [string]$script:Settings.LastFolder
}

Refresh-UndoState
if ($script:UndoJournal.Count -gt 0) {
    $btnUndo.Enabled = $true
    Set-Status (Get-UndoBatchSummary)
}

# Help-window automation for the test suite: open the real dialog off-screen,
# optionally save a PNG, then exit without touching any files.
if ($env:TRANSLATENAMES_SMOKE_HELP) {
    $form.ShowInTaskbar = $false
    $form.Opacity = 0.01
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $helpDialog = New-HelpDialog
    try {
        $helpDialog.ShowInTaskbar = $false
        $helpDialog.Opacity = 0.01
        $helpDialog.Show($form)
        [System.Windows.Forms.Application]::DoEvents()
        if ($env:TRANSLATENAMES_SMOKE_HELP_SIZE) {
            try {
                # 'min' asks for the smallest size the dialog allows, whatever the
                # display scaling is; WxH forces an exact client size instead.
                $sizeText = [string]$env:TRANSLATENAMES_SMOKE_HELP_SIZE
                if ($sizeText -eq 'min') {
                    $helpDialog.Size = $helpDialog.MinimumSize
                } else {
                    $sizeParts = $sizeText -split 'x'
                    $helpDialog.ClientSize = New-Object System.Drawing.Size([int]$sizeParts[0], [int]$sizeParts[1])
                }
                [System.Windows.Forms.Application]::DoEvents()
            } catch { }
        }
        if ($env:TRANSLATENAMES_SMOKE_HELP_REPORT) {
            $helpBody = $script:HelpBodyBox.Text
            $helpLines = @(
                ('title=' + $helpDialog.Text)
                ('sections=' + $script:HelpSections.Count)
                ('titles=' + (($script:HelpSections | ForEach-Object { $_.Title }) -join '|'))
                ('bodyLength=' + $helpBody.Length)
                ('firstLine=' + (($helpBody -split "`r?`n")[0]))
                ('bodyVisible=' + $script:HelpBodyBox.Visible + ' size=' + $script:HelpBodyBox.Width + 'x' + $script:HelpBodyBox.Height)
                ('fore=' + $script:HelpBodyBox.ForeColor.ToString() + ' back=' + $script:HelpBodyBox.BackColor.ToString())
                ('client=' + $helpDialog.ClientSize.Width + 'x' + $helpDialog.ClientSize.Height)
                ('buttonCount=' + @($script:HelpButtons).Count)
            )
            foreach ($helpButton in $script:HelpButtons) {
                $inside = ($helpButton.Left -ge 0 -and $helpButton.Top -ge 0 -and
                           ($helpButton.Right -le $helpButton.Parent.ClientSize.Width) -and
                           ($helpButton.Bottom -le $helpButton.Parent.ClientSize.Height))
                $helpLines += ('button=' + $helpButton.Text.Replace(' ', '_') + ' visible=' + $helpButton.Visible + ' inside=' + $inside)
            }
            [System.IO.File]::WriteAllLines($env:TRANSLATENAMES_SMOKE_HELP_REPORT, [string[]]$helpLines)
        }
        if ($env:TRANSLATENAMES_SMOKE_SHOT) {
            $bitmap = New-Object System.Drawing.Bitmap($helpDialog.Width, $helpDialog.Height)
            $helpDialog.DrawToBitmap($bitmap, (New-Object System.Drawing.Rectangle(0, 0, $helpDialog.Width, $helpDialog.Height)))
            # The parent render leaves a native EDIT control blank; paste the
            # body's own render at its screen position, like the inline editor.
            $bodyBox = $script:HelpBodyBox
            if ($bodyBox -and $bodyBox.Visible -and $bodyBox.Width -gt 0) {
                $bodyShot = New-Object System.Drawing.Bitmap($bodyBox.Width, $bodyBox.Height)
                try {
                    $bodyBox.DrawToBitmap($bodyShot, (New-Object System.Drawing.Rectangle(0, 0, $bodyBox.Width, $bodyBox.Height)))
                    $boxScreen = $bodyBox.Parent.RectangleToScreen($bodyBox.Bounds)
                    $offsetX = $boxScreen.X - $helpDialog.Bounds.X
                    $offsetY = $boxScreen.Y - $helpDialog.Bounds.Y
                    $canvas = [System.Drawing.Graphics]::FromImage($bitmap)
                    try { $canvas.DrawImageUnscaled($bodyShot, $offsetX, $offsetY) }
                    finally { $canvas.Dispose() }
                } finally { $bodyShot.Dispose() }
            }
            $bitmap.Save($env:TRANSLATENAMES_SMOKE_SHOT, [System.Drawing.Imaging.ImageFormat]::Png)
            $bitmap.Dispose()
        }
    } finally {
        try { $helpDialog.Close() } catch { }
        try { $helpDialog.Dispose() } catch { }
        $form.Close()
        try { $form.Dispose() } catch { }
    }
    return
}

# Glossary-editor automation: drives the real editor model and dialog controls
# (add, update, remove, save) on a seeded CSV, then exits.
if ($env:TRANSLATENAMES_SMOKE_GLOSSARY) {
    $glossaryReport = $env:TRANSLATENAMES_SMOKE_GLOSSARY
    $form.ShowInTaskbar = $false
    $form.Opacity = 0.01
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $glossaryChecks = New-Object System.Collections.Generic.List[string]
    try {
        $seed = Join-Path $script:DataDir 'seed-glossary.csv'
        [System.IO.File]::WriteAllText($seed, (@(
            '# test glossary'
            'source,target,case'
            '"Amaterasu, the sun","Shrine, Light",no'
            'NASA,NASA,yes'
            'OldWord,OldTarget,no'
        ) -join "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
        $seeded = @(Import-Glossary -Path $seed)
        $glossaryChecks.Add('seeded=' + $seeded.Count)
        $quoted = @($seeded | Where-Object { $_.Source -eq 'Amaterasu, the sun' })
        $glossaryChecks.Add('quoted=' + [bool]($quoted.Count -eq 1 -and $quoted[0].Target -eq 'Shrine, Light'))
        $caseTerm = @($seeded | Where-Object { $_.Source -eq 'NASA' })
        $glossaryChecks.Add('case=' + [bool]($caseTerm.Count -eq 1 -and $caseTerm[0].CaseSensitive))

        Initialize-GlossaryEditor -Terms $seeded
        $dialog = New-GlossaryDialog
        try {
            if ($env:TRANSLATENAMES_SMOKE_SHOT) {
                $dialog.ShowInTaskbar = $false
                $dialog.Opacity = 0.01
                $dialog.StartPosition = 'Manual'
                $dialog.Location = New-Object System.Drawing.Point(-2400, -2400)
                $dialog.Show($form)
                [System.Windows.Forms.Application]::DoEvents()
            }
            Update-GlossaryEditorView
            $glossaryChecks.Add('dialogRows=' + $script:GlossaryListView.Items.Count)
            $glossaryChecks.Add('title=' + $dialog.Text)
            $glossaryChecks.Add('dialogCols=' + $script:GlossaryListView.Columns.Count)
            # Selecting a row fills the field boxes.
            Update-GlossaryEditorView -SelectIndex 0
            Set-GlossaryEditorFields -Index 0
            $glossaryChecks.Add('selectFills=' + [bool]($script:GlossarySourceBox.Text -eq 'Amaterasu, the sun' -and $script:GlossaryTargetBox.Text -eq 'Shrine, Light'))
            if ($env:TRANSLATENAMES_SMOKE_SHOT) {
                [System.Windows.Forms.Application]::DoEvents()
                $glossShot = New-Object System.Drawing.Bitmap($dialog.Width, $dialog.Height)
                $dialog.DrawToBitmap($glossShot, (New-Object System.Drawing.Rectangle(0, 0, $dialog.Width, $dialog.Height)))
                $glossShot.Save($env:TRANSLATENAMES_SMOKE_SHOT, [System.Drawing.Imaging.ImageFormat]::Png)
                $glossShot.Dispose()
            }

            # Add through the real textboxes, then Update the same term.
            $script:GlossarySourceBox.Text = 'Konohana'
            $script:GlossaryTargetBox.Text = 'Flower Child'
            $script:GlossaryCaseBox.Checked = $false
            $addedIndex = Add-GlossaryEditorTerm -Source $script:GlossarySourceBox.Text -Target $script:GlossaryTargetBox.Text -CaseSensitive ([bool]$script:GlossaryCaseBox.Checked)
            $glossaryChecks.Add('added=' + [bool]($addedIndex -ge 0 -and $script:GlossaryListView.Items.Count -eq 4))
            $updatedIndex = Add-GlossaryEditorTerm -Source 'konohana' -Target 'Blossom Child' -CaseSensitive $false
            $glossaryChecks.Add('updated=' + [bool]($updatedIndex -eq $addedIndex -and $script:GlossaryEditTerms.Count -eq 4 -and $script:GlossaryEditTerms[$updatedIndex].Target -eq 'Blossom Child'))

            # Remove OldWord.
            $removeIndex = -1
            for ($i = 0; $i -lt $script:GlossaryEditTerms.Count; $i++) {
                if ($script:GlossaryEditTerms[$i].Source -eq 'OldWord') { $removeIndex = $i; break }
            }
            [void](Remove-GlossaryEditorTerm -Index $removeIndex)
            $glossaryChecks.Add('removed=' + [bool](@($script:GlossaryEditTerms | Where-Object { $_.Source -eq 'OldWord' }).Count -eq 0 -and $script:GlossaryEditTerms.Count -eq 3))
            [void](Save-GlossaryEdits -Path $script:GlossaryPath)
        } finally {
            $script:GlossaryListView  = $null
            $script:GlossarySourceBox = $null
            $script:GlossaryTargetBox = $null
            $script:GlossaryCaseBox   = $null
            $script:GlossaryStatus    = $null
            try { $dialog.Dispose() } catch { }
        }
        $reloaded = @(Import-Glossary -Path $script:GlossaryPath)
        $glossaryChecks.Add('saved=' + $reloaded.Count)
        $glossaryChecks.Add('savedTerm=' + [bool](@($reloaded | Where-Object { $_.Source -eq 'konohana' -and $_.Target -eq 'Blossom Child' }).Count -eq 1))
        $glossaryChecks.Add('savedQuoted=' + [bool](@($reloaded | Where-Object { $_.Source -eq 'Amaterasu, the sun' -and $_.Target -eq 'Shrine, Light' }).Count -eq 1))
        $glossaryChecks.Add('savedPreamble=' + [bool]((Get-Content -LiteralPath $script:GlossaryPath -TotalCount 1) -like '#*'))
        $glossaryChecks.Add('savedCase=' + [bool](@($reloaded | Where-Object { $_.Source -eq 'NASA' -and $_.CaseSensitive }).Count -eq 1))
        $glossaryChecks.Add('result=PASS')
    } catch {
        $glossaryChecks.Add('result=FAIL ' + $_.Exception.Message)
        $glossaryChecks.Add('stack=' + $_.ScriptStackTrace)
    }
    [System.IO.File]::WriteAllLines($glossaryReport, $glossaryChecks.ToArray())
    try { $form.Close() } catch { }
    try { $form.Dispose() } catch { }
    return
}

# Settings/filter/diagnostics automation used by the release checks.
if ($env:TRANSLATENAMES_SMOKE_SETTINGS) {
    $settingsReport = $env:TRANSLATENAMES_SMOKE_SETTINGS
    $form.ShowInTaskbar = $false
    $form.Opacity = 0.01
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $checks = New-Object System.Collections.Generic.List[string]
    try {
        $before = Get-CurrentSettings
        $checks.Add('settingsKeys=' + $before.Keys.Count)
        $checks.Add('legacyKeysRemoved=' + [bool](-not ($before.ContainsKey('ParallelRequests') -or $before.ContainsKey('Transliteration') -or $before.ContainsKey('UiMode'))))
        $checks.Add('defaultBatch=' + [bool]($before.BatchRequests -eq $true))
        $checks.Add('defaultOffline=' + [bool]($before.Offline -eq $false))
        $checks.Add('optionsControls=' + [bool]($optionsPanel -and $optionsPanel.Controls.Count -gt 20 -and $btnOptions -and $btnHelp))
        $checks.Add('headerButtons=' + $btnOptions.Text + '/' + $btnHelp.Text)
        $checks.Add('googleButton=' + $btnOpenGoogle.Text + '/' + [bool]($btnOpenGoogle.Parent -eq $optionsPanel))
        $plainLabels = New-Object System.Collections.Generic.List[string]
        $labelQueue = New-Object System.Collections.Stack
        $labelQueue.Push($form)
        $labelQueue.Push($optionsPanel)
        while ($labelQueue.Count -gt 0) {
            $labelNode = $labelQueue.Pop()
            foreach ($labelChild in $labelNode.Controls) {
                if (($labelChild -is [System.Windows.Forms.Label]) -and (-not ($labelChild -is [TranslateNames.QuietLabel]))) { $plainLabels.Add([string]$labelChild.Text) }
                if ($labelChild.Controls.Count -gt 0) { $labelQueue.Push($labelChild) }
            }
        }
        $checks.Add('plainLabels=' + $plainLabels.Count + '/' + (($plainLabels | Select-Object -First 2) -join ';'))
        $checks.Add('quietLabels=' + [bool](($lblTitle -is [TranslateNames.QuietLabel]) -and ($lblSubtitle -is [TranslateNames.QuietLabel]) -and ($lblDropTitle -is [TranslateNames.QuietLabel]) -and ($lblGoogleHint -is [TranslateNames.QuietLabel]) -and ($lblTemplateHint -is [TranslateNames.QuietLabel]) -and ($lblStatus -is [TranslateNames.QuietLabel]) -and ($lblHint -is [TranslateNames.QuietLabel]) -and ($lblFind -is [TranslateNames.QuietLabel])))

        $overrides = [pscustomobject]@{
            TargetLanguage = 'German'
            Template       = '{original} - {translated}'
            MaxDepth       = 3
            IncludeFiles   = $false
            DelayMs        = 750
            AutoSuffix     = $false
            Offline        = $true
            BatchRequests  = $false
            RecentFolders  = @('C:\', 'D:\')
        }
        Apply-SettingsToControls (ConvertTo-SettingsHashtable $overrides)
        $checks.Add('target=' + [string]$cmbTarget.SelectedItem)
        $checks.Add('template=' + [string]$txtTemplate.Text)
        $checks.Add('depth=' + [string]$numDepth.Value)
        $checks.Add('includeFiles=' + [string]$chkFiles.Checked)
        $checks.Add('delay=' + [string]$numDelay.Value)
        $checks.Add('autoSuffix=' + [string]$chkAutoSuffix.Checked)
        $checks.Add('googleUrl=' + (Get-GoogleTranslateUrl -SourceName ([string]$cmbSource.SelectedItem) -TargetName ([string]$cmbTarget.SelectedItem)))
        $checks.Add('offlineApplied=' + [string]$chkOffline.Checked)
        $checks.Add('batchApplied=' + [string]$chkBatch.Checked)
        $checks.Add('recent=' + (@($script:RecentFolders) -join ';'))
        $checks.Add('diagnosticsHasVersion=' + [bool]((Get-DiagnosticsText) -match ('Version: ' + [regex]::Escape($script:AppVersion))))
        $checks.Add('diagnosticsHasBatch=' + [bool]((Get-DiagnosticsText) -match 'Batch requests: False'))
        $checks.Add('diagnosticsHasOffline=' + [bool]((Get-DiagnosticsText) -match 'Offline: True'))
        $checks.Add('protectedDrive=' + (Get-ProtectedRootReason -Path 'C:\'))
        $checks.Add('protectedTemp=' + [bool](Get-ProtectedRootReason -Path $env:TEMP))
        $checks.Add('columnsPersisted=' + [bool](@($before.ColumnWidths).Count -eq $lvResults.Columns.Count))

        # Options dialog: opens, hosts the option panel and gives it back intact.
        $optionDialog = New-OptionsDialog
        try {
            $optionDialog.ShowInTaskbar = $false
            $optionDialog.Opacity = 0.01
            $optionDialog.StartPosition = 'Manual'
            $optionDialog.Location = New-Object System.Drawing.Point(-2400, -2400)
            $optionDialog.Show($form)
            [System.Windows.Forms.Application]::DoEvents()
            $checks.Add('optionsDialogOpens=' + [bool]($optionsPanel.Parent -ne $null -and $chkBatch.Visible -and $chkOffline.Visible -and $dropZone.Visible))
            $checks.Add('labelDoubleClickKeepsClipboard=' + [bool]([TranslateNames.Native]::ProbeLabelDoubleClick($lblTitle.Handle) -and [TranslateNames.Native]::ProbeLabelDoubleClick($lblGoogleHint.Handle) -and [TranslateNames.Native]::ProbeLabelDoubleClick($lblTemplateHint.Handle)))
            $checks.Add('optionsDialogControls=' + $optionsPanel.Controls.Count + '/' + @($optionsPanel.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] }).Count)
            $optHost = $optionsPanel.Parent
            $checks.Add('optionsContent=' + $optionsPanel.Height + '/' + $optHost.ClientSize.Height)
            $checks.Add('optionsFits=' + [bool](-not $optHost.VerticalScroll.Visible))
            $checks.Add('protectTextFits=' + [bool]($chkProtect.Right -le $optionsPanel.ClientSize.Width))
            $checks.Add('scanRowFits=' + [bool]($chkHidden.Parent.Right -le ($optionsPanel.ClientSize.Width + 1) -and $chkHidden.Right -le ($chkHidden.Parent.ClientSize.Width + 1)))
            $checks.Add('inlineRowFits=' + [bool]($chkAutoSuffix.Right -le ($optionsPanel.ClientSize.Width + 1)))
            $checks.Add('dialogTitle=' + $optionDialog.Text)
            if ($env:TRANSLATENAMES_SMOKE_SHOT) {
                $optShot = New-Object System.Drawing.Bitmap($optionDialog.Width, $optionDialog.Height)
                $optionDialog.DrawToBitmap($optShot, (New-Object System.Drawing.Rectangle(0, 0, $optionDialog.Width, $optionDialog.Height)))
                $optShot.Save($env:TRANSLATENAMES_SMOKE_SHOT, [System.Drawing.Imaging.ImageFormat]::Png)
                $optShot.Dispose()
            }
        } finally {
            Detach-OptionsPanel
            try { $optionDialog.Close() } catch { }
            try { $optionDialog.Dispose() } catch { }
        }
        $checks.Add('optionsPanelDetached=' + [bool]($null -eq $optionsPanel.Parent -and $optionsPanel.Controls.Count -gt 20 -and $chkBatch.Checked -eq $false))

        # Swap: an explicit source trades places with the target; Auto-Detect
        # uses the last explicit source as the new target; same language is
        # refused with a status message and the combos stay as they were.
        Set-ComboValue $cmbSource 'Spanish'
        Set-ComboValue $cmbTarget 'English'
        $btnSwap.PerformClick()
        $checks.Add('swap=' + [string]$cmbSource.SelectedItem + '>' + [string]$cmbTarget.SelectedItem)
        Set-ComboValue $cmbSource 'Spanish'
        Set-ComboValue $cmbTarget 'English'
        Set-ComboValue $cmbSource 'Auto-Detect'
        $btnSwap.PerformClick()
        $checks.Add('swapFallback=' + [string]$cmbSource.SelectedItem + '>' + [string]$cmbTarget.SelectedItem)
        Set-ComboValue $cmbSource 'English'
        Set-ComboValue $cmbTarget 'English'
        $btnSwap.PerformClick()
        $checks.Add('swapSameRefused=' + [bool]($lblStatus.Text -match 'already the same'))
        $checks.Add('swapSameKept=' + [string]$cmbSource.SelectedItem + '>' + [string]$cmbTarget.SelectedItem)
        Set-ComboValue $cmbSource 'English'
        Set-ComboValue $cmbTarget ([string]$script:DefaultSettings.TargetLanguage)

        # Offline toggle writes a clear status message (it was turned on by the
        # overrides above, so clear it first to get a real CheckedChanged event).
        $chkOffline.Checked = $false
        $chkOffline.Checked = $true
        $checks.Add('offlineStatus=' + [bool]($lblStatus.Text -match 'Offline mode'))
        $chkOffline.Checked = $false

        # Include guard: clearing both keeps one selected.
        $savedFiles = [bool]$chkFiles.Checked
        $savedFolders = [bool]$chkFolders.Checked
        $chkFiles.Checked = $false
        $chkFolders.Checked = $false
        $checks.Add('includeGuard=' + [string]$chkFiles.Checked + '/' + [string]$chkFolders.Checked)
        $chkFiles.Checked = $savedFiles
        $chkFolders.Checked = $savedFolders

        $failedRow = New-Object System.Windows.Forms.ListViewItem('File')
        foreach ($text in @('ja', '.', 'a.txt', 'b.txt', 'Failed', '')) { [void]$failedRow.SubItems.Add($text) }
        $failedRow.Tag = [pscustomobject]@{ BaseState = 'Preview'; State = 'Failed' }
        $okRow = New-Object System.Windows.Forms.ListViewItem('File')
        foreach ($text in @('ja', '.', 'c.txt', 'd.txt', 'Preview', '')) { [void]$okRow.SubItems.Add($text) }
        $okRow.Tag = [pscustomobject]@{ BaseState = 'Preview'; State = 'Preview' }
        $conflictRow = New-Object System.Windows.Forms.ListViewItem('File')
        foreach ($text in @('ja', '.', 'e.txt', 'e (1).txt', 'Conflict', '')) { [void]$conflictRow.SubItems.Add($text) }
        $conflictRow.Tag = [pscustomobject]@{ BaseState = 'Preview'; State = 'Conflict' }
        $unchangedRow = New-Object System.Windows.Forms.ListViewItem('File')
        foreach ($text in @('en', '.', 'f.txt', 'f.txt', 'Unchanged', '')) { [void]$unchangedRow.SubItems.Add($text) }
        $unchangedRow.Tag = [pscustomobject]@{ BaseState = 'Unchanged'; State = 'Unchanged' }

        $chkHide.Checked = $false
        $chkFailedOnly.Checked = $false
        $chkConflictOnly.Checked = $false
        $txtFilter.Text = ''
        $chkFailedOnly.Checked = $true
        $checks.Add('filterFailedOnly=' + [bool]((Test-RowVisible $failedRow) -and -not (Test-RowVisible $okRow) -and -not (Test-RowVisible $conflictRow)))
        $chkFailedOnly.Checked = $false
        $chkConflictOnly.Checked = $true
        $checks.Add('filterConflictOnly=' + [bool]((Test-RowVisible $conflictRow) -and -not (Test-RowVisible $okRow)))
        $chkConflictOnly.Checked = $false
        $chkHide.Checked = $true
        $checks.Add('filterHideUnchanged=' + [bool]((Test-RowVisible $okRow) -and -not (Test-RowVisible $unchangedRow)))
        $chkHide.Checked = $false
        $txtFilter.Text = 'a.txt'
        $checks.Add('filterFind=' + [bool]((Test-RowVisible $failedRow) -and -not (Test-RowVisible $okRow)))
        $txtFilter.Text = 'japanese'
        $checks.Add('filterFindMiss=' + [bool](-not (Test-RowVisible $okRow)))
        $txtFilter.Text = ''
        $checks.Add('filterAll=' + [bool]((Test-RowVisible $failedRow) -and (Test-RowVisible $okRow) -and (Test-RowVisible $unchangedRow)))

        $null = Reset-AllSettings
        $checks.Add('afterResetTarget=' + [string]$cmbTarget.SelectedItem)
        $checks.Add('afterResetTemplate=' + [string]$txtTemplate.Text)
        $checks.Add('afterResetOffline=' + [string]$chkOffline.Checked)
        $checks.Add('afterResetBatch=' + [string]$chkBatch.Checked)

        $json = Get-CurrentSettings | ConvertTo-Json -Depth 5
        $roundTrip = ConvertTo-SettingsHashtable ($json | ConvertFrom-Json)
        $checks.Add('roundTripTarget=' + [string]$roundTrip.TargetLanguage)
        $checks.Add('result=PASS')
    } catch {
        $checks.Add('result=FAIL ' + $_.Exception.Message)
        $checks.Add('stack=' + $_.ScriptStackTrace)
    }
    [System.IO.File]::WriteAllLines($settingsReport, $checks.ToArray())
    try { $form.Close() } catch { }
    try { $form.Dispose() } catch { }
    return
}

# Virtual-list benchmark/automation for release checks.
if ($env:TRANSLATENAMES_SMOKE_VIRTUAL) {
    $virtualReport = $env:TRANSLATENAMES_SMOKE_VIRTUAL
    $form.ShowInTaskbar = $false
    $form.Opacity = 0.01
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $virtualChecks = New-Object System.Collections.Generic.List[string]
    try {
        $rowCount = 20000
        if ($env:TRANSLATENAMES_SMOKE_VIRTUAL_ROWS) {
            try { $rowCount = [int]$env:TRANSLATENAMES_SMOKE_VIRTUAL_ROWS } catch { }
        }
        $buildTimer = [System.Diagnostics.Stopwatch]::StartNew()
        for ($i = 0; $i -lt $rowCount; $i++) {
            $name = ('File {0:D5}.txt' -f $i)
            $payload = [pscustomobject]@{
                FullPath    = ('C:\bench\' + $name)
                RelativeDir = '.'
                Original    = $name
                NewName     = ('Translated {0:D5}.txt' -f $i)
                Extension   = '.txt'
                IsContainer = $false
                Depth       = 1
                Detected    = 'ja'
                State       = 'Preview'
            }
            $script:PreviewItems.Add((New-PreviewRow $payload))
        }
        $buildTimer.Stop()
        $virtualChecks.Add('rows=' + $rowCount)
        $virtualChecks.Add('buildMs=' + $buildTimer.ElapsedMilliseconds)

        $refreshTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $script:RetrieveCount = 0
        Update-ResultsView
        [System.Windows.Forms.Application]::DoEvents()
        $lvResults.Refresh()
        $refreshTimer.Stop()
        $virtualChecks.Add('refreshMs=' + $refreshTimer.ElapsedMilliseconds)
        $virtualChecks.Add('virtualSize=' + $lvResults.VirtualListSize)
        $virtualChecks.Add('retrieved=' + $script:RetrieveCount)
        $virtualChecks.Add('lazy=' + [bool](($script:RetrieveCount -gt 0) -and ($script:RetrieveCount -lt $rowCount)))

        $lvResults.SelectedIndices.Add(0)
        $lvResults.SelectedIndices.Add(1)
        $lvResults.SelectedIndices.Add(2)
        $virtualChecks.Add('selected=' + @(Get-SelectedRows).Count)

        $txtFilter.Text = 'File 000'
        [System.Windows.Forms.Application]::DoEvents()
        $virtualChecks.Add('filtered=' + $lvResults.VirtualListSize)
        $txtFilter.Text = ''
        [System.Windows.Forms.Application]::DoEvents()
        $virtualChecks.Add('unfiltered=' + $lvResults.VirtualListSize)

        $sortTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $script:SortColumn = 3
        $script:SortOrder = [System.Windows.Forms.SortOrder]::Ascending
        Update-ResultsView
        [System.Windows.Forms.Application]::DoEvents()
        $sortTimer.Stop()
        $virtualChecks.Add('sortMs=' + $sortTimer.ElapsedMilliseconds)
        $virtualChecks.Add('sortedSize=' + $lvResults.VirtualListSize)

        # Where a single-row edit spends its time at this size, then the whole
        # edit itself: the number a user feels on every Enter in the editor.
        $planTimer = [System.Diagnostics.Stopwatch]::StartNew()
        Update-FinalPlan
        [System.Windows.Forms.Application]::DoEvents()
        $planTimer.Stop()
        $virtualChecks.Add('planMs=' + $planTimer.ElapsedMilliseconds)

        $countsTimer = [System.Diagnostics.Stopwatch]::StartNew()
        Update-Counts
        $countsTimer.Stop()
        $virtualChecks.Add('countsMs=' + $countsTimer.ElapsedMilliseconds)

        $editTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $editRow = $script:PreviewItems[0]
        Apply-RowNewName -Row $editRow -Name 'Edited row.txt'
        [System.Windows.Forms.Application]::DoEvents()
        $editTimer.Stop()
        $virtualChecks.Add('editMs=' + $editTimer.ElapsedMilliseconds)
        $virtualChecks.Add('editedTarget=' + [string]$editRow.SubItems[6].Text)
        $virtualChecks.Add('result=PASS')
    } catch {
        $virtualChecks.Add('result=FAIL ' + $_.Exception.Message)
        $virtualChecks.Add('stack=' + $_.ScriptStackTrace)
    }
    [System.IO.File]::WriteAllLines($virtualReport, $virtualChecks.ToArray())
    try { $form.Close() } catch { }
    try { $form.Dispose() } catch { }
    return
}

# Off-screen construction check used by the test suite: build and tear down the
# real window without showing anything, so wiring mistakes fail loudly.
if ($env:TRANSLATENAMES_SMOKE) {
    $form.ShowInTaskbar = $false
    $form.Opacity = 0.01
    $script:SmokeTimer = New-Object System.Windows.Forms.Timer
    $script:SmokeTimer.Interval = 1200
    $script:SmokeTimer.Add_Tick({
        $script:SmokeTimer.Stop()
        $form.Close()
    })
    $script:SmokeTimer.Start()
}

# End-to-end automation: preview -> apply (or undo) -> close, driven through the
# real timers and event handlers. Used to verify the transaction path offline.
if ($env:TRANSLATENAMES_SMOKE_APPLY) {
    $smokeLog = $env:TRANSLATENAMES_SMOKE_REPORT
    $maxSteps = if ($env:TRANSLATENAMES_SMOKE_STEPS) { [int]$env:TRANSLATENAMES_SMOKE_STEPS } else { 2400 }
    $isUndo = [bool]$env:TRANSLATENAMES_SMOKE_UNDO
    try {
        $form.ShowInTaskbar = $false
        $form.Opacity = 0.01
        $form.Show()
        [System.Windows.Forms.Application]::DoEvents()

        # Layout checks need to look at the window at sizes other than the one it
        # was saved at, in particular its own minimum width.
        if ($env:TRANSLATENAMES_SMOKE_SIZE) {
            $sizeParts = $env:TRANSLATENAMES_SMOKE_SIZE -split 'x'
            if ($sizeParts.Count -eq 2) {
                $form.ClientSize = New-Object System.Drawing.Size([int]$sizeParts[0], [int]$sizeParts[1])
                [System.Windows.Forms.Application]::DoEvents()
            }
        }

        if ($env:TRANSLATENAMES_SMOKE_FOLDER) {
            # A semicolon-separated list exercises the multi-select queue.
            $smokeRoots = @($env:TRANSLATENAMES_SMOKE_FOLDER -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            if ($smokeRoots.Count -gt 1) { Set-ScanRoots -Paths $smokeRoots } else { Set-FolderPath $smokeRoots[0] }
        }

        # List-only automation: fill the rows without sending anything, so the
        # "show me the files first" behaviour can be checked end to end.
        $isList = [bool]$env:TRANSLATENAMES_SMOKE_LIST
        if ($isUndo) {
            Refresh-UndoState
            Start-UndoJob
        } elseif ($isList) {
            Start-Scan -ListOnly
        } else {
            Start-Scan
        }

        $guard = 0
        while ((($script:Context) -or ($script:Job)) -and $guard -lt $maxSteps) {
            $guard++
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 25
        }

        if (-not $isUndo -and -not $isList -and -not $script:Context -and -not $script:Job -and $script:PreviewItems.Count -gt 0) {
            Start-ApplyJob
            while ((($script:Context) -or ($script:Job)) -and $guard -lt ($maxSteps * 2)) {
                $guard++
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 25
            }
        }

        # Editor geometry check: open the inline editor on one row before the
        # shot, so a PNG or the report shows exactly where it landed.
        if ($env:TRANSLATENAMES_SMOKE_EDIT) {
            $wanted = [int]$env:TRANSLATENAMES_SMOKE_EDIT
            $editable = @($script:PreviewItems | Where-Object { $_.Tag.State -ne 'Renamed' })
            if ($editable.Count -gt 0) {
                $pick = $editable[[Math]::Min([Math]::Max(0, $wanted - 1), $editable.Count - 1)]
                Start-CellEdit -Row $pick
            }
        }

        if ($env:TRANSLATENAMES_SMOKE_SHOT) {
            try {
                [System.Windows.Forms.Application]::DoEvents()
                $shot = New-Object System.Drawing.Bitmap($form.Width, $form.Height)
                $form.DrawToBitmap($shot, (New-Object System.Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
                # A native EDIT control does not print itself inside the parent's
                # render, so composite the editor's own render at its bounds.
                # Two real renders, not a mock-up: the shot shows what is on
                # screen, including the inline editor when one is open.
                if ($txtCellEdit.Visible -and $txtCellEdit.Width -gt 0) {
                    $editorShot = New-Object System.Drawing.Bitmap($txtCellEdit.Width, $txtCellEdit.Height)
                    try {
                        $txtCellEdit.DrawToBitmap($editorShot, (New-Object System.Drawing.Rectangle(0, 0, $txtCellEdit.Width, $txtCellEdit.Height)))
                        # The bitmap starts at the window origin, the control
                        # bounds at the client origin: offset by the chrome.
                        $inWindow = $form.RectangleToScreen($txtCellEdit.Bounds)
                        $offsetX = $inWindow.X - $form.Bounds.X
                        $offsetY = $inWindow.Y - $form.Bounds.Y
                        $canvas = [System.Drawing.Graphics]::FromImage($shot)
                        try { $canvas.DrawImageUnscaled($editorShot, $offsetX, $offsetY) }
                        finally { $canvas.Dispose() }
                        $editorShot.Save(($env:TRANSLATENAMES_SMOKE_SHOT -replace '\.png$', '') + '-editor.png', [System.Drawing.Imaging.ImageFormat]::Png)
                    } finally { $editorShot.Dispose() }
                }
                $shot.Save($env:TRANSLATENAMES_SMOKE_SHOT, [System.Drawing.Imaging.ImageFormat]::Png)
                $shot.Dispose()
            } catch {
                if ($smokeLog) {
                    [System.IO.File]::AppendAllText($smokeLog, ('SHOT ERROR: ' + $_.Exception.Message + [Environment]::NewLine))
                }
            }
        }

        # Clear-button check: empties the queue and the rows, touches no files.
        if ($env:TRANSLATENAMES_SMOKE_CLEAR) { Clear-Queue }

        # Include-guard check: uncheck both boxes the way a user would and make
        # sure one comes back, then let the report show the resulting state.
        if ($env:TRANSLATENAMES_SMOKE_INCLUDE) {
            $probeSaved = @([bool]$chkFiles.Checked, [bool]$chkFolders.Checked)
            $probeStatus = $lblStatus.Text
            $chkFiles.Checked = $false
            $chkFolders.Checked = $false
            $script:IncludeProbe = '{0}/{1}' -f $chkFiles.Checked, $chkFolders.Checked
            # Put the real settings back: a probe must never be saved as the
            # user's choice, which is exactly what happened once.
            $chkFiles.Checked = $probeSaved[0]
            $chkFolders.Checked = $probeSaved[1]
            $lblStatus.Text = $probeStatus
        }

        if ($smokeLog) {
            $form.PerformLayout()
            $rowHeights = $root.GetRowHeights()
            $colSum = 0
            foreach ($column in $lvResults.Columns) { $colSum += [int]$column.Width }
            # Real fit test: the wider caption must fit in the space left of the
            # header buttons. titleFlow is Dock=Fill, so its own width proves nothing.
            $titleNeed = [Math]::Max($lblTitle.PreferredWidth, $lblSubtitle.PreferredWidth)
            $titleAvail = $headerRow.ClientSize.Width - $headerButtons.Width
            $titleFits = ($titleNeed -le $titleAvail)
            $lines = @(
                ('title=' + $form.Text)
                ('columns=' + $colSum + '/' + $lvResults.ClientSize.Width)
                ('titleFits=' + [bool]$titleFits + ' need=' + $titleNeed + ' avail=' + $titleAvail + ' flow=' + $titleFlow.Width)
                ('preview=' + $script:PreviewItems.Count)
                ('finalPlan=' + $script:FinalPlan.Count)
                ('status=' + $lblStatus.Text)
                ('warnings=' + ($script:Warnings -join ' | '))
                ('undoCount=' + $script:UndoJournal.Count)
                ('steps=' + $guard)
                ('client=' + $form.ClientSize.Width + 'x' + $form.ClientSize.Height)
                ('rows=' + ($rowHeights -join ','))
                ('headerRow=' + $headerRow.Height + ' dropZone=' + $dropZone.Height + ' langRow=' + $langRow.Height + ' actions=' + $actions.Height + ' filterRow=' + $filterRow.Height)
                ('includeFiles=' + $chkFiles.Checked + ' includeFolders=' + $chkFolders.Checked + ' includeProbe=' + [string]$script:IncludeProbe)
                ('offline=' + $chkOffline.Checked + ' batch=' + $chkBatch.Checked + ' provider=' + [string]$cmbProvider.SelectedItem)
                ('statusLabel=' + $lblStatus.Height + '/' + $lblStatus.PreferredHeight)
                ('hintLabel=' + $lblHint.Height + '/' + $lblHint.PreferredHeight)
                ('previewBtn=' + $btnPreview.Height + '/' + $btnPreview.PreferredSize.Height)
                ('browseBtn=' + $btnBrowse.Height + '/' + $btnBrowse.PreferredSize.Height)
                ('fontHeight=' + [Math]::Round($form.Font.GetHeight(), 1))
                ('dpiScale=' + $script:DpiScale + ' lineHeight=' + $script:LineHeight)
                ('minSize=' + $form.MinimumSize.Width + 'x' + $form.MinimumSize.Height)
                ('actionsPreferred=' + $actions.PreferredSize.Width + 'x' + $actions.PreferredSize.Height)
                ('previewWidth=' + $btnPreview.Width + '/' + $btnPreview.PreferredSize.Width)
                ('bottomOfRoot=' + $root.Padding.Top + ($rowHeights | Measure-Object -Sum).Sum)
                ('cellEditVisible=' + [bool]$txtCellEdit.Visible)
                ('cellEditRow=' + [int]$script:ViewRows.IndexOf($script:CellEditRow))
                ('cellEditBox=' + $txtCellEdit.Bounds.ToString())
                ('cellEditCell=' + (Get-CellEditBounds -Row $script:CellEditRow).ToString())
                ('cellEditZ=' + $form.Controls.GetChildIndex($txtCellEdit) + '/' + $form.Controls.GetChildIndex($root) + ' parent=' + $txtCellEdit.Parent.GetType().Name)
                ('cellEditCover=' + $lvResults.RectangleToClient($form.RectangleToScreen($txtCellEdit.Bounds)).ToString() + ' cell=' + (Get-CellEditBounds -Row $script:CellEditRow).ToString())
            )
            [System.IO.File]::WriteAllLines($smokeLog, [string[]]$lines)
        }
    } catch {
        if ($smokeLog) {
            [System.IO.File]::AppendAllText($smokeLog,
                ('ERROR: ' + $_.Exception.Message + [Environment]::NewLine + 'STACK: ' + $_.ScriptStackTrace + [Environment]::NewLine))
        }
    }
    try { $form.Close() } catch { }
    try { $form.Dispose() } catch { }
    return
}

try {
    [System.Windows.Forms.Application]::Run($form)
} finally {
    try { $form.Dispose() } catch { }
}

#endregion
