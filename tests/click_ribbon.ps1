# Click the ribbon button through UI Automation (the real user path)
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

$sig = @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public class W32 {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    public static IntPtr FindPpt() {
        IntPtr found = IntPtr.Zero;
        EnumWindows((h, p) => {
            if (!IsWindowVisible(h)) return true;
            var sb = new StringBuilder(256);
            GetClassName(h, sb, 256);
            if (sb.ToString() == "PPTFrameClass") { found = h; return false; }
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
"@
Add-Type -TypeDefinition $sig

$hwnd = [W32]::FindPpt()
if ($hwnd -eq [IntPtr]::Zero) { Write-Host "no window"; exit 1 }
$root = [System.Windows.Automation.AutomationElement]::FromHandle($hwnd)

$tabCond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::TabItem)
$tabs = $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $tabCond)
$target = $null
foreach ($t in $tabs) { if ($t.Current.Name -eq "PPT Agent") { $target = $t } }
if (-not $target) { Write-Host "PPT Agent tab not found"; exit 1 }

$target.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
Start-Sleep -Milliseconds 800
Write-Host "tab selected"

$btnCond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Button)
$buttons = $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $btnCond)
$btn = $null
foreach ($b in $buttons) {
    # custom ribbon buttons have no AutomationId; ours is the only name containing "/"
    if ($b.Current.Name -like "*/*") { $btn = $b }
}
if (-not $btn) {
    Write-Host "button not found; ids seen:"
    foreach ($b in $buttons) { Write-Host ("  " + $b.Current.AutomationId + " | " + $b.Current.Name) }
    exit 1
}
Write-Host ("button: " + $btn.Current.Name)
$btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
Write-Host "invoked"
