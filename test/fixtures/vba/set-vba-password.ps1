param([int]$TargetPid, [string]$Password, [int]$Lock)
# Fills in the project properties dialog of the Visual Basic Editor in the Excel process that
# generate-vba-model-fixtures.ps1 started: a new password for a new project.
Add-Type @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class Dialogs {
    public delegate bool Visit(IntPtr window, IntPtr state);
    [DllImport("user32")] static extern bool EnumWindows(Visit visit, IntPtr state);
    [DllImport("user32")] static extern bool EnumChildWindows(IntPtr window, Visit visit, IntPtr state);
    [DllImport("user32")] static extern uint GetWindowThreadProcessId(IntPtr window, out int pid);
    [DllImport("user32", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32")] static extern int GetDlgCtrlID(IntPtr window);
    [DllImport("user32")] public static extern IntPtr SendMessage(IntPtr window, int message, IntPtr w, IntPtr l);
    [DllImport("user32")] public static extern bool PostMessage(IntPtr window, int message, IntPtr w, IntPtr l);
    public static IntPtr Find(int pid) {
        IntPtr found = IntPtr.Zero;
        EnumWindows((window, state) => {
            int owner; GetWindowThreadProcessId(window, out owner);
            var name = new StringBuilder(64); GetClassName(window, name, 64);
            if (owner == pid && name.ToString() == "#32770") found = window;
            return found == IntPtr.Zero;
        }, IntPtr.Zero);
        return found;
    }
    public static IntPtr Item(IntPtr dialog, int id) {
        IntPtr found = IntPtr.Zero;
        EnumChildWindows(dialog, (window, state) => { if (GetDlgCtrlID(window) == id) found = window; return found == IntPtr.Zero; }, IntPtr.Zero);
        return found;
    }
}
'@
$end = (Get-Date).AddSeconds(20)
while (($dialog = [Dialogs]::Find($TargetPid)) -eq [IntPtr]::Zero) { if ((Get-Date) -gt $end) { exit 1 }; Start-Sleep -Milliseconds 100 }
[void][Dialogs]::SendMessage($dialog, 0x465, [IntPtr]1, [IntPtr]::Zero) # PSM_SETCURSEL: the page "Protection"
Start-Sleep -Milliseconds 300
if ($Lock) { [void][Dialogs]::SendMessage([Dialogs]::Item($dialog, 5463), 0xF5, [IntPtr]::Zero, [IntPtr]::Zero) } # BM_CLICK
foreach ($id in 5461, 5462) {
    $box = [Dialogs]::Item($dialog, $id)
    foreach ($character in $Password.ToCharArray()) { [void][Dialogs]::SendMessage($box, 0x102, [IntPtr][int]$character, [IntPtr]1) } # WM_CHAR
}
[void][Dialogs]::PostMessage([Dialogs]::Item($dialog, 1), 0xF5, [IntPtr]::Zero, [IntPtr]::Zero)
