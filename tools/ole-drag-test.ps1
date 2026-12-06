# Emits one genuine Windows file drag for the isolated workspace acceptance test.
# The test keeps its own destination window above unrelated windows during the drag.
param(
  [Parameter(Mandatory)][ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })][string]$SourceFile,
  [Parameter(Mandatory)][int]$TargetX,
  [Parameter(Mandatory)][int]$TargetY
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type -TypeDefinition @"
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;

public static class NativeTestMouse {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetCursorPos(out Point point);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] private static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);

  public static void Drag(int x, int y, int targetX, int targetY) {
    var thread = new Thread(() => {
      Thread.Sleep(550);
      SetCursorPos(x, y);
      mouse_event(2, 0, 0, 0, UIntPtr.Zero);
      Thread.Sleep(200);
      for (int index = 1; index <= 12; index++) {
        SetCursorPos(x + (targetX - x) * index / 12, y + (targetY - y) * index / 12);
        Thread.Sleep(35);
      }
      Thread.Sleep(650);
      mouse_event(4, 0, 0, 0, UIntPtr.Zero);
    });
    thread.IsBackground = true;
    thread.Start();
  }
}
"@ -ReferencedAssemblies System.Drawing
[void][NativeTestMouse]::SetProcessDPIAware()
$previousCursor = [Drawing.Point]::Empty
$canRestore = [NativeTestMouse]::GetCursorPos([ref]$previousCursor)

$form = New-Object Windows.Forms.Form
$form.StartPosition = 'Manual'
$form.FormBorderStyle = 'None'
$form.TopMost = $true
$form.ClientSize = [Drawing.Size]::new(155, 46)
$monitor = [Windows.Forms.Screen]::FromPoint([Drawing.Point]::new($TargetX, $TargetY)).WorkingArea
$x = if ($TargetX + 420 -lt $monitor.Right) { $TargetX + 280 } else { $TargetX - 325 }
$form.Location = [Drawing.Point]::new($x, $TargetY + 25)
$label = New-Object Windows.Forms.Label
$label.Text = 'Synthetic material'
$label.Dock = 'Fill'
$label.TextAlign = 'MiddleCenter'
$form.Controls.Add($label)

$script:result = 'None'
$label.Add_MouseDown({
  $data = New-Object Windows.Forms.DataObject
  $data.SetData([Windows.Forms.DataFormats]::FileDrop, [string[]]@($SourceFile))
  $script:result = [string]$label.DoDragDrop($data, [Windows.Forms.DragDropEffects]::Copy)
  $form.Close()
})
$timer = New-Object Windows.Forms.Timer
$timer.Interval = 7000
$timer.Add_Tick({ $timer.Stop(); $form.Close() })
$form.Add_Shown({
  $center = $label.PointToScreen([Drawing.Point]::new(70, 20))
  [NativeTestMouse]::Drag($center.X, $center.Y, $TargetX, $TargetY)
  $timer.Start()
})
try {
  [Windows.Forms.Application]::Run($form)
} finally {
  $timer.Dispose()
  $form.Dispose()
  if ($canRestore) { [void][NativeTestMouse]::SetCursorPos($previousCursor.X, $previousCursor.Y) }
}
Write-Output ('OLE drop effect: ' + $script:result)
if ($script:result -eq 'None') { exit 1 }
