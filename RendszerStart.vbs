' ***********************************
' *         VBScript írta:          *
' *            DoWtHen              *
' *  a Dakadran Oldala weboldalnak  *
' *       http://dakadran.hu        *
' *     Start Menü kényszerített    *
' *       indítási mûveletek        *
' *             32-64Bit            *
' * Átírva: 2018.01.01              *
' * Átírva: 2026.12.04              *
' ***********************************

Dim WshShell, WShell
Set WShShell = WScript.CreateObject("WScript.Shell")
Set WShell = WScript.CreateObject("WScript.Shell")

' Ez a 3 sor megadja a Környezeti Változóból a mappa elérési útját!!!
'                     -----------------------
Set WshShell = WScript.CreateObject("WScript.Shell")
'Set WshSysEnv = WshShell.Environment("SYSTEM")

   On Error Resume Next
Sub Inditasok
  For i = 1 to 4
   WShell.CurrentDirectory = "e:\)) LETÖLTÉSEK ((\HTTP\simplecodegenerator\" 'Beállítja a kezdõ könyvtárat
   WShshell.run "SimpleCodeGenerator.exe"
   If Err.Number <> 0 Then HibaUzenet("Kód Generátor nem indult el!") 'Hiba esetén üzenet jelenik meg.
  Next

   WShshell.run "msedge.exe" ' Edge böngészõ elindítása
   If Err.Number <> 0 Then HibaUzenet("Edge nem indult el!") 'Hiba esetén üzenet jelenik meg.

   WShell.CurrentDirectory = "E:\Dropbox\Masolt programok\Ablak méretezõ\" 'Beállítja a kezdõ könyvtárat
   WShshell.run "sizer.exe"
   If Err.Number <> 0 Then HibaUzenet("Sizer nem indult el!") 'Hiba esetén üzenet jelenik meg.

' Nem Kell
  '  WShell.CurrentDirectory = "e:\Dropbox\" 'Beállítja a kezdõ könyvtárat
  '  WShshell.run "Firefox_bizment.cmd"
  '  If Err.Number <> 0 Then HibaUzenet("Firefox biztonsági mentés nem indult el!") 'Hiba esetén üzenet jelenik meg.
End Sub

Sub HibaUzenet(strMessage)
   WScript.Echo strMessage
   'WScript.Echo Err.Number & " Srce: " & Err.Source & " Desc: " &  Err.Description 'kiírja a teljes hiba kódot
   Err.Clear
End Sub

Inditasok()