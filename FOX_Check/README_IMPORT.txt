FOX_Check VBA modules - import instructions (Windows and Mac)
=============================================================

Files
-----
  clsDict.cls        class module   (NEW - required; the five modules use it everywhere)
  modFC_Config.bas   standard module
  modFC_Parse.bas    standard module
  modFC_Load.bas     standard module
  modFC_Build.bas    standard module
  modFC_Main.bas     standard module  (entry points: RunBeforeInput, RunAfterInput, InstallButtons, CheckSetup)

Import (do NOT copy/paste the file contents into a module: the first line
"Attribute VB_Name = ..." only works through Import and shows as a compile
error when pasted)
-------------------------------------------------------------------------
1. Open the workbook, press Alt+F11 (Windows) or Fn+Option+F11 / Tools >
   Macro > Visual Basic Editor (Mac).
2. In the Project window remove any old copies of these six modules:
   right-click each > Remove ... > No (do not export).
3. File > Import File... and import the six files, one at a time, in any
   order. On Mac the dialog may only show *.bas/*.cls when you choose
   "All files".
4. Debug > Compile VBAProject. It must compile with no message.
5. Run CheckSetup (Alt+F8 / Tools > Macro > Macros): it lists any sheet or
   [SETTINGS] key that is missing before you touch real data.
6. Run InstallButtons once to (re)create the two buttons on CONTROL.

What was wrong / what changed
-----------------------------
- clsDict.cls was never delivered with the modules. Every module declares
  variables "As clsDict", so without it nothing compiles ("User-defined
  type not defined"). It is now included; it needs no Scripting runtime,
  so it runs on Mac and Windows.
- ReadTextFile used ADODB.Stream (Windows only, COM) with a binary
  fallback that mangled UTF-8. One cross-platform reader is used now:
  shared binary read + UTF-8/UTF-16 decoding (Windows-1252 bytes kept),
  file handle always closed. Windows keeps ADODB only as a fallback for
  paths with characters outside the system code page; Mac asks the
  sandbox for access to a typed path (GrantAccessToMultipleFiles).
- PickFile: Excel for Mac rejects the Windows file-filter string. The
  dialog is now called per platform (#If Mac), with an AppleScript chooser
  and a typed-path fallback, so a run never ends silently.
- Error messages were blank: the handlers called procedures that contain
  "On Error", which resets Err before MsgBox read it. Every handler now
  copies Err.Number/Description first, so the reason is always shown.
- Dir$ replaced by FileExists (GetAttr, POSIX-path safe); Button objects
  are late-bound (Object) so the Mac type library differences cannot
  matter; Application.Calculation restore is guarded.
- Optional settings (CsvDelimiter, ExcludeInHours, J2DateOrder,
  FoxDateOrder, FoxDirectionSource, FoxNegativeFcyMeans,
  MaxHeaderScanRows, BlotterPerspective, BlotterDealerLabel, DealerName,
  MarketOpenTime, FoxCsvDelimiter) now default when absent instead of
  stopping the run. Required: LocalCurrency, CounterpartyName,
  CutoffTime, FoxHeaderMustContain, TolIDR, TolFCY, TolRate.
- Parsers accept 8-digit dates (20260924, as text or number), 5-digit
  Excel serials as text, trailing-minus amounts, non-breaking spaces,
  times with fractions / zone letters / AM-PM; a DB2 timestamp with an
  impossible hour is rejected instead of silently becoming midnight;
  RoundHalfUp no longer loses a cent on values like 2.675.
- FOX direction by sign now works when only the IDR leg carries the sign;
  the J2_CHECKS flag summary never drops flag types; text cells (party,
  status, dealer, Cont.No, keys) are written as text so leading zeros
  and regional settings cannot change them.
- A FOX workbook that is already open in Excel is read in place and not
  closed; the loader never leaves a second copy open on error.
- Every sheet/config/array access was hardened against Empty, error
  values and zero rows so a bad cell becomes a flag or a clear message,
  not "Type mismatch".

No Declare statements, no ActiveX, no Scripting.Dictionary, no ADODB, no
FileDialog: the project uses only VBA 7.1 + the Excel object model that
both platforms share.
