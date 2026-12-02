---
title: Overview
lead: WinCOM lets Ring programs use COM objects: ADO and Microsoft Access, Excel, Word, WMI, scripting objects and more.
---

## Introduction

WinCOM package for the Ring programming language

COM (Component Object Model) is the MS-Windows technology that lets programs use objects provided by other programs and libraries. Many Windows components and applications provide COM objects:

- **ADO** (`ADODB.Connection`, `ADODB.Recordset`, `ADODB.Command`, ...) and **ADOX** (`ADOX.Catalog`): databases like Microsoft Access, SQL Server, Excel files, ... using OLE DB providers
- **Scripting** (`Scripting.Dictionary`, `Scripting.FileSystemObject`) and **WScript** (`WScript.Shell`)
- **WMI** (`winmgmts:`): system information and management
- **Microsoft Office** (`Excel.Application`, `Word.Application`, `Outlook.Application`, ...)

This package uses COM Automation (late binding using the `IDispatch` interface, like VBScript and Visual Basic), so any COM object that supports Automation can be used from Ring:

```ring
load "wincom.ring"

oConnection = com_createobject("ADODB.Connection")
com_invoke(oConnection, "Open", "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\Data\Shop.accdb")
oRecordset = com_invoke(oConnection, "Execute", "SELECT Name, Price FROM Products")
while ! com_get(oRecordset, "EOF")
	? com_get(oRecordset, 'Fields("Name").Value') + " : " + 
	  com_get(oRecordset, 'Fields("Price").Value')
	com_invoke(oRecordset, "MoveNext")
end
com_invoke(oConnection, "Close")
```


## Features


- Create COM objects using the ProgID (`"ADODB.Connection"`) or the CLSID (`"{...}"`), get objects using monikers (`"winmgmts:"`, file names) or the running instance (`Excel.Application`)
- Get and set properties, call methods, with any number of arguments
- Paths: `"Fields.Count"`, `'Fields("Name").Value'`, `"Cells(2, 3).Value"` (one call instead of many)
- Automatic conversion between Ring values and `VARIANT` values: numbers, UTF-8 strings (including `char(0)`), lists (arrays with many dimensions), COM objects, dates, booleans, binary data
- Values that don't exist in Ring: `com_null()`, `com_empty()`, `com_missing()` (optional parameters), `com_bool()`, `com_date()`, `com_currency()`, `com_bytes()`, `com_variant()`
- Enumerate collections (like `For Each` in Visual Basic) using `com_items()`
- ByRef (output) arguments using `com_byref()` and `com_byrefvalue()`, like `RecordsAffected` in `Connection.Execute()`
- Named arguments (like `Name:=Value` in Visual Basic) using `com_named()`
- COM events (connection points): run Ring code when the object raises an event, read the event arguments and change the ByRef arguments (like cancelling an ADO command or closing an Excel workbook). Errors in the event handlers are raised by the function that caused the event
- COM objects are released by the Ring garbage collector, or now using `com_release()`
- COM errors (with the description provided by the object, like the database engine error messages) are Ring errors, so they can be caught using `try/catch`
- Object-Oriented Programming using the `COMObject` and `COMEvents` classes
- Explore objects: `com_typename()` and `com_members()` (from the type information)
- ADO and ADOX constants (`adOpenKeyset`, `adLockOptimistic`, `adVarWChar`, `adSchemaTables`, ...)
- Samples that use ADO, ADOX, DAO and JRO with Microsoft Access databases (create databases and tables, insert/update/delete, parameters, editing records, transactions, schema, saved queries, events, errors, export to CSV/XML/Excel, compacting, and a GUI application using RingQt), Microsoft Excel and Word automation, MSXML and a COM objects explorer
- Two dimensions arrays (`com_matrix()`), like `Range.Value` in Microsoft Excel: write or read all the cells in one call
- Read the constants (enumerations) of type libraries using `com_constants()`, like `adOpenStatic`, `xlBarClustered` or `wdFormatPDF`, and generate Ring files that define them
- Can be used from many threads (RingThreads): each thread has its own COM apartment and state
- Create objects on other computers (DCOM) using `com_createobject(cProgID, cServer)`



## Where to go next

- [Getting started](getting-started.html): install, and the first programs.
- [Samples](samples.html): the programs of the package.
- [Functions and classes](api.html): every com_*() function, COMObject and COMEvents.
- [Source reference](source.html): the Ring source files with their comments.

## License

MIT License
