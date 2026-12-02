---
title: Access and limitations
lead: Notes about Microsoft Access and the known limitations.
---

## Notes about Microsoft Access

These notes are about the Microsoft Access Database Engine (ACE). The same problems happen in VBScript and Visual Basic:

- Use `adDate` (not `adDBTimeStamp`) for date parameters. With `adDBTimeStamp` the day and the month may be swapped (depends on the regional settings).
- Executing the same `INSERT` command again with new parameter values may swap the day and the month of dates, or fail with Boolean values (`Data type mismatch in criteria expression`). Create a new `ADODB.Command` for each record, or add the records using `Recordset.AddNew()`. Commands that read data (`SELECT`) can be executed many times.
- `ADOX.Catalog.Create()` creates the database file and returns an open connection. Close the connection to unlock the file.
- `Connection.Execute()` returns a forward-only Recordset: use `Recordset.Open()` with `adUseClient` (or `adOpenKeyset`/`adOpenStatic`) for `RecordCount`, `Find`, `Filter` and `Sort`.
- In SQL statements, dates are written as `#2026-01-05#`.
- `ADOX.Catalog` keeps the objects that it read. Call `Tables.Refresh`, `Views.Refresh` or `Procedures.Refresh` after changing the database.
- Saved queries: `CREATE VIEW` (SELECT queries) and `CREATE PROCEDURE` (parameter and action queries), executed using `adCmdStoredProc` or `EXECUTE QueryName 'Value'`.
- Compacting a database needs DAO (`DAO.DBEngine.120`, installed with the engine); `JRO.JetEngine` is available for 32-bit programs only.
- Excel workbooks and CSV files can be used like databases (`Extended Properties='Excel 12.0 Xml;HDR=YES'` or `'text;HDR=YES;FMT=Delimited'`), without Microsoft Excel. Excel text columns are Memo columns.
- The engine of new Microsoft Office versions (ACE 16) refuses queries that read other files from an Access connection (like `SELECT * FROM [Excel 12.0 Xml;DATABASE=file].[Sheet$]`): the error is `Operation is not supported for this type of object`. Open a connection to the file instead (see `test27_excel_and_csv_files.ring`). Jet (Ring 32-bit) supports these queries.


## Known Limitations

- DCOM uses the account of the user that runs the program and the default security settings of COM (see [Using COM Objects on Other Computers](threads-dcom.html#using-com-objects-on-other-computers-dcom)).

- `ByRef` arguments must be created using `com_byref()`; other values are passed by value.
- Events need an events interface that supports `IDispatch` (dispinterfaces, like ADO, Office and most Automation objects).
- Objects that don't support `IDispatch` (early binding only interfaces) can't be used, except passing them to methods.
- COM is initialized in the Single-Threaded Apartment of the thread that uses the functions (like Visual Basic). Don't share COM objects between Ring threads.
- The OLE DB provider must have the same architecture as Ring (64-bit Ring needs a 64-bit provider).
- Ring keeps some temporary values until the function returns, so a COM object may be released when the function returns (not immediately when the variable changes). Call `Close()` (for connections, recordsets and files), `Quit()` (for applications) or `com_release()` when you need it now.

