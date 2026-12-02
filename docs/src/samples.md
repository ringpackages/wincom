---
title: Samples
lead: The sample programs of the package, with a screenshot of the GUI application.
---


The samples are in `ring/samples/UsingWinCOM`.

| Sample | Description |
|--------|-------------|
| `test01_scripting_dictionary.ring` | `com_createobject()`, `com_invoke()`, `com_get()`, `com_set()`, `com_items()` using `Scripting.Dictionary` |
| `test02_filesystemobject.ring` | Drives, folders and Unicode text files using `Scripting.FileSystemObject` |
| `test03_comobject_class.ring` | The `COMObject` class: `WScript.Shell`, environment variables, running commands, braces, members |
| `test04_create_access_database.ring` | Create a Microsoft Access database (ADOX), create tables and indexes (SQL), read the structure (ADOX Catalog) |
| `test05_insert_and_select.ring` | `INSERT`, `UPDATE`, `DELETE`, `SELECT`, fields, Null values and aggregate functions |
| `test06_parameters.ring` | `ADODB.Command` with parameters (Unicode, quotes and SQL injection are safe) |
| `test07_recordset_editing.ring` | `ADODB.Recordset`: `AddNew`, `Update`, `Delete`, `Find`, `Filter`, `Sort` |
| `test08_getrows_and_schema.ring` | `GetRows()`, `com_rowsfromcolumns()`, `OpenSchema()` (tables and columns) |
| `test09_transactions.ring` | `BeginTrans()`, `CommitTrans()`, `RollbackTrans()` |
| `test10_errors.ring` | Errors from COM objects and from the database engine, `Connection.Errors` |
| `test11_export_data.ring` | Export to CSV (`GetString()` + `ADODB.Stream`) and XML (`Recordset.Save()`), binary data |
| `test12_access_to_excel.ring` | Copy the data of an Access database to an Excel workbook (needs Microsoft Excel) |
| `test13_unit_tests.ring` | Unit tests |
| `test14_wmi.ring` | System information using WMI (`com_getobject("winmgmts:")`) |
| `test15_byref_and_named_args.ring` | `com_byref()` (`RecordsAffected`) and `com_named()` (`Recordset.Open()` with named arguments) |
| `test16_ado_events.ring` | ADO events: log the SQL statements and cancel `DROP` statements |
| `test17_excel_events.ring` | Excel events: `SheetChange`, `NewWorkbook`, cancel `BeforeClose` (needs Microsoft Excel) |
| `test18_adox_objects.ring` | Create tables, primary and foreign keys and indexes using the ADOX objects |
| `test19_access_queries.ring` | Saved queries: views, parameter queries and action queries |
| `test20_compact_database.ring` | Compact a database using DAO (`.accdb`) or JRO (`.mdb`, Ring 32-bit) |
| `test21_products_gui.ring` | A GUI application (RingQt): search, add, delete and edit the records of an Access table |
| `test22_excel_2d_arrays.ring` | Export to Excel using `com_matrix()` (one call for all the cells), formats, a formula and a chart (needs Microsoft Excel) |
| `test23_word_report.ring` | A Word report (heading, paragraph and table) from an Access table, saved as `.docx` and `.pdf` (needs Microsoft Word) |
| `test24_msxml.ring` | XML using MSXML: create, save, load, XPath queries and parse errors |
| `test25_com_explorer.ring` | Print the properties, methods (with the parameter names and descriptions) and events of a COM object (`ring test25_com_explorer.ring ADODB.Connection`) |
| `test26_generate_constants.ring` | Read the constants of a type library using `com_constants()` and generate a Ring file (`ring test26_generate_constants.ring Excel.Application excelconstants.ring`) |
| `test27_excel_and_csv_files.ring` | Create and read Excel workbooks and CSV files using ADO (without Microsoft Excel), and import prices from a workbook into an Access table |
| `test28_threads.ring` | Using COM objects from many threads (RingThreads) |
| `test29_wmi_events.ring` | Asynchronous WMI events: know when processes start and stop (`WbemScripting.SWbemSink` and `com_processmessages()`) |
| `test30_files_in_access.ring` | Store files (binary data) in an Access table, read them using `Field.Value` and `GetChunk()`, and save them using `ADODB.Stream` |
| `test31_shell_application.ring` | Windows Shell (`Shell.Application`): folder items, the details that Windows Explorer shows, properties and verbs |

The Microsoft Access samples use `accesshelper.ring`. It selects the provider (`Microsoft.ACE.OLEDB.16.0`, `Microsoft.ACE.OLEDB.12.0` or `Microsoft.Jet.OLEDB.4.0`), creates the sample database and the `Products` table, and prints Recordsets as tables. The samples delete the database files at the end. The Office samples keep the files that they create (`products.xlsx`, `products_2d.xlsx`, `products_report.docx` and `products_report.pdf`), and `test26_generate_constants.ring` keeps the generated file (`adoconstants.ring`).

Screen shot of `test21_products_gui.ring`:

![Products GUI](img/wincom_shot1.png)

Output of `test05_insert_and_select.ring` (first part):

```
All the products:

ID | Name      | Category   | Price | Quantity | Added      | InStock | Notes
---+-----------+------------+-------+----------+------------+---------+--------------
1  | Product A | Category 1 | 10.50 | 100      | 2026-01-05 | 1       | First product
2  | Product B | Category 1 | 25    | 0        | 2026-01-12 | 0       | (Null)
3  | Product C | Category 2 | 7.25  | 42       | 2026-02-03 | 1       | Fragile
4  | Product D | Category 2 | 99.99 | 5        | 2026-03-18 | 1       | (Null)
5  | Product E | Category 3 | 3     | 250      | 2026-04-22 | 1       | Sold in packs
```

