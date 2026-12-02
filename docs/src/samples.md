---
title: Samples
lead: The sample programs of the package, with a screenshot of the GUI application.
---


The samples are in `ring/samples/UsingWinCOM`. Each sample name links to its source code in this documentation (at the end of the page) and to the file on GitHub.

| Sample | Description | Code |
|--------|-------------|------|
| [`test01_scripting_dictionary.ring`](#test01scriptingdictionaryring) | `com_createobject()`, `com_invoke()`, `com_get()`, `com_set()`, `com_items()` using `Scripting.Dictionary` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test01_scripting_dictionary.ring) |
| [`test02_filesystemobject.ring`](#test02filesystemobjectring) | Drives, folders and Unicode text files using `Scripting.FileSystemObject` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test02_filesystemobject.ring) |
| [`test03_comobject_class.ring`](#test03comobjectclassring) | The `COMObject` class: `WScript.Shell`, environment variables, running commands, braces, members | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test03_comobject_class.ring) |
| [`test04_create_access_database.ring`](#test04createaccessdatabasering) | Create a Microsoft Access database (ADOX), create tables and indexes (SQL), read the structure (ADOX Catalog) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test04_create_access_database.ring) |
| [`test05_insert_and_select.ring`](#test05insertandselectring) | `INSERT`, `UPDATE`, `DELETE`, `SELECT`, fields, Null values and aggregate functions | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test05_insert_and_select.ring) |
| [`test06_parameters.ring`](#test06parametersring) | `ADODB.Command` with parameters (Unicode, quotes and SQL injection are safe) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test06_parameters.ring) |
| [`test07_recordset_editing.ring`](#test07recordseteditingring) | `ADODB.Recordset`: `AddNew`, `Update`, `Delete`, `Find`, `Filter`, `Sort` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test07_recordset_editing.ring) |
| [`test08_getrows_and_schema.ring`](#test08getrowsandschemaring) | `GetRows()`, `com_rowsfromcolumns()`, `OpenSchema()` (tables and columns) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test08_getrows_and_schema.ring) |
| [`test09_transactions.ring`](#test09transactionsring) | `BeginTrans()`, `CommitTrans()`, `RollbackTrans()` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test09_transactions.ring) |
| [`test10_errors.ring`](#test10errorsring) | Errors from COM objects and from the database engine, `Connection.Errors` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test10_errors.ring) |
| [`test11_export_data.ring`](#test11exportdataring) | Export to CSV (`GetString()` + `ADODB.Stream`) and XML (`Recordset.Save()`), binary data | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test11_export_data.ring) |
| [`test12_access_to_excel.ring`](#test12accesstoexcelring) | Copy the data of an Access database to an Excel workbook (needs Microsoft Excel) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test12_access_to_excel.ring) |
| [`test13_unit_tests.ring`](#test13unittestsring) | Unit tests | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test13_unit_tests.ring) |
| [`test14_wmi.ring`](#test14wmiring) | System information using WMI (`com_getobject("winmgmts:")`) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test14_wmi.ring) |
| [`test15_byref_and_named_args.ring`](#test15byrefandnamedargsring) | `com_byref()` (`RecordsAffected`) and `com_named()` (`Recordset.Open()` with named arguments) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test15_byref_and_named_args.ring) |
| [`test16_ado_events.ring`](#test16adoeventsring) | ADO events: log the SQL statements and cancel `DROP` statements | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test16_ado_events.ring) |
| [`test17_excel_events.ring`](#test17exceleventsring) | Excel events: `SheetChange`, `NewWorkbook`, cancel `BeforeClose` (needs Microsoft Excel) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test17_excel_events.ring) |
| [`test18_adox_objects.ring`](#test18adoxobjectsring) | Create tables, primary and foreign keys and indexes using the ADOX objects | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test18_adox_objects.ring) |
| [`test19_access_queries.ring`](#test19accessqueriesring) | Saved queries: views, parameter queries and action queries | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test19_access_queries.ring) |
| [`test20_compact_database.ring`](#test20compactdatabasering) | Compact a database using DAO (`.accdb`) or JRO (`.mdb`, Ring 32-bit) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test20_compact_database.ring) |
| [`test21_products_gui.ring`](#test21productsguiring) | A GUI application (RingQt): search, add, delete and edit the records of an Access table | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test21_products_gui.ring) |
| [`test22_excel_2d_arrays.ring`](#test22excel2darraysring) | Export to Excel using `com_matrix()` (one call for all the cells), formats, a formula and a chart (needs Microsoft Excel) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test22_excel_2d_arrays.ring) |
| [`test23_word_report.ring`](#test23wordreportring) | A Word report (heading, paragraph and table) from an Access table, saved as `.docx` and `.pdf` (needs Microsoft Word) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test23_word_report.ring) |
| [`test24_msxml.ring`](#test24msxmlring) | XML using MSXML: create, save, load, XPath queries and parse errors | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test24_msxml.ring) |
| [`test25_com_explorer.ring`](#test25comexplorerring) | Print the properties, methods (with the parameter names and descriptions) and events of a COM object (`ring test25_com_explorer.ring ADODB.Connection`) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test25_com_explorer.ring) |
| [`test26_generate_constants.ring`](#test26generateconstantsring) | Read the constants of a type library using `com_constants()` and generate a Ring file (`ring test26_generate_constants.ring Excel.Application excelconstants.ring`) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test26_generate_constants.ring) |
| [`test27_excel_and_csv_files.ring`](#test27excelandcsvfilesring) | Create and read Excel workbooks and CSV files using ADO (without Microsoft Excel), and import prices from a workbook into an Access table | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test27_excel_and_csv_files.ring) |
| [`test28_threads.ring`](#test28threadsring) | Using COM objects from many threads (RingThreads) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test28_threads.ring) |
| [`test29_wmi_events.ring`](#test29wmieventsring) | Asynchronous WMI events: know when processes start and stop (`WbemScripting.SWbemSink` and `com_processmessages()`) | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test29_wmi_events.ring) |
| [`test30_files_in_access.ring`](#test30filesinaccessring) | Store files (binary data) in an Access table, read them using `Field.Value` and `GetChunk()`, and save them using `ADODB.Stream` | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test30_files_in_access.ring) |
| [`test31_shell_application.ring`](#test31shellapplicationring) | Windows Shell (`Shell.Application`): folder items, the details that Windows Explorer shows, properties and verbs | [GitHub](https://github.com/ringpackages/wincom/blob/main/samples/UsingWinCOM/test31_shell_application.ring) |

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


## Source code

### test01_scripting_dictionary.ring

{{source:samples/UsingWinCOM/test01_scripting_dictionary.ring}}

### test02_filesystemobject.ring

{{source:samples/UsingWinCOM/test02_filesystemobject.ring}}

### test03_comobject_class.ring

{{source:samples/UsingWinCOM/test03_comobject_class.ring}}

### test04_create_access_database.ring

{{source:samples/UsingWinCOM/test04_create_access_database.ring}}

### test05_insert_and_select.ring

{{source:samples/UsingWinCOM/test05_insert_and_select.ring}}

### test06_parameters.ring

{{source:samples/UsingWinCOM/test06_parameters.ring}}

### test07_recordset_editing.ring

{{source:samples/UsingWinCOM/test07_recordset_editing.ring}}

### test08_getrows_and_schema.ring

{{source:samples/UsingWinCOM/test08_getrows_and_schema.ring}}

### test09_transactions.ring

{{source:samples/UsingWinCOM/test09_transactions.ring}}

### test10_errors.ring

{{source:samples/UsingWinCOM/test10_errors.ring}}

### test11_export_data.ring

{{source:samples/UsingWinCOM/test11_export_data.ring}}

### test12_access_to_excel.ring

{{source:samples/UsingWinCOM/test12_access_to_excel.ring}}

### test13_unit_tests.ring

{{source:samples/UsingWinCOM/test13_unit_tests.ring}}

### test14_wmi.ring

{{source:samples/UsingWinCOM/test14_wmi.ring}}

### test15_byref_and_named_args.ring

{{source:samples/UsingWinCOM/test15_byref_and_named_args.ring}}

### test16_ado_events.ring

{{source:samples/UsingWinCOM/test16_ado_events.ring}}

### test17_excel_events.ring

{{source:samples/UsingWinCOM/test17_excel_events.ring}}

### test18_adox_objects.ring

{{source:samples/UsingWinCOM/test18_adox_objects.ring}}

### test19_access_queries.ring

{{source:samples/UsingWinCOM/test19_access_queries.ring}}

### test20_compact_database.ring

{{source:samples/UsingWinCOM/test20_compact_database.ring}}

### test21_products_gui.ring

{{source:samples/UsingWinCOM/test21_products_gui.ring}}

### test22_excel_2d_arrays.ring

{{source:samples/UsingWinCOM/test22_excel_2d_arrays.ring}}

### test23_word_report.ring

{{source:samples/UsingWinCOM/test23_word_report.ring}}

### test24_msxml.ring

{{source:samples/UsingWinCOM/test24_msxml.ring}}

### test25_com_explorer.ring

{{source:samples/UsingWinCOM/test25_com_explorer.ring}}

### test26_generate_constants.ring

{{source:samples/UsingWinCOM/test26_generate_constants.ring}}

### test27_excel_and_csv_files.ring

{{source:samples/UsingWinCOM/test27_excel_and_csv_files.ring}}

### test28_threads.ring

{{source:samples/UsingWinCOM/test28_threads.ring}}

### test29_wmi_events.ring

{{source:samples/UsingWinCOM/test29_wmi_events.ring}}

### test30_files_in_access.ring

{{source:samples/UsingWinCOM/test30_files_in_access.ring}}

### test31_shell_application.ring

{{source:samples/UsingWinCOM/test31_shell_application.ring}}

