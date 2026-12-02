---
title: Functions and classes
lead: Every com_*() function, the COMObject and COMEvents classes, the conversion of values and the constants.
---


## Creating and Getting Objects

| Function | Description |
|----------|-------------|
| `com_createobject(cProgID, [cServer])` | Create a COM object (like `CreateObject()` in Visual Basic). `cProgID` is a ProgID (`"ADODB.Connection"`) or a CLSID (`"{EE09B103-97E0-11CF-978F-00A02463E06F}"`). `cServer` is the computer name to create the object on another computer (DCOM): the class must be registered on this computer too (or use the CLSID), and it must be an out-of-process server (see [Using COM Objects on Other Computers](threads-dcom.html#using-com-objects-on-other-computers-dcom)) |
| `com_getobject(cName)` | Get an object using a moniker (like `GetObject()`): `"winmgmts:"`, `"winmgmts:root\cimv2"`, a file name (`"C:\Data\Book.xlsx"`), ... |
| `com_getactiveobject(cProgID)` | Get the running instance of an application (for example `"Excel.Application"`) |
| `com_progidexists(cProgID)` | Return `1` if the ProgID (or the CLSID) is registered |
| `com_init()` | Initialize COM in the current thread (Single-Threaded Apartment); called automatically by the other functions; return `1` on success |

## Properties and Methods

| Function | Description |
|----------|-------------|
| `com_get(oObject, cPath, [Arguments...])` | Get a property value (or call a method that returns a value) |
| `com_set(oObject, cPath, [Arguments...], vValue)` | Set a property value. If the value is a COM object and the property doesn't support it, `com_setref()` is used |
| `com_setref(oObject, cPath, [Arguments...], oValue)` | Set a property to a COM object (like `Set oObject.Property = oValue` in Visual Basic) |
| `com_invoke(oObject, cPath, [Arguments...])` | Call a method; return the result (or `""`) |
| `com_dispatch(oObject, cPath, nMode, aArguments)` | Like the functions above, but the arguments are a Ring list. `nMode` is `COM_GET`, `COM_INVOKE`, `COM_SET` or `COM_SETREF` (for `COM_SET` the value is the last item) |
| `com_items(oObject)` | Return a list of the items of a collection (using `_NewEnum`, like `For Each` in Visual Basic) |

`cPath` is a member name, or a path of members separated by dots. Each member can have arguments (numbers, or strings between `"` or `'`; write a quote two times inside a string):

```ring
com_get(oRecordset, "Fields.Count")
com_get(oRecordset, 'Fields("Name").Value')
com_get(oRecordset, "Fields(0).Name")
com_set(oSheet, "Cells(2, 3).Value", 100)
com_get(oFSO, 'GetFolder("C:\Windows").Files.Count')
com_get(oDict, "Item('it''s')")
```

The arguments after `cPath` are added after the arguments written in the last member: `com_get(oDict, "Item", cKey)` is the same as `com_get(oDict, 'Item("key")')`. The empty name is the default member (`DISPID_VALUE`). Member names are not case sensitive.

## ByRef and Named Arguments

| Function | Description |
|----------|-------------|
| `com_byref(vValue)` | Create an argument passed by reference (`VT_BYREF`). The member can change the value |
| `com_byrefvalue(oByRef)` | Return the current value of the argument (after calling the member) |
| `com_named(cName, vValue)` | Create a named argument. Named arguments come after the other arguments, can be in any order, and can't be used with `com_set()`/`com_setref()` or inside lists |

## Events

| Function | Description |
|----------|-------------|
| `com_connectevents(oObject, [cInterface])` | Connect to the events of the object; return the events object (C pointer). `cInterface` is the name of the events interface (like `"ConnectionEvents"`, `"WorkbookEvents"`) or its IID (`"{...}"`). Without it the default events interface is used |
| `com_onevent(oEvents, cEvent, cCode)` | Run the Ring code `cCode` when the event happens. `cEvent` is the event name (not case sensitive) or `"*"` for all the events. `""` code removes the handler |
| `com_eventnames(oEvents)` | Return the names of the events |
| `com_disconnectevents(oEvents)` | Stop receiving the events (also done by the Ring garbage collector and `com_release()`) |
| `com_eventname()` | In the handler: the name of the current event |
| `com_eventargs()` | In the handler: the list of the event arguments |
| `com_seteventarg(nIndex, vValue)` | In the handler: change a ByRef argument (`nIndex` starts from 1), like `adStatus` in ADO events or `Cancel` in Excel events |
| `com_seteventresult(vValue)` | In the handler: the return value of the event (few events use it) |
| `com_processmessages([nMilliseconds])` | Process the Windows messages (like `DoEvents` in Visual Basic), and wait `nMilliseconds` (default: `0`). Return the number of processed messages |

Events from in-process objects (like ADO) happen while we call their methods. Events from other programs (like Excel) happen while we call their methods, while `com_processmessages()` runs, or in the event loop of a GUI library (like RingQt). The handler runs inside `try/catch`: if it raises an error, the error is raised again by the `com_*()` function that was running when the event happened (`Error, WinCOM: Event <Name> : <Error>`). This is usually the function that caused the event, but events from other programs can also arrive while any `com_*()` function waits for another program. If the event didn't happen during a `com_*()` function (for example in the event loop of RingQt), the error is printed and the program continues.

## Objects

| Function | Description |
|----------|-------------|
| `com_isobject(vValue)` | Return `1` if the value is a COM object (not released) |
| `com_release(oObject)` | Release the COM object now (or the value created by `com_variant()`, `com_byref()`, `com_named()`, `com_connectevents()`). All the copies of the variable can't be used after that. The Ring garbage collector releases the objects automatically |
| `com_typename(oObject)` | Return the interface name (like `_Connection`, `_Recordset`, `IDictionary`), or `""` |
| `com_members(oObject)` | Return a list of the members: `[cName, cKind, nParameters, cDescription, aParameterNames]`, `cKind` is `"method"`, `"get"`, `"put"`, `"putref"` or `"property"`. The description is `""` if the type library doesn't have it |
| `com_issame(oObject1, oObject2)` | Return `1` if the two values are the same COM object (COM identity) |
| `com_constants(vSource)` | Return the constants of a type library: `[cEnumeration, cName, vValue]`. `vSource` is a COM object (its type library) or a type library file name (like `"msado15.dll"`) |
| `com_refcount(oObject)` | Return the reference count of the COM object (used by the unit tests) |

## Values

| Function | Description |
|----------|-------------|
| `com_null()` | Null (for example to store Null in a database field) |
| `com_empty()` | Empty |
| `com_missing()` | Missing optional parameter: skip a parameter and pass the next one, like `oRecordset.GetRows(adGetRowsRest, , aFields)` |
| `com_bool(lValue)` | Boolean (`0` is False, other numbers are True) |
| `com_date(cDate)` | Date: `"YYYY-MM-DD"`, `"YYYY-MM-DD HH:MM"`, `"YYYY-MM-DD HH:MM:SS"` or `"YYYY-MM-DDTHH:MM:SS"`. Other formats are converted by COM (using the regional settings) |
| `com_currency(nValue)` | Currency (four digits after the decimal point) |
| `com_double(nValue)` | Double (numbers without fractions are passed as Long by default) |
| `com_bytes(cData)` | Binary data (byte array) from a Ring string |
| `com_variant(nVarType, vValue)` | Convert the value to the `VARIANT` type `nVarType` (`VT_I2`, `VT_I4`, `VT_R4`, `VT_R8`, `VT_CY`, `VT_DATE`, `VT_BSTR`, `VT_BOOL`, `VT_DECIMAL`, ...). Strings are converted using the invariant locale (the decimal separator is `.`). For `VT_ERROR` the value is a 32-bit error code, signed or unsigned (like `com_lasthresult()`). For typed arrays use `VT_ARRAY + nType` with a list: `com_variant(VT_ARRAY + VT_BSTR, ["a", "b"])` (each item is converted to the type) |
| `com_lasttype()` | Return the `VARIANT` type of the last value returned by `com_get()`, `com_invoke()` or `com_dispatch()` |
| `com_wasnull()` | Return `1` if the last value was Null |
| `com_lasthresult()` | Return the `HRESULT` code of the last call (`0` is `S_OK`), as an unsigned number (`upper(hex(com_lasthresult()))` gives `"80040E14"`) |
| `com_matrix(aRows)` | Two dimensions array from a list of rows (`[[1, 2], [3, 4]]`), like `Range.Value` in Microsoft Excel (`aRows[nRow][nColumn]`). Short rows are completed using Empty values. Arrays returned by COM objects with two dimensions are lists of rows too |
| `com_rowsfromcolumns(aColumns)` | Convert the output of `Recordset.GetRows()` (`aColumns[nField][nRow]`) to a list of records (`aRows[nRow][nField]`) |
| `com_version()` | Return the package version (`"1.0.0"`) |

## Type Conversion

| Ring | COM (`VARIANT`) |
|------|-----------------|
| Number | `VT_I4` for numbers without fractions in the range of Long, else `VT_R8` |
| String (UTF-8) | `VT_BSTR` (UTF-16). Strings that are not valid UTF-8 are read in the ANSI code page |
| List | `SAFEARRAY` of `VARIANT` (nested lists become arrays inside arrays) |
| COM object | `VT_DISPATCH` |
| `com_null()`, `com_bool()`, `com_date()`, ... | The `VARIANT` created by the function |

| COM (`VARIANT`) | Ring |
|-----------------|------|
| All the number types, `VT_CY`, `VT_DECIMAL` | Number |
| `VT_BOOL` | `1` or `0` |
| `VT_BSTR` | String (UTF-8) |
| `VT_DATE` | String: `"YYYY-MM-DD"` (time is 00:00:00) or `"YYYY-MM-DD HH:MM:SS"` |
| `VT_NULL`, `VT_EMPTY` | `""` (use `com_wasnull()` or `com_lasttype()`) |
| `VT_DISPATCH` | COM object (C pointer, type `COMObject`), `""` for Nothing |
| `VT_UNKNOWN` | COM object if it supports `IDispatch`, else C pointer (type `COMUnknown`) that can be passed to methods |
| Byte array (`VT_ARRAY + VT_UI1`) | String (binary data) |
| Other arrays | List (arrays with many dimensions become nested lists: `aList[nDim1][nDim2]`) |
| `VT_ERROR` | Number (the error code) |

## The COMObject Class

| Method | Description |
|--------|-------------|
| `new COMObject(vValue)` | Create the object: `vValue` is a ProgID, a CLSID or a COM object (C pointer) |
| `getProp(cPath)` | Get a property value |
| `getPropArgs(cPath, aArgs)` | Get a property that has arguments |
| `setProp(cPath, vValue)` | Set a property value |
| `setPropArgs(cPath, aArgs, vValue)` | Set a property that has arguments |
| `setPropRef(cPath, oValue)` | Set a property to a COM object |
| `invoke(cMethod, aArgs)` | Call a method (`aArgs` is a list) |
| `items()` | The items of a collection |
| `typeName()`, `members()` | Like `com_typename()` and `com_members()` |
| `events()` | Return a `COMEvents` object for the default events interface |
| `isSame(oOther)` | Like `com_issame()` |
| `pointer()` | The COM object (C pointer) used by the `com_*()` functions |
| `isValid()` | Return `1` if the object can be used |
| `release()` | Release the COM object now |

The methods return COM objects as `COMObject` objects, and the arguments can be `COMObject` objects, `com_byref()` and `com_named()` values. The setters return `self`.

## The COMEvents Class

| Method | Description |
|--------|-------------|
| `new COMEvents(vValue)` | Connect to the events: `vValue` is a COM object (C pointer or `COMObject`), or `[oObject, cInterface]` |
| `onEvent(cEvent, cCode)` | Like `com_onevent()`, returns `self` |
| `names()` | The names of the events |
| `disconnect()` | Stop receiving the events |
| `pointer()` | The events object (C pointer) used by the `com_*()` functions |

```ring
oEvents = new COMEvents([oWorkbook, "WorkbookEvents"])
oEvents.onEvent("BeforeClose", "? 'Closing'")
```

## Constants

| Constants | Description |
|-----------|-------------|
| `COM_GET`, `COM_INVOKE`, `COM_SET`, `COM_SETREF` | Modes of `com_dispatch()` |
| `VT_EMPTY`, `VT_NULL`, `VT_I2`, `VT_I4`, `VT_R4`, `VT_R8`, `VT_CY`, `VT_DATE`, `VT_BSTR`, `VT_DISPATCH`, `VT_ERROR`, `VT_BOOL`, `VT_VARIANT`, `VT_UNKNOWN`, `VT_DECIMAL`, `VT_I1`, `VT_UI1`, `VT_UI2`, `VT_UI4`, `VT_I8`, `VT_UI8`, `VT_INT`, `VT_UINT`, `VT_ARRAY` | `VARIANT` types |
| `adOpenForwardOnly`, `adOpenKeyset`, `adOpenDynamic`, `adOpenStatic` | ADO cursor types |
| `adLockReadOnly`, `adLockPessimistic`, `adLockOptimistic`, `adLockBatchOptimistic` | ADO lock types |
| `adUseServer`, `adUseClient` | ADO cursor location |
| `adCmdText`, `adCmdTable`, `adCmdStoredProc`, `adCmdUnknown`, `adCmdTableDirect`, `adExecuteNoRecords` | ADO command types and options |
| `adInteger`, `adDouble`, `adCurrency`, `adDate`, `adBoolean`, `adVarWChar`, `adLongVarWChar`, `adLongVarBinary`, ... | ADO data types |
| `adParamInput`, `adParamOutput`, `adParamInputOutput`, `adParamReturnValue` | ADO parameter directions |
| `adStateClosed`, `adStateOpen`, ... | ADO object states |
| `adStatusOK`, `adStatusErrorsOccurred`, `adStatusCantDeny`, `adStatusCancel`, `adStatusUnwantedEvent` | ADO events status (`adStatus` argument) |
| `adSchemaTables`, `adSchemaColumns`, `adSchemaIndexes`, `adSchemaPrimaryKeys` | `Connection.OpenSchema()` |
| `adAffectCurrent`, `adSearchForward`, `adGetRowsRest`, `adPersistXML`, `adSaveCreateOverWrite`, `adTypeBinary`, `adTypeText`, ... | Other ADO constants |
| `adKeyPrimary`, `adKeyForeign`, `adKeyUnique`, `adColNullable` | ADOX constants |

See `globals.ring` for the full list.

