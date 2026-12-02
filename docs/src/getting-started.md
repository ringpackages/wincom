---
title: Getting started
lead: Install the package and make the first COM calls.
---

## Install

Install the package with **RingPM**, the Ring package manager, in one step:

```bash
ringpm install wincom from ringpackages
```

The package includes `ring_wincom.dll` (64-bit) for MS-Windows. COM is available on MS-Windows only.

The Microsoft Access samples need the **Microsoft Access Database Engine** (the ACE OLE DB provider). It's installed with Microsoft Office, or can be installed using the *Microsoft Access Database Engine Redistributable*. Ring 64-bit needs the 64-bit engine. Ring 32-bit can also use the `Microsoft.Jet.OLEDB.4.0` provider (`.mdb` files), which is part of MS-Windows.



## Using the functions

```ring
load "wincom.ring"

oDict = com_createobject("Scripting.Dictionary")

com_invoke(oDict, "Add", "apple", 5)               # Call a method
com_set(oDict, 'Item("orange")', 12)               # Set a property
? com_get(oDict, "Count")                          # 2
? com_get(oDict, 'Item("apple")')                  # 5
? com_get(oDict, "Item", "orange")                 # 12 (Arguments after the name)
? com_invoke(oDict, "Keys")                        # ["apple", "orange"]
```

## Using the COMObject class

```ring
load "wincom.ring"

oShell = new COMObject("WScript.Shell")
? oShell.invoke("ExpandEnvironmentStrings", ["%WINDIR%"])

oDict = new COMObject("Scripting.Dictionary")
oDict {
	invoke("Add", ["one", 1])
	setPropArgs("Item", ["two"], 2)
	? getProp("Count")                             # 2
}
```

## Creating a Microsoft Access database

```ring
load "wincom.ring"

cConnection = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + currentdir() + "\Shop.accdb"

# ADOX.Catalog.Create() creates the file and returns an open ADODB.Connection
oCatalog = com_createobject("ADOX.Catalog")
oConnection = com_invoke(oCatalog, "Create", cConnection)

com_invoke(oConnection, "Execute", "CREATE TABLE Products (ID COUNTER PRIMARY KEY, Name TEXT(50), Price CURRENCY, Added DATETIME)")
com_invoke(oConnection, "Execute", "INSERT INTO Products (Name, Price, Added) VALUES ('Product A', 10.5, #2026-01-05#)")

# Add records using a Recordset
oRecordset = com_createobject("ADODB.Recordset")
com_invoke(oRecordset, "Open", "Products", oConnection, adOpenKeyset, adLockOptimistic, adCmdTable)
com_invoke(oRecordset, "AddNew", ["Name", "Price", "Added"], ["Product B", 25, com_date("2026-02-01")])
com_invoke(oRecordset, "Close")

# Read all the records in one call: aColumns[nField][nRow]
oRecordset = com_invoke(oConnection, "Execute", "SELECT Name, Price, Added FROM Products")
aRows = com_rowsfromcolumns(com_invoke(oRecordset, "GetRows"))
for aRow in aRows
	? aRow[1] + " | " + aRow[2] + " | " + aRow[3]
next
com_invoke(oRecordset, "Close")
com_invoke(oConnection, "Close")
```

Output:

```
Product A | 10.50 | 2026-01-05
Product B | 25 | 2026-02-01
```

## Events

```ring
oEvents = com_connectevents(oConnection)                  # ADODB.Connection events
com_onevent(oEvents, "WillExecute", "onWillExecute()")

func onWillExecute
	aArgs = com_eventargs()                                # [Source, CursorType, LockType, Options, adStatus, ...]
	? "SQL: " + aArgs[1]
	if substr(upper(aArgs[1]), "DROP ")
		com_seteventarg(5, adStatusCancel)                 # Cancel the command
	ok
```

## ByRef and named arguments

```ring
oAffected = com_byref(0)
com_invoke(oConnection, "Execute", "DELETE FROM Products WHERE Quantity = 0", oAffected)
? "Deleted: " + com_byrefvalue(oAffected)

com_invoke(oRecordset, "Open", com_named("Source", "Products"), com_named("ActiveConnection", oConnection),
	   com_named("CursorType", adOpenStatic))
```

## Using parameters

```ring
oCommand = com_createobject("ADODB.Command")
com_setref(oCommand, "ActiveConnection", oConnection)        # Like: Set oCommand.ActiveConnection = oConnection
com_set(oCommand, "CommandText", "SELECT Name FROM Products WHERE Price >= ?")
com_invoke(oCommand, "Parameters.Append",
	com_invoke(oCommand, "CreateParameter", "pPrice", adCurrency, adParamInput, 0, 20))
oRecordset = com_invoke(oCommand, "Execute")
```

