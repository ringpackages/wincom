---
title: From VBScript and Visual Basic
lead: The same code in VBScript or Visual Basic, and in Ring.
---


Most COM examples on the web are written in VBScript, VBA or Visual Basic. This table shows the same code using WinCOM:

| VBScript / Visual Basic | Ring (WinCOM) |
|-------------------------|---------------|
| `Set o = CreateObject("ADODB.Connection")` | `o = com_createobject("ADODB.Connection")` |
| `Set o = GetObject("winmgmts:")` | `o = com_getobject("winmgmts:")` |
| `x = o.Property` | `x = com_get(o, "Property")` |
| `x = o.Item("key")` | `x = com_get(o, 'Item("key")')` or `com_get(o, "Item", "key")` |
| `x = rs.Fields("Name").Value` | `x = com_get(rs, 'Fields("Name").Value')` |
| `o.Property = 5` | `com_set(o, "Property", 5)` |
| `Set cmd.ActiveConnection = conn` | `com_setref(cmd, "ActiveConnection", conn)` |
| `o.Method 1, "a"` | `com_invoke(o, "Method", 1, "a")` |
| `x = o.Method(1, "a")` | `x = com_invoke(o, "Method", 1, "a")` |
| `o.Method , , 3` (skipped arguments) | `com_invoke(o, "Method", com_missing(), com_missing(), 3)` |
| `o.Method Name:="x"` | `com_invoke(o, "Method", com_named("Name", "x"))` |
| `For Each x In o.Items ... Next` | `aItems = com_items(com_get(o, "Items"))` then `for x in aItems ... next` |
| `True`, `False` | `com_bool(1)`, `com_bool(0)` |
| `Null` | `com_null()` |
| `#2026-01-05#` (date) | `com_date("2026-01-05")` |
| `If IsNull(x) Then` | `x = com_get(...)` then `if com_wasnull()` |
| `Set o = Nothing` | `com_release(o)` (or let the garbage collector release it) |
| `On Error Resume Next` / `Err.Description` | `try ... catch ... done` / `cCatchError` |
| `Dim WithEvents o` ... `Sub o_Event(...)` | `oEvents = com_connectevents(o)` then `com_onevent(oEvents, "Event", "handler()")` |
| `DoEvents` | `com_processmessages()` |
| Constants like `adOpenStatic` | Defined in `globals.ring` (ADO), or read using `com_constants()` |

Each call costs less than 1 microsecond for in-process objects (like `Scripting.Dictionary` and ADO), including the path.

