---
title: Error messages
lead: The errors that WinCOM raises and when.
---


COM errors are raised as Ring errors (they can be caught using `try/catch`):

```
Error, WinCOM: <Member> : <Source> : <Description> (<HRESULT>)
```

For example:

```
Error, WinCOM: Execute : Microsoft Access Database Engine : The Microsoft Access database engine cannot find the input table or query 'NoSuchTable'. Make sure it exists and that its name is spelled correctly (0x80040E37)
Error, WinCOM: NoSuchProperty : Unknown name (0x80020006)
Error, WinCOM: NoSuch.Object : Invalid class string (0x800401F3)
```

| Error | When |
|-------|------|
| `Error, WinCOM: The first parameter must be a COM object` | The object is not a COM object, or it was released |
| `Error, WinCOM: Bad member name or path: ...` | The path is not valid (for example a missing `)` or quote) |
| `Error, WinCOM: <Member> : The value is not a COM object (path: ...)` | A member in the middle of the path doesn't return an object |
| `Error, WinCOM: Ring objects can't be passed to COM (...)` | A Ring object was passed to a `com_*()` function (pass `oObject.pointer()`, or use the `COMObject` methods) |
| `Error, WinCOM: Event <Name> : <Error>` | An error in an event handler (raised by the function that caused the event) |
| `Error, WinCOM: The value is missing` | `com_set()`, `com_setref()` or `com_dispatch()` (`COM_SET`, `COM_SETREF`) without the value after the path |
| `Error, WinCOM: Named arguments (com_named()) must be after the other arguments` | A named argument is before a positional argument |
| `Error, WinCOM: There is no active event (...)` | `com_eventargs()`, `com_eventname()`, `com_seteventarg()` or `com_seteventresult()` is used outside an event handler |
| `Error, WinCOM: The COM technology is available on MS-Windows only` | `load "wincom.ring"` on another platform |

