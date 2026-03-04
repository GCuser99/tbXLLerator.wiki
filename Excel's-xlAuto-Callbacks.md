# Excel's xlAuto Callbacks

Excel communicates with your XLL through a set of well-known callback functions that follow the `xlAuto*` naming convention. When Excel needs to load, unload, or interact with your add-in, it calls these entry points in a defined sequence. The tbXLLerator framework implements all of them in the `AutoCallbacks` module.

This page describes each callback, when Excel calls it, what it expects in return, and how the framework uses it.

---

## Callback Lifecycle

The callbacks fire in this order during the add-in's lifetime:

```
Excel loads XLL
    │
    ├── xlAutoOpen          (always first — register UDFs here)
    ├── xlAutoAdd           (only if user added via Add-in Manager)
    │
    ▼
Excel requests add-in info
    │
    ├── xlAddInManagerInfo12 (display name for Add-in Manager dialog)
    │
    ▼
Normal operation
    │
    ├── Your UDF functions   (called during recalculation)
    ├── xlAutoFree12         (called when Excel is done with a UDF result)
    ├── xlAutoRegister12     (called if lazy registration is used)
    │
    ▼
Excel unloads XLL
    │
    ├── xlAutoRemove         (only if user removed via Add-in Manager)
    └── xlAutoClose          (always last — unregister UDFs here)
```

---

## xlAutoOpen

**When called:** Every time the XLL is loaded — both on Excel startup (if the add-in was previously enabled) and when the user adds it via the Add-in Manager.

**Purpose:** This is your main initialization point. Register all UDFs here.

**Return value:** `Long` — return `1` for success, `0` for failure.

**Framework usage:** The framework registers every UDF by creating `UDF` objects, setting their properties, calling `.Register`, and storing them in a module-level `udfs` collection for later cleanup.

```vba
Private udfs As New Collection

[DllExport]
Public Function xlAutoOpen() As Long
    Dim udf As UDF
    Set udf = New UDF
    With udf
        .ProcName = "TBXLL_Multiply"
        .FuncText = "TBXLL_Multiply"
        .Category = "My Add-In"
        .FuncHelp = "Multiplies two numbers"
        .ThreadSafe = True
        .AddArgument Name:="Num1", Help:="First number"
        .AddArgument Name:="Num2", Help:="Second number"
        .Register
    End With
    udfs.Add udf

    ' ... register more UDFs ...

    xlAutoOpen = 1
End Function
```

**Notes:**
- `xlAutoOpen` is always called before `xlAutoAdd`.
- If this function returns `0`, Excel treats the load as failed and may unload the XLL.
- All UDF registrations should happen here, not in `xlAutoAdd`.

---

## xlAutoClose

**When called:** When the XLL is unloaded — both when Excel closes and when the user removes the add-in via the Add-in Manager. It is called after `xlAutoRemove` (if applicable).

**Purpose:** Unregister all UDFs and perform any cleanup.

**Return value:** `Long` — return `1` for success.

**Framework usage:** Iterates the `udfs` collection and calls `.UnRegister` on each UDF.

```vba
[DllExport]
Public Function xlAutoClose() As Long
    Dim udf As UDF
    For Each udf In udfs
        udf.UnRegister
    Next udf
    xlAutoClose = 1
End Function
```

**Notes:**
- Failing to unregister UDFs can leave ghost function names in Excel's autocomplete until the session ends.
- The `UDF.UnRegister` method handles an Excel quirk where visible UDFs must be re-registered as hidden before they can be fully removed.

---

## xlAutoAdd

**When called:** Only when the user explicitly adds the XLL via the Add-in Manager dialog (**File → Options → Add-ins → Go → Browse**). It is NOT called when Excel loads a previously enabled add-in on startup.

**Purpose:** Actions specific to the user explicitly installing the add-in — such as showing a welcome message or performing first-run configuration.

**Return value:** `Long` — return `1` for success.

**Framework usage:** No-op. All initialization is handled in `xlAutoOpen`, which is always called first regardless of how the XLL was loaded.

```vba
[DllExport]
Public Function xlAutoAdd() As Long
    ' Nothing to do — all initialization is handled in xlAutoOpen
    ' Could be used to show a welcome message or first-run configuration
    Return 1
End Function
```

**Notes:**
- `xlAutoOpen` is always called before `xlAutoAdd`, so you should never need to duplicate registration logic here.
- This is the right place for one-time setup actions that should only happen when the user consciously installs the add-in, not on every Excel launch.

---

## xlAutoRemove

**When called:** Only when the user explicitly removes the XLL via the Add-in Manager dialog (unchecking it and clicking OK). It is NOT called when Excel closes normally.

**Purpose:** Actions specific to the user explicitly uninstalling the add-in — such as displaying a goodbye message, writing state to the registry, or cleaning up configuration files.

**Return value:** `Long` — return `1` for success.

**Framework usage:** No-op. All cleanup is handled in `xlAutoClose`, which is always called after `xlAutoRemove`.

```vba
[DllExport]
Public Function xlAutoRemove() As Long
    ' Nothing to do — cleanup is handled in xlAutoClose
    ' Could be used to display a message or write to the registry
    xlAutoRemove = 1
End Function
```

**Notes:**
- `xlAutoClose` is always called after `xlAutoRemove`, so UDF unregistration belongs in `xlAutoClose`, not here.
- This is the right place for cleanup that should only happen on explicit removal — for example, deleting a configuration file that you want to survive normal Excel restarts.

---

## xlAutoFree12

**When called:** After Excel has finished reading a UDF result that had the `xlbitDLLFree` flag set. Every result returned via `AllocResultToCaller` has this flag, so Excel calls `xlAutoFree12` once per UDF return value.

**Purpose:** Free the heap memory that was allocated by `AllocResultToCaller`, including any inner allocations (string buffers, array element blocks).

**Return value:** None (`Sub`).

**Parameter:** `ByVal pResult As LongPtr` — pointer to the heap-allocated `XLOPER12` that your UDF returned.

**Framework usage:** Reads the `xltype` of the result and frees inner allocations before freeing the outer struct:

```vba
[DllExport]
Public Sub xlAutoFree12(ByVal pResult As LongPtr)
    If pResult = 0 Then Exit Sub

    Dim xltype As Long
    CopyMemory xltype, ByVal (pResult + 24), 4
    xltype = xltype And &H0FFF

    Select Case xltype
        Case xltypeStr
            ' Free the string buffer at offset 0
            Dim lpStr As LongPtr
            CopyMemory lpStr, ByVal pResult, LenB(Of LongPtr)
            If lpStr <> 0 Then GlobalFree lpStr

        Case xltypeMulti
            ' Free each string element, then the element array
            Dim lpArray As LongPtr
            CopyMemory lpArray, ByVal pResult, LenB(Of LongPtr)
            If lpArray <> 0 Then
                ' ... iterate elements, free string buffers ...
                GlobalFree lpArray
            End If

        Case xltypeRef
            ' Free the XLMREF12 allocation
            Dim lpMref As LongPtr
            CopyMemory lpMref, ByVal pResult, LenB(Of LongPtr)
            If lpMref <> 0 Then GlobalFree lpMref
    End Select

    ' Free the XLOPER12 struct itself
    GlobalFree pResult
End Sub
```

**Notes:**
- This is the counterpart to `AllocResultToCaller`. Every `GlobalAlloc` in the return path has a corresponding `GlobalFree` here.
- Excel calls this on its own schedule — you don't control when it fires, only what it does.
- For `xltypeNum`, `xltypeBool`, `xltypeInt`, `xltypeErr`, and `xltypeNil`, there are no inner allocations — only the outer struct is freed.
- See [[Memory Management]] for the full ownership model.

---

## xlAddInManagerInfo12

**When called:** When Excel needs the display name of the add-in for the Add-in Manager dialog. This is typically called during load, and again if the user opens the Add-in Manager.

**Purpose:** Return a human-readable name for the add-in.

**Parameter:** `xAction As XLOPER12` — an `XLOPER12` containing an integer that tells your function what Excel is asking for. The only defined action code is `1`, meaning "return the long name." Microsoft reserved the possibility of other action codes, but none have ever been defined.

**Return value:** `LongPtr` — pointer to a `Static XLOPER12` containing either the name string (if `xAction = 1`) or `xlerrValue` (for any other action code).

**Framework usage:**

```vba
[DllExport]
Public Function xlAddInManagerInfo12(xAction As XLOPER12) As LongPtr
    Static xInfo(0) As XLOPER12, xIntAction(0) As XLOPER12
    Dim xTmp(1) As XLOPER12

    ' Coerce xAction to an integer
    xTmp(0) = xAction
    xTmp(1) = GetXLInt12(xltypeInt)
    Excel12v(xlCoerce, xIntAction(0), 2, xTmp)

    Dim w As Long
    CopyMemory w, xIntAction(0).val(0), LenB(w)

    If w = 1 Then
        ' Action 1: return the add-in display name
        xInfo(0) = GetXLString12(addinLongName)
    Else
        ' Unknown action: return an error
        xInfo(0).xltype = xltypeErr
        CopyMemory xInfo(0).val(0), xlerrValue, LenB(Of Long)
    End If

    Return VarPtr(xInfo(0))
End Function
```

**Notes:**
- The result uses `Static` storage because this is not a UDF — it's a simple info callback that isn't subject to multithreaded recalculation, and the result must persist after the function returns.
- The `addinLongName` constant (e.g., `"tbXLLerator Add-in v0.2"`) is defined in the `Helpers` module.
- The string returned here is what appears in the Add-in Manager's list of loaded add-ins.

---

## xlAutoRegister12

**When called:** Only when `xlfRegister` is called with the type-text argument missing (the second element of the registration array). This enables a "lazy registration" pattern where `xlAutoOpen` registers function names without type information, and Excel calls `xlAutoRegister12` later to get the full details on demand.

**Purpose:** Provide the full registration for a function that was initially registered without type-text.

**Return value:** `LongPtr` — pointer to an `XLOPER12`. Return the registration ID on success, or `xlerrValue` if the function name isn't recognized.

**Framework usage:** Not implemented — tbXLLerator fully registers all UDFs in `xlAutoOpen`, so this callback is never triggered. The framework provides a stub that returns `xlerrValue`:

```vba
[DllExport]
Public Function xlAutoRegister12(ByRef pxName As XLOPER12) As LongPtr
    ' Not implemented — all UDFs are fully registered in xlAutoOpen.
    ' Return xlerrValue so Excel knows we couldn't handle it.
    Static xResult As XLOPER12
    xResult = GetXLErr12(xlerrValue)
    Return VarPtr(xResult)
End Function
```

**Notes:**
- Lazy registration is an optimization for XLLs with very large numbers of functions, deferring the cost of full registration until a function is actually used. For typical add-ins, full registration in `xlAutoOpen` is simpler and sufficient.
- If you wanted to implement lazy registration, you would look up `pxName` in your UDF collection and call `.Register` on the matching UDF, then return the registration ID.

---

## Summary Table

| Callback | When called | Required? | Return | Key responsibility |
|----------|------------|-----------|--------|--------------------|
| `xlAutoOpen` | Every load | Yes | `Long` (1) | Register all UDFs |
| `xlAutoClose` | Every unload | Recommended | `Long` (1) | Unregister all UDFs |
| `xlAutoAdd` | User adds via Manager | Optional | `Long` (1) | First-run actions |
| `xlAutoRemove` | User removes via Manager | Optional | `Long` (1) | Explicit-removal actions |
| `xlAutoFree12` | After Excel reads UDF result | Yes | None | Free heap memory |
| `xlAddInManagerInfo12` | Excel needs display name | Recommended | `LongPtr` | Return add-in name |
| `xlAutoRegister12` | Lazy registration request | Optional | `LongPtr` | Provide deferred registration |

---

## Next Steps

- [[Memory Management]] — how `xlAutoFree12` fits into the allocation model
- [[UDF Registration]] — what happens inside `xlAutoOpen`
- [[XLL Fundamentals]] — the full callback lifecycle in context
