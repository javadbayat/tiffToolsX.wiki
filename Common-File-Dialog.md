This module provides a wrapper for the Win32 [Common File Dialogs](https://learn.microsoft.com/en-us/windows/win32/shell/common-file-dialog). It is designed specifically for use in [JScript](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/hbxc2t98(v=vs.84)) scripts, not in [VBScript](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/t0aew7h6(v=vs.84)) or other languages.

# Loading the module
First, you should use the `LoadStation` function to load the module and get the **Station object**, [as described in the Active Station documentation](https://github.com/javadbayat/ActiveStation/blob/main/docs/writing-client-script.md). For example:

```js
var station = LoadStation("CommonFileDialog.dll");
```

Then, you should set the `ScriptRoot` property of the **Station** object to the top-level object of your script, which can be obtained using the `this` keyword, as shown below:

```js
station.ScriptRoot = this;
```

Doing so causes the module to automatically predefine all the relevant Win32 constants in your script code, that is, for example, you will be able to use the constant `FOS_PICKFOLDERS` in your script code without having to explicitly define it using `var FOS_PICKFOLDERS = 0x20;`. These constants include:

* [_FILEOPENDIALOGOPTIONS](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-_fileopendialogoptions)
* [FDAP](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fdap)
* [FDE_OVERWRITE_RESPONSE](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fde_overwrite_response)
* [FDE_SHAREVIOLATION_RESPONSE](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fde_shareviolation_response)

# Usage
Apart from `ScriptRoot`, the **Station** object has three other members: `ConsoleWindow`, `NewFileSaveDialog`, and `NewFileOpenDialog`.

The `ConsoleWindow` property of the **Station** object retrieves the window handle used by the console associated with the current process. This is useful in cases where you want the console window to be the parent window of your common file dialogs. If the current process has no console, this property returns zero.

The latter two methods, `NewFileSaveDialog` and `NewFileOpenDialog`, create and return a `FileSaveDialog` object and a `FileOpenDialog` object, respectively. The properties and methods of these two objects are listed below along with their syntax. Almost all of them behave similar to the methods of the [IFileDialog](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nn-shobjidl_core-ifiledialog), [IFileDialog2](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl/nn-shobjidl-ifiledialog2), [IFileOpenDialog](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nn-shobjidl_core-ifileopendialog), and [IFileSaveDialog](https://learn.microsoft.com/en-us/windows/desktop/api/Shobjidl_core/nn-shobjidl_core-ifilesavedialog) interfaces.

* Method **Show**( **hwndParent** As LongPtr = **0** ) As Boolean; Default Member
* Method **Close**( **pretend** As Boolean = **False** )
* Property **HWND** As LongPtr; Read-only
* Property **Options** As Unsigned Long
* Property **Filter** As String; Write-only
* Property **FilterIndex** As Unsigned Integer
* Property **DefaultFolder** As String; Write-only
* Property **Folder** As String
* Property **SaveAsItem** As String; Write-only
* Method **AddPlace**( **folderPath** As String, **where** As Long )
* Property **ClientGUID** As String; Write-only
* Method **ClearClientData**()
* Property **Result** As String; Read-only
* Property **Results** As [Array Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/k4h76zbx(v=vs.84)); Read-only
* Property **CurrentSelection** As String; Read-only
* Property **SelectedItems** As [Array Object](https://learn.microsoft.com/en-us/previous-versions/windows/internet-explorer/ie-developer/scripting-articles/k4h76zbx(v=vs.84)); Read-only
* Property **FileName** As String
* Property **FileNameLabel** As String; Write-only
* Property **OKButtonLabel** As String; Write-only
* Property **CancelButtonLabel** As String; Write-only
* Property **DefaultExtension** As String; Write-only
* Property **Title** As String; Write-only
* Property **NavigationRoot** As String; Write-only
* Method **Advise**( **eventSink** As Object ) As Unsigned Long
* Method **Unadvise**( **cookie** As Unsigned Long )

> [!NOTE]
> The **HWND** property was designed to retrieve the window handle of the dialog itself through the use of [`IOleWindow::GetWindow`](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-iolewindow-getwindow) method. But unfortunately, due to a weird bug in the module, this property currently doesn't work and generates a run-time error. If you could find out how to fix the problem, then you're welcome to modify the module source code and submit a pull request.