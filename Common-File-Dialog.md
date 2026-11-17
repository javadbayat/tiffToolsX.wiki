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

Doing so causes the module to automatically predefine all the relevant Win32 constants in your script code, that is, for example, you will be able to use the constant `FOS_PICKFOLDERS` in your script code without having to explicitly define it with `var FOS_PICKFOLDERS = 0x20;`. These constants include:

* [_FILEOPENDIALOGOPTIONS](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-_fileopendialogoptions)
* [FDAP](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fdap)
* [FDE_OVERWRITE_RESPONSE](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fde_overwrite_response)
* [FDE_SHAREVIOLATION_RESPONSE](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-fde_shareviolation_response)

# Usage
