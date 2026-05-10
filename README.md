# TestRibbonVisible

A minimal Excel-DNA add-in for testing Ribbon `getVisible` callbacks and full-ribbon invalidation.

The add-in deliberately keeps the Excel surface tiny:

- one worksheet function, `TestRibbonVisible.Echo`, used only to confirm the add-in loaded
- one custom Ribbon tab, `Ribbon Visible Test`
- one always-visible `Login` group with a `Login` button
- one `User` group hidden by default through a `getVisible` callback

## Ribbon visibility flow

The `User` group has `getVisible="GetLoggedInGroupVisible"`. When Excel asks for visibility, the callback returns `false` until a user name has been entered.

Clicking `Login` prompts for a user name. If a non-empty name is supplied, the add-in stores it and calls:

```csharp
_ribbon?.Invalidate();
```

That invalidates the whole Ribbon. Excel then re-queries callbacks, including `GetLoggedInGroupVisible`. Since the stored user name is now non-empty, the callback returns `true` and the `User` group becomes visible. The group contains a label showing the name and a `Hello` button.

This project is intended specifically to verify that the visible/invisible story behaves correctly when Ribbon state changes after load.

## Build

```powershell
dotnet build
```

The packed 64-bit add-in is produced at:

```text
bin\Debug\net48\publish\TestRibbonVisible-AddIn64-packed.xll
```

Load it in 64-bit Excel:

```powershell
start bin\Debug\net48\publish\TestRibbonVisible-AddIn64-packed.xll
```

If a rebuild fails because the packed `.xll` cannot be deleted, close Excel first. Excel locks the loaded `.xll` file.

## License

MIT
