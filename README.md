# CopyAsPicture

An Excel add-in for Windows. Select cells, press **Ctrl+Shift+C**, and the selection is copied to the clipboard as a bitmap. Paste it into WeChat, Feishu, DingTalk, email, PowerPoint, or Word with Ctrl+V.

Plain **Ctrl+C** is not changed.

## Install

1. Download this folder (keep `install.bat` next to `CopyAsPicture.xlam`).
2. Close every Excel window.
3. Double-click `install.bat`.
4. Open Excel, select a range, and press Ctrl+Shift+C.

The add-in is copied to `%APPDATA%\Microsoft\Excel\XLSTART`, so Excel loads it on startup. No macro security change is required.

To remove it, double-click `uninstall.bat`, or delete `%APPDATA%\Microsoft\Excel\XLSTART\CopyAsPicture.xlam`.

## Notes

- Windows desktop Excel only. Excel for Mac and Excel on the web are not supported.
- The picture is a screen bitmap at about 96 DPI. It looks soft if you scale it up. For a sharp picture in PowerPoint, use Excel's own Copy, then Paste as Picture.
- If Ctrl+Shift+C does nothing, reopen Excel and check whether another add-in (for example think-cell) uses the same shortcut.
- Files downloaded from the internet may be blocked. `install.bat` runs `Unblock-File` on the add-in. If Excel still opens it in Protected View, choose Enable Editing.

## Source

Readable VBA is in `src/`:

- `modCopyAsPicture.bas` copies the selection with `Range.CopyPicture`
- `ThisWorkbook.cls` binds Ctrl+Shift+C on open and unbinds it on close

`CopyAsPicture.xlam` is the add-in built from that source.

## License

[MIT](LICENSE)
