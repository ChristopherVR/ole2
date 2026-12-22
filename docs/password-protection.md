# Password-protected files

DOC, XLS and PPT files that need a password to open can be read, edited and
saved with the password you supply. Nothing here guesses or recovers one.

```ts
import { Ole2PasswordError, parseXls } from '@christophervr/ole2';

let workbook;
try {
  workbook = parseXls(bytes, { password });
} catch (error) {
  if (!(error instanceof Ole2PasswordError)) throw error;
  if (error.code === 'password-required') askForPassword();
  if (error.code === 'wrong-password') askAgain();
}
```

`parseDoc`, `parseXls`, `parsePpt` and `parseOle2` take the same option, and it
has no effect on a file that is not protected. The document is decrypted in
memory, so every reader, editor and `documentProperties` works as usual, and
`getStream` returns decrypted bytes. `document.encryption` tells how the file
was protected.

Without a password, `parseOle2(bytes)` still returns a `CfbDocument` for
container inspection. Its diagnostic has `passwordRequired: true`.
`expect: 'cfb'` always shows the stored, encrypted container.

## Saving

```ts
const document = parseOle2(bytes, { password });

document.serialize();                         // same password and scheme, new salt
document.serialize({ password: 'another' });  // new password
document.serialize({ password: null });       // no protection
document.serialize({ scheme: 'rc4-cryptoapi' }); // same password, stronger scheme
```

A protected document stays protected unless you pass `password: null`. An
unedited one is returned exactly as it was opened. Passing a password also
protects a document that had none. `serialize` does not change the document
itself: the next plain `serialize()` uses the password it was opened with.

For code that works on bytes, `decryptOfficeDocument(bytes, password)` returns
an unprotected file for any reader in this package,
`encryptOfficeDocument(bytes, password, options)` protects one, and
`readOfficeEncryption(bytes)` reports the scheme without a password.

## Schemes

| Scheme | Written by | DOC | XLS | PPT |
| --- | --- | --- | --- | --- |
| `rc4-cryptoapi`, 40 to 128 bits | Office 2002 and later; the only one Office 16 creates | yes | yes | yes |
| `rc4`, 40 bits | older Word and Excel versions | yes | yes | not in the format |
| `xor` | Excel 5.0/95; an option in Excel 2002 and 2003 | yes | yes, also Excel 5.0/95 | not in the format |

These schemes are all weak by current standards. They keep a file readable by
old Office versions; they do not protect sensitive content.

Excel opens workbooks that are only write-protected with a fixed, published
password. Such files open here without a password too, and keep that protection.

## What stays readable in a protected file

The formats leave some parts unencrypted, and Office does the same:

- Document properties, unless the file was protected with property encryption
  (`encryptProperties` in `encryptOfficeDocument`), which is kept when saving.
- VBA projects, toolbars, signatures and custom XML.
- In XLS files, record types and sizes.

Embedded objects and controls of a workbook are written only in encrypted form
under `rc4-cryptoapi`. Excel also leaves a readable copy of embedded objects.

## Limits

- Decrypting and protecting rebuild the container canonically, as described in
  [CFB preservation](./cfb-v4-preservation.md#structural-class-operations).
- A protected PPT holds one save by definition, so saving drops the history of
  earlier edits.
- Word keeps the embedded objects of an encrypted document in its Data stream.
  They are preserved, but `readDocObjects` does not list them. Protecting a
  document that has an `ObjectPool` with an RC4 scheme is refused, because the
  objects would stay readable.
- XOR obfuscation of an Excel 97-2003 workbook with drawings or comments is
  refused: the file validation of Excel 16 rejects such files, however the drawing
  records are encoded, and Excel 16 cannot write one itself. Choose another scheme. This includes a
  protected Excel 95 workbook with notes after `upgradeToBiff8()`, because its
  notes become comments; save it with `{ scheme: 'rc4-cryptoapi' }`.
- XOR passwords have at most 15 characters, and are matched by their low bytes
  or Windows-1252 bytes. Other system code pages are not tried.
- Encrypted Office Open XML packages (DOCX, XLSX, PPTX) are not opened.
