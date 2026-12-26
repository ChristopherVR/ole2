# Password-protected files

DOC, XLS and PPT files that need a password to open can be read, edited and
saved with the password you supply. Encrypted DOCX, XLSX and PPTX files can be
opened and saved as zip packages. Nothing here guesses or recovers a password.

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

## Encrypted DOCX, XLSX and PPTX files

Office stores an encrypted Office Open XML file as a compound file with the
encrypted zip package inside. The same three functions open and write it:

```ts
import { decryptOfficeDocument, encryptOfficeDocument, readOfficeEncryption } from '@christophervr/ole2';

const encryption = readOfficeEncryption(bytes); // format 'ooxml', scheme 'agile' or 'standard'
const zip = decryptOfficeDocument(bytes, password); // the DOCX, XLSX or PPTX itself
// Change the package with a library for that format, then:
const saved = encryptOfficeDocument(zip, password, encryption);
```

This package does not read the zip file. Without options,
`encryptOfficeDocument` writes what Office 16 does: agile encryption with
AES-256, SHA-512 and 100,000 hash rounds, which take about a third of a second.
`keyBits`, `hash` and `spinCount` change that. A package that was changed after
it was saved throws `Ole2PasswordError` with the code `damaged-package`.

## Keys that are not a password

A package can also hold its key for the owner of a certificate, a file can be
under rights management (IRM), and an extension of Office can encrypt a package
in its own way. The key then belongs to a private key, a server or the
extension. `readOfficeKeyProtection` shows what the file says, and
`decryptOfficeDocumentWithKeys` opens it with what you supply. There is no way
around the key.

```ts
import { constants, privateDecrypt } from 'node:crypto';
import { decryptOfficeDocumentWithKeys, readOfficeKeyProtection } from '@christophervr/ole2';

const protection = readOfficeKeyProtection(bytes);
// certificate: keys, each with its certificate and encryptedKey
// rights-management: license and userLicenses (XrML)
// extensible: provider, url and data of the extension

const plain = await decryptOfficeDocumentWithKeys(bytes, {
  unwrapKey: ({ encryptedKey }) => privateDecrypt({ key: privateKey, padding: constants.RSA_PKCS1_PADDING }, encryptedKey),
  contentKey: ({ license }) => rightsClient.keyFor(license), // 16 bytes
  // or, when the client or extension does not hand out its key:
  decryptContent: ({ encrypted, size }, protection) => client.decrypt(encrypted, size),
});
```

Only the functions that the file needs are called. A missing key throws
`Ole2PasswordError` with the code `key-required`, and one that does not fit
`wrong-key`.

To write such files:

```ts
// The password still opens the package, as the format requires.
encryptOfficeDocument(zip, password, { certificates: [{ certificate: derOrPem }] });

await protectOfficeDocumentWithRights(bytes, { license, userLicenses, contentKey });
await protectOfficeDocumentWithExtension(zip, { provider, url, data, encryptContent });
```

A certificate with an RSA key needs nothing else; for another kind of key pass
`wrapKey`. The licences and the content key come from your rights management
client, because only the server can sign them. A DOC, XLS or PPT under rights
management can carry a `placeholder`, a file that other programs show instead.
`readOfficeDataSpaces` lists every transform of a file with its identifier.

Excel, Word and PowerPoint 16 open packages with a password and two
certificates that were written here, and Excel keeps both certificates in a
copy that it saves. Opening them with a certificate in Office was not checked.
`decryptOfficeDocument` and `readOfficeEncryption` throw `unsupported-encryption`
for a file under rights management.

## Schemes

| Scheme | Written by | DOC | XLS | PPT |
| --- | --- | --- | --- | --- |
| `rc4-cryptoapi`, 40 to 128 bits | Office 2002 and later; the only one Office 16 creates | yes | yes | yes |
| `rc4`, 40 bits | older Word and Excel versions | yes | yes | not in the format |
| `xor` | Excel 5.0/95; an option in Excel 2002 and 2003 | yes | yes, also Excel 5.0/95 | not in the format |

These schemes are all weak by current standards. They keep a file readable by
old Office versions; they do not protect sensitive content.

| Scheme of a package | Written by | Settings |
| --- | --- | --- |
| `agile` | Office 2010 and later | AES with 128, 192 or 256 bits; SHA-1, SHA-256, SHA-384 or SHA-512 |
| `standard` | Office 2007 | AES with 128, 192 or 256 bits; SHA-1 |

Excel 16 changes an old scheme to RC4 CryptoAPI whenever it saves. This package
keeps the scheme, with one exception: `serialize()` changes an XOR-obfuscated
workbook with drawings or comments to `rc4-cryptoapi`, because Excel 16 cannot
open it otherwise.

Excel opens workbooks that are only write-protected with a fixed, published
password. Such files open here without a password too, and keep that protection.

## What stays readable in a protected file

The formats leave some parts unencrypted, and Office does the same:

- Document properties, unless the file was protected with property encryption
  (`encryptProperties` in `encryptOfficeDocument`), which is kept when saving.
- VBA projects, toolbars, signatures and custom XML.
- In XLS files, record types and sizes.
- Embedded objects of a DOC or XLS file under `rc4` and `xor`.

Embedded objects and controls of a workbook are written only in encrypted form
under `rc4-cryptoapi`. Excel also leaves a readable copy of embedded objects.

## Limits

- Decrypting and protecting rebuild the container canonically, as described in
  [CFB preservation](./cfb-v4-preservation.md#structural-class-operations).
- A protected PPT holds one save by definition, so saving drops the history of
  earlier edits.
- Word keeps the embedded objects of an encrypted document in its Data stream.
  `document.objects` lists them and they can be edited. That is only so with
  `rc4-cryptoapi`; choose it when the objects matter.
- XOR obfuscation of an Excel 97-2003 workbook with drawings or comments is
  refused when you ask for it: the file validation of Excel 16 rejects such
  files, however the drawing records are encoded, and Excel 16 cannot write one itself.
- XOR passwords have at most 15 characters, and are matched by their low bytes
  or Windows-1252 bytes. Other system code pages are not tried.
- `parseOle2` and the other parsers take a password only. Open a file with
  another kind of key through `decryptOfficeDocumentWithKeys` first.
