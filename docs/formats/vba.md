# VBA projects

*Macros in DOC, XLS, PPT and VSD*

Word, Excel, PowerPoint and Visio documents have the same `vba` property. It reads, creates, changes and removes the macro project of the file. Macros are text here: nothing runs, compiles or checks them. For projects outside a binary document, such as `vbaProject.bin`, use the [lower-level functions](../api.md#vba-projects).

## Modules

```ts
const book = createXls({ sheets: ['Data'] });
book.vba.create({ name: 'Invoices' });
book.vba.addModule({ name: 'Totals', code: 'Public Function Twice(ByVal n As Long) As Long\n    Twice = n * 2\nEnd Function' });
book.vba.addModule({ name: 'Counter', kind: 'class', code: 'Public Count As Long' });
book.vba.setCode('ThisWorkbook', 'Private Sub Workbook_Open()\nEnd Sub');
book.vba.renameModule('Totals', 'Sums');
book.vba.removeModule('Counter');

for (const { name, kind, owner } of book.vba.modules) console.log(name, kind, owner);
console.log(book.vba.code('Sums'));
```

- `exists` tells whether there is a project, `create()` makes one with the document modules that the application gives a new file, and `remove()` takes it away with all modules and forms.
- `modules` lists name, `kind` (`procedural`, `class`, `document` or `designer` for a form), description and, for document modules, the `owner`: the document, a sheet by its index or a slide by its `slideId`.
- `code(name)` and `setCode(name, code)` handle the text that the editor shows. The hidden `Attribute VB_...` lines at the top stay as they are. Any line break is accepted.
- `renameModule` changes the name wherever the project stores it. Code that mentions the old name is not changed.
- `read()` returns a copy of the whole project, and `edit(change)` changes what has no member of its own, such as references, the description or the constants for conditional compilation.

Each call is one transaction. A refused one throws `UnsupportedOle2EditError` with a reason such as `vba-module-exists`, `vba-module-not-found` or `vba-project-missing`, and leaves the document as it was.

### Modules of sheets and slides

Document modules follow the document. An added sheet gets an empty module, a copied sheet or slide gets a copy, and a removed one takes its module along. That is why `removeModule` refuses them (`vba-document-module`).

- **Excel**: worksheets and charts have a module; renaming it changes the code name of the sheet. Excel 4 macro sheets and dialog sheets have none.
- **PowerPoint**: only slides with controls have one. `addDocumentModule({ kind: 'slide', slideId })` adds it. PowerPoint derives the name from the slide, so it cannot be changed.
- **Word and Visio**: one module for the document, by default `ThisDocument`.

### Events of controls

A control on a sheet or slide can have event procedures in the module of that sheet or slide. Excel and PowerPoint only start it when the module names it in a hidden `Attribute VB_Control` line and the project has a reference to Microsoft Forms. Both are added, changed and removed together with the control, also when a sheet or slide is copied, and when `create()` makes a project for a document that has controls already.

```ts
book.sheets[0].insertActiveX('commandButton', { row: 1, col: 1, name: 'Go', caption: 'Go' });
book.vba.setCode('Sheet1', 'Private Sub Go_Click()\n    Range("A1").Value = "Clicked"\nEnd Sub');
```

In code a control has the name of its shape without spaces and signs: `CheckBox 1` is `CheckBox1`. Names that a file has already stay as they are. In a copy, the line keeps the name and gets the number of the new control.

## Forms

```ts
book.vba.addForm({
	name: 'Ask', caption: 'New invoice', width: 220, height: 130,
	controls: [
		{ type: 'label', caption: 'Customer', left: 8, top: 8, width: 60, height: 14 },
		{ type: 'textBox', name: 'Customer', left: 72, top: 6, width: 130, height: 18 },
		{ type: 'frame', name: 'Kind', caption: 'Kind', left: 8, top: 32, width: 194, height: 48, controls: [
			{ type: 'optionButton', caption: 'Goods', checked: true, left: 6, top: 4 },
			{ type: 'optionButton', caption: 'Services', left: 6, top: 20 },
		] },
		{ type: 'commandButton', name: 'Save', caption: 'Save', default: true, left: 130, top: 90, width: 72, height: 24 },
	],
	code: 'Private Sub Save_Click()\n    Me.Hide\nEnd Sub',
});

book.vba.editForm('Ask', (form) => {
	form.set({ caption: 'Invoice' });
	form.change('Customer', { maxLength: 40, font: { name: 'Arial', size: 10 } });
	form.add({ type: 'checkBox', name: 'Paid', caption: 'Paid', left: 100, top: 4 }, 'Kind');
	form.move('Paid', null);
});
console.log(book.vba.form('Ask')?.controls.length);
```

`form(name)` returns the form with its controls as plain data. All controls of Microsoft Forms are covered: `label`, `textBox`, `comboBox`, `listBox`, `checkBox`, `optionButton`, `toggleButton`, `commandButton`, `tabStrip`, `scrollBar`, `spinButton`, `image`, `frame` and `multiPage` with its `page`s.

- Positions and sizes are points inside the form, frame or page. The size of a form is that of the area inside its window.
- Colours are `RRGGBB` or the name of a Windows colour such as `buttonFace`.
- `picture` and `mouseIcon` take the bytes of a picture file; `null` removes one.
- `add(control, parent)` puts a control into a frame or page, and `move(name, parent)` moves one, with `null` for the form itself. Pages can stand only in a `multiPage`.
- Names are unique in the whole form. A new control without a name gets one such as `Label1`. Renaming a control does not change code that mentions it.
- Tab order, the default button and the cancel button are kept consistent.

- Setting `borderStyle: 'single'` alone makes the `effect` flat, and an effect takes the border away, as in Office.

### Controls of other libraries

Such a control is listed as `other` with its `classId`. It can be placed, renamed, moved and removed like any other. For those that are known, `className` names the class:

- `RefEdit`, the box for a range of cells, has the settings of a text box. `add({ type: 'refEdit' })` makes a new one, with the reference that it needs.
- `ProgressBar`, `Slider`, `ListView`, `TreeView`, `StatusBar`, `TabStrip`, `Toolbar`, `ImageList` and `ImageCombo` have their own settings in `settings`, with what they hold. Colours, border, mouse pointer, `mouseIcon`, `font` and `enabled` are where other controls have them, if the control has them at all.

```ts
book.vba.editForm('Ask', (form) => {
	form.add({ type: 'refEdit', name: 'Range', text: 'Sheet1!$A$1:$B$2', left: 8, top: 88 });
	for (const { name, className } of form.form.controls)
		if (className === 'ProgressBar') form.change(name, { settings: { min: 0, max: 20, scrolling: 'smooth' } });
});
```

A setting that the control does not have is refused, and so is a `value` outside of its limits.

What the common controls hold is a list in `settings`. A new list replaces the old one, and what you leave out of an item gets the usual value:

| Control | List | Items |
| --- | --- | --- |
| `ImageList` | `images` | `picture` (a bitmap, icon, cursor, GIF, JPEG or PNG file), `key`, `tag` |
| `TabStrip` | `tabs` | `caption`, `key`, `tag`, `tip`, `image` |
| `StatusBar` | `panels` | `text`, `style`, `align`, `bevel`, `autoSize`, `width`, `minWidth`, `picture`, `enabled`, `visible`, `key`, `tag`, `tip` |
| `Toolbar` | `buttons` | `caption`, `style`, `image`, `pressed`, `mixed`, `width`, `menus`, `enabled`, `visible`, `description`, `key`, `tag`, `tip` |
| `ListView` | `columns` | `text`, `width`, `align`, `image`, `key`, `tag` |

```ts
// The form F of a project from readVbaProject; in a document it is document.vba.editForm('F', ...).
editVbaForm(project, 'F', (form) => {
	form.change('ImageList1', { settings: { images: [{ key: 'open', picture: openIcon }, { key: 'save', picture: saveIcon }] } });
	form.change('Toolbar1', {
		settings: { imageList: 'ImageList1', buttons: [{ caption: 'Open', image: 'open' }, { style: 'separator' }, { caption: 'Save', image: 'save' }] },
	});
	form.change('ListView1', { font: { name: 'Arial', size: 10 }, settings: { columns: [{ text: 'Name', width: 120 }, { text: 'Size', align: 'right' }] } });
});
```

- Give the images first. `imageList` names an ImageList on the same form (a ListView has `iconList`, `smallIconList` and `headerIconList`), and `image` is the number of an image, from 1, or its `key`. A list or image that is not there is refused. When you rename an ImageList, the controls that use it follow.
- A `key` is unique in its list, upper and lower case differ, and it cannot be a number. A status bar has at most 16 panels, and a toolbar 255 buttons. The first column of a list is aligned to the left.
- `font: null` gives back the usual font, and `mouseIcon: null` or `picture: null` (the picture behind a ListView) removes the picture. A Toolbar has no font of its own.

## Passwords

```ts
book.vba.setProtection({ password: 'secret', lockForViewing: true });
const locked = parseXls(book.getBytes());
console.log(locked.vba.protection); // { passwordProtected: true, lockedForViewing: true, unlocked: false }
locked.vba.unlock('secret'); // true when the password is right
locked.vba.setProtection({ password: null, lockForViewing: false });
```

- `unlock` compares the password you give. Without it, code that is locked for viewing cannot be read or changed (`vba-project-locked`), and nor can the project settings of any project with a password.
- `setProtection` sets, changes or removes the password. A project that has one needs it, from `unlock` or as `currentPassword`; otherwise it throws `vba-wrong-password`. There is no way around a password you do not know.
- A password has at most 31 characters, which is where the editor cuts it.

The password is a lock of the editor, not encryption: the source stays readable in the file.

## Signatures

`signatures` lists the digital signatures of a project as they are stored. Office 16 writes three: `legacy`, `agile` and `v3`. `verifySignatures` checks them:

```ts
for (const check of await book.vba.verifySignatures()) {
	check.contentMatches; // The project is the one that was signed.
	check.signatureValid; // The key of the certificate made the signature; undefined when that cannot be checked here.
	check.certificate?.commonName; // Also subject, issuer, notBefore, notAfter, codeSigning, selfIssued and the bytes.
	check.timestamp; // When a time stamp service saw it, and whether that stamp is valid.
}
```

This does not say that a certificate can be trusted. Anyone can make one with any name, so compare it with one you know, or pass its bytes to a library that checks chains and revocation.

`sign` signs the project with your certificate, in all three forms or in those you name:

```ts
await book.vba.sign({ certificates: [certificateDer], key: privateKey });
// Or with a key that stays in a token or on a server:
await book.vba.sign({ certificates: [certificateDer], sign: (data, hash) => askServer(data, hash) }, ['agile', 'v3']);
```

- The key is a `CryptoKey` for `RSASSA-PKCS1-v1_5` or `ECDSA`. This package makes no keys or certificates and opens no `.pfx` files.
- `timestamp` in the signer gets the signature and returns the answer of a time stamp server. The package itself contacts no server.
- Sign last. Every change of the project removes the signatures, also a sheet, slide or control that is added, copied or removed with its module, because a signature fits only the code that was signed. Other edits of the document keep them.
- `verifyVbaSignature` and `signVbaProject` do the same for a project outside a document, such as `vbaProject.bin` with its `vbaProjectSignature.bin`.
- Excel, Word and PowerPoint 16 accepted documents signed here and kept the signatures when they saved. For Visio it is not known where a signature belongs, so `sign` refuses with `vba-signature-place-unknown`.

## Macros of Excel 5.0/95 and Visio 5 and 6

`vba` also reads the macros of these older files. They cannot be changed there, but they come along when `upgradeToBiff8()` or `upgradeVsd` makes a newer file.

An Excel 5.0/95 workbook keeps its macros as module sheets, and without their source text. The text is written again from the instructions in the file:

```ts
const lost = workbook.upgradeToBiff8({ macroPassword: 'secret' }); // The password only if the macros have one.
```

Module sheets then become modules of the project and are no longer tabs. `lost` tells what did not come across exactly: `macros, which a password protects`, or `macros` when they are damaged, each with `contents of module sheets`; `macro lines, marked where they were` for lines that now say `<<line not read>>`; `certainty about some macro lines`; `names of macro modules` when one had to change; and `references of macros to other workbooks`.

See [Limitations](../limitations.md#vba-projects) for what is not supported.
