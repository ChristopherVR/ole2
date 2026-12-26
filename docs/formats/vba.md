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

A control of another library is listed as `other` with its `classId`. It can be placed, renamed and removed, but stays in the same frame or page. Its own settings are kept but not read.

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

`signatures` lists the digital signatures of a project with the signed data, the certificate and the name in it. They are not checked, so do not take one as proof of who wrote the code. Every change of the project removes them, also a sheet or slide that is added, copied or removed with its module, because a signature fits only the code that was signed. Sign the project again in Office. Other edits of the document keep them.

See [Limitations](../limitations.md#vba-projects) for what is not supported.
