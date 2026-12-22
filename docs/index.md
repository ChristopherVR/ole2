---
layout: page
sidebar: false
outline: false
pageClass: landing
title: Legacy Office files in TypeScript
---

<script setup>
import Home from './.vitepress/theme/Home.vue'
</script>

<Home>

::: code-group

```ts [Excel]
import { parseOle2 } from '@christophervr/ole2';

const book = parseOle2(bytes, { expect: 'xls' });
const sheet = book.sheets[0];
if (sheet) sheet.cell(1, 0).value = 'Updated';
const saved = book.serialize();
```

```ts [Word]
import { parseDoc } from '@christophervr/ole2';

const doc = parseDoc(bytes);
for (const paragraph of doc.paragraphs) {
  console.log(paragraph.text);
}
```

```ts [PowerPoint]
import { parsePpt } from '@christophervr/ole2';

const deck = parsePpt(bytes);
for (const slide of deck.slides) {
  console.log(slide.texts.map(run => run.text));
}
```

```ts [Visio]
import { parseVsd } from '@christophervr/ole2';

const drawing = parseVsd(bytes);
for (const page of drawing.pages) {
  console.log(page.shapes.map(shape => shape.id));
}
```

```ts [Publisher]
import { parsePub } from '@christophervr/ole2';

const publication = parsePub(bytes);
for (const page of publication.pages) {
  console.log(page.shapes.map(shape => shape.text?.text));
}
```

```ts [CFB]
import { parseOle2 } from '@christophervr/ole2';

const file = parseOle2(bytes, { expect: 'cfb' });
for (const child of file.root.children) {
  console.log(child.kind, child.path);
}
```

:::

</Home>
