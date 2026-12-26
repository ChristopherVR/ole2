/**
 * Builds the publication that generate-pub-more.ps1 opens in Publisher for web.pub.
 * Publisher 16 shows HTML fragments but has no command that makes one.
 *
 *     node build-web-source.mjs <path to the built library> <output file>
 */
import { writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const [library, output] = process.argv.slice(2);
const { createPub } = await import(pathToFileURL(library).href);
const publication = createPub({ width: 500, height: 600 });
const [page] = publication.pages;
page.addHtmlFragment('<p class="note">Made &amp; stored</p>\r\n<script>let a = "ä€";</script>', { x: 20, y: 20, width: 200, height: 80 });
page.addFormControl('textBox', { x: 20, y: 120, width: 120, height: 30 }, { name: 'who' });
page.addFormControl('button', { x: 20, y: 170, width: 80, height: 30 }, { caption: 'Send' });
page.setFormSettings({ delivery: 'email', email: 'forms@example.com', subject: 'Orders', fileFormat: 'csv', fileName: 'orders.csv', method: 'get', hiddenFields: [{ name: 'shop', value: '7' }] });
writeFileSync(output, publication.serialize());
