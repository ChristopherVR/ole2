import { defineConfig } from 'vitepress';

export default defineConfig({
	title: 'ole2',
	description: 'Parse, edit and serialize legacy Office binary files (DOC, XLS, PPT, VSD) and OLE2 compound files in TypeScript.',
	base: '/ole2/',
	cleanUrls: true,
	head: [['link', { rel: 'icon', href: '/ole2/ole2.svg' }]],
	themeConfig: {
		logo: { src: '/ole2.svg', alt: '' },
		nav: [
			{ text: 'Guide', link: '/getting-started' },
			{ text: 'Formats', link: '/formats/models' },
			{ text: 'API reference', link: '/api' },
			{ text: 'Limitations', link: '/limitations' },
			{ text: 'Releases', link: '/releases/1.5.0' },
		],
		sidebar: [
			{
				text: 'Guide',
				items: [
					{ text: 'Getting started', link: '/getting-started' },
					{ text: 'Limitations', link: '/limitations' },
				],
			},
			{
				text: 'Formats',
				items: [
					{ text: 'Document models', link: '/formats/models' },
					{ text: 'Word (DOC)', link: '/formats/word' },
					{ text: 'Excel (XLS)', link: '/formats/excel' },
					{ text: 'PowerPoint (PPT)', link: '/formats/powerpoint' },
					{ text: 'Visio (VSD)', link: '/formats/visio' },
					{ text: 'Publisher (PUB)', link: '/formats/publisher' },
					{ text: 'VBA projects', link: '/formats/vba' },
					{ text: 'OLE2 containers', link: '/formats/containers' },
				],
			},
			{
				text: 'Reference',
				items: [
					{ text: 'API', link: '/api' },
					{ text: 'PPT export', link: '/ppt-export' },
					{ text: 'Serialization contract', link: '/document-model' },
					{ text: 'Format coverage', link: '/legacy-coverage' },
					{ text: 'CFB compatibility', link: '/cfb-compatibility' },
					{ text: 'CFB preservation', link: '/cfb-v4-preservation' },
					{ text: 'Document properties', link: '/document-properties' },
					{ text: 'Password-protected files', link: '/password-protection' },
				],
			},
			{
				text: 'Validation notes',
				collapsed: true,
				items: [
					{ text: 'DOC paragraph alignment', link: '/doc-paragraph-alignment' },
					{ text: 'DOC underline', link: '/doc-underline' },
					{ text: 'DOC model', link: '/doc-model' },
					{ text: 'DOC objects', link: '/doc-objects' },
					{ text: 'PPT character runs', link: '/ppt-character-runs' },
					{ text: 'PPT shape native cases', link: '/ppt-shape-native-cases' },
					{ text: 'VSD shape order', link: '/vsd-shape-order' },
					{ text: 'Visio native validation', link: '/visio-com-native-validation' },
					{ text: 'XLS preserved string edits', link: '/xls-preserved-string-edits' },
				],
			},
			{
				text: 'Release notes',
				collapsed: true,
				items: ['1.5.0', '1.4.0', '1.3.0', '1.2.0', '1.1.0', '1.0.0', '0.19.0', '0.18.0', '0.17.0', '0.16.0', '0.15.0', '0.14.2', '0.14.1', '0.14.0', '0.13.0', '0.12.0', '0.11.0', '0.9.0', '0.8.0', '0.7.0', '0.6.0', '0.5.0'].map((v) => ({
					text: v,
					link: `/releases/${v}`,
				})),
			},
		],
		socialLinks: [
			{ icon: 'github', link: 'https://github.com/ChristopherVR/ole2' },
			{ icon: 'npm', link: 'https://www.npmjs.com/package/@christophervr/ole2' },
		],
		search: {
			provider: 'local',
			options: {
				translations: { button: { buttonText: 'Search docs', buttonAriaLabel: 'Search docs (press slash)' } },
			},
		},
		editLink: {
			pattern: 'https://github.com/ChristopherVR/ole2/edit/main/docs/:path',
		},
		footer: {
			message: 'Released under the Apache-2.0 License.',
		},
	},
});
