<script setup lang="ts">
import { useData, withBase } from 'vitepress';
import Folder from './Folder.vue';
import FormatIcon from './FormatIcon.vue';
import Install from './Install.vue';
import './home.css';

const { theme } = useData();
const release = theme.value.nav.find((item: { link?: string }) => item.link?.startsWith('/releases/'))?.link;
const formats = [
	['word', 'Word', '.doc'],
	['excel', 'Excel', '.xls'],
	['powerpoint', 'PowerPoint', '.ppt'],
	['visio', 'Visio', '.vsd'],
	['publisher', 'Publisher', '.pub'],
	['containers', 'Containers', 'MS-CFB'],
];
</script>

<template>
	<main class="ole-home">
		<section class="hero" aria-labelledby="intro">
			<div class="wrap hero-grid">
				<div class="intro">
					<a v-if="release" class="release" :href="withBase(release)">
						<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 4h9l9 9-8 8-10-10Z"/><circle cx="8" cy="9" r="1"/></svg>
						v{{ release.split('/').pop() }}
						<span>What's new</span>
						<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m10 6 6 6-6 6"/></svg>
					</a>
					<h1 id="intro">Legacy Office files<br>in TypeScript<span>.</span></h1>
					<p>Read, edit and save classic Microsoft Office files with typed document models and zero runtime dependencies.</p>
					<div class="actions">
						<a class="start" :href="withBase('/getting-started')">
							Get started
							<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12h16m-7-7 7 7-7 7"/></svg>
						</a>
						<a :href="withBase('/api')">
							<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 6Q8 3 2 5v14q6-2 10 1 4-3 10-1V5q-6-2-10 1v14"/></svg>
							API reference
						</a>
					</div>
					<Install />
				</div>
				<Folder />
			</div>
		</section>

		<section class="wrap guides" aria-labelledby="formats">
			<div class="section-heading">
				<h2 id="formats">Format guides</h2>
				<a :href="withBase('/legacy-coverage')">View coverage
					<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12h16m-7-7 7 7-7 7"/></svg>
				</a>
			</div>
			<div class="formats">
				<a v-for="[id, name, extension] in formats" :key="id" :href="withBase('/formats/' + id)">
					<FormatIcon :id="id" />
					<span>{{ name }}<small>{{ extension }}</small></span>
				</a>
			</div>
		</section>

		<section class="wrap examples" aria-labelledby="examples">
			<div>
				<h2 id="examples">Working with files</h2>
				<p>Pass a <code>Uint8Array</code> or <code>ArrayBuffer</code> to a parser. The <a :href="withBase('/formats/models')">document model</a> checks each edit before it changes the file.</p>
				<p>For example, you can update a stored Excel value, but formulas stay read-only. Publisher support covers inspection only.</p>
				<a :href="withBase('/limitations')">Check format limitations</a>
			</div>
			<div class="vp-doc"><slot /></div>
		</section>

		<section class="wrap compatibility" aria-labelledby="compatibility">
			<h2 id="compatibility">Testing against Microsoft Office</h2>
			<p>Can Office open, save and reopen an edited file? See what changed and what stayed intact in tests of
				<a :href="withBase('/doc-paragraph-alignment')">Word paragraph alignment</a>,
				<a :href="withBase('/xls-string-scalar-conversions')">Excel cell conversions</a> and
				<a :href="withBase('/visio-com-native-validation')">Visio shape text</a>.
				These results cover specific edits and sample files.</p>
		</section>

		<nav class="wrap more" aria-label="Further reading">
			<a :href="withBase('/document-model')">Serialization contract</a>
			<a :href="withBase('/ppt-export')">PowerPoint export</a>
			<a :href="withBase('/cfb-compatibility')">CFB compatibility</a>
		</nav>
	</main>
</template>
