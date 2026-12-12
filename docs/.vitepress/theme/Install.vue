<script lang="ts">
export default {
	data: () => ({
		command: 'npm install @christophervr/ole2',
		status: '',
		timer: 0,
	}),
	methods: {
		async copy() {
			try {
				await navigator.clipboard.writeText(this.command);
				this.status = 'Copied';
			} catch {
				this.status = 'Select the command to copy it manually';
			}
			window.clearTimeout(this.timer);
			this.timer = window.setTimeout(() => { this.status = ''; }, 3000);
		},
	},
	beforeUnmount() {
		window.clearTimeout(this.timer);
	},
};
</script>

<template>
	<div class="install">
		<span aria-hidden="true">$</span>
		<code>{{ command }}</code>
		<button type="button" aria-label="Copy install command" title="Copy install command" @click="copy">
			<svg viewBox="0 0 24 24" aria-hidden="true">
				<path v-if="status === 'Copied'" d="m4 12 5 5L20 6" />
				<g v-else>
					<rect x="8" y="8" width="13" height="13" rx="2.5"/>
					<path d="M15 5q0-2-2-2H5Q3 3 3 5v8q0 2 2 2"/>
				</g>
			</svg>
		</button>
		<span role="status">{{ status }}</span>
	</div>
</template>
