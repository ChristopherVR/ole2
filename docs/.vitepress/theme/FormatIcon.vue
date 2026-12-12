<script setup lang="ts">
defineProps<{ id: string }>();
</script>

<template>
	<svg v-if="id === 'containers'" class="app" viewBox="0 0 52 52" aria-hidden="true">
		<g fill="#7162d8" stroke="var(--vp-c-bg)" stroke-width="2.3" stroke-linejoin="round">
			<path d="M2 34 26 22 50 34 26 47Z" fill="#4236aa"/>
			<path d="M2 25 26 13 50 25 26 38Z"/>
			<path d="M2 16 26 4 50 16 26 29Z" fill="#9888ff"/>
		</g>
	</svg>
	<svg v-else class="app" :class="id" viewBox="0 0 52 52" aria-hidden="true">
		<g v-if="id === 'powerpoint'">
			<circle cx="29" cy="26" r="22" fill="#d4472d"/>
			<path d="M29 4a22 22 0 0 1 22 22H29Z" fill="#ffb07b"/>
			<path d="M7 26A22 22 0 0 1 29 4v22Z" fill="#ff7950"/>
		</g>
		<g v-else-if="id === 'visio'">
			<path stroke="#475dbb" stroke-width="2.5" fill="none" d="M29 15H41V39H29"/>
			<rect x="11" y="4" width="26" height="20" rx="3" fill="#61afff"/>
			<rect x="13" y="30" width="21" height="18" rx="3" fill="#657be2"/>
			<path d="M41 17 51 27 41 37 31 27Z" fill="#3653b5"/>
		</g>
		<g v-else>
			<rect x="15" y="4" width="34" height="44" rx="4" fill="var(--deep)"/>
			<path d="M15 8q0-4 4-4h26q4 0 4 4v8H15Z" fill="var(--pale)"/>
			<path d="M15 15H49V26H15Z" fill="var(--light)"/>
			<path d="M15 26H49V37H15Z" fill="var(--mid)"/>
			<path v-if="id === 'excel'" d="M15 8q0-4 4-4h13v33H15Z" opacity=".17"/>
			<path v-if="id === 'publisher'" d="M28 15h16v26H28Z" fill="#a1fff3"/>
		</g>
		<rect x="2" y="13" width="29" height="29" rx="4" fill="#031844" opacity=".19"/>
		<rect x="1" y="12" width="28" height="28" rx="3" fill="var(--mid)"/>
		<path fill="var(--deep)" opacity=".48" d="M1 37 29 13v24q0 3-3 3H4q-3 0-3-3Z"/>
		<text x="15" y="33" text-anchor="middle" fill="white" font-family="Segoe UI, Arial, sans-serif" font-size="19" font-weight="600">{{ id === 'excel' ? 'X' : id.charAt(0).toUpperCase() }}</text>
	</svg>
</template>

<style scoped>
.word { --pale: #55bbff; --light: #318bfa; --mid: #195ace; --deep: #103c9b; }
.excel { --pale: #39c48b; --light: #21a868; --mid: #11834d; --deep: #075433; }
.powerpoint { --mid: #ce4021; --deep: #b33519; }
.visio { --mid: #364eba; --deep: #182f90; }
.publisher { --pale: #38d1cb; --light: #00b2ad; --mid: #008883; --deep: #005959; }
</style>
