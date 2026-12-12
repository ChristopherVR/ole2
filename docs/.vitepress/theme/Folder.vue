<template>
	<svg class="folder" viewBox="0 0 600 520" fill="none" aria-hidden="true">
		<defs>
			<linearGradient id="back" x2=".7" y2="1">
				<stop stop-color="#69ccff"/><stop offset=".36" stop-color="#2e77f6"/><stop offset="1" stop-color="#002ab4"/>
			</linearGradient>
			<linearGradient id="glass" x1=".05" x2=".89" y2=".94">
				<stop stop-color="#91e7ff"/><stop offset=".26" stop-color="#54bcff"/>
				<stop offset=".61" stop-color="#2678ff"/><stop offset=".89" stop-color="#1545ee"/><stop offset="1" stop-color="#252edb"/>
			</linearGradient>
			<linearGradient id="edge" x2=".5" y2="1">
				<stop stop-color="#fff"/><stop offset=".35" stop-color="#a7edff"/><stop offset="1" stop-color="#729bff"/>
			</linearGradient>
			<linearGradient id="paper" x1=".45" x2=".72" y2="1">
				<stop stop-color="white"/><stop offset=".48" stop-color="#f7fbff"/><stop offset="1" stop-color="#bcd4ff"/>
			</linearGradient>
			<linearGradient id="fold" x1="1" x2="0" y2="1">
				<stop stop-color="#a7c6fa"/><stop offset="1" stop-color="#e2efff"/>
			</linearGradient>
			<linearGradient id="shine" x1="0" x2=".95" y2=".3">
				<stop stop-color="white" stop-opacity=".38"/><stop offset="1" stop-color="white" stop-opacity="0"/>
			</linearGradient>
			<linearGradient id="word" x2=".7" y2="1">
				<stop stop-color="#368fff"/><stop offset="1" stop-color="#0b3cbd"/>
			</linearGradient>
			<linearGradient id="excel" x2=".7" y2="1">
				<stop stop-color="#24bc78"/><stop offset="1" stop-color="#00663d"/>
			</linearGradient>
			<linearGradient id="ppt" x2=".7" y2="1">
				<stop stop-color="#ff8754"/><stop offset="1" stop-color="#d53712"/>
			</linearGradient>
			<filter id="cast" x="-60%" y="-250%" width="220%" height="600%">
				<feGaussianBlur stdDeviation="17"/>
			</filter>
			<filter id="depth" x="-40%" y="-30%" width="180%" height="180%">
				<feDropShadow dx="-4" dy="8" stdDeviation="10" flood-color="#2449b0" flood-opacity=".21"/>
			</filter>
			<filter id="tile" x="-35%" y="-25%" width="170%" height="180%">
				<feDropShadow dy="5" stdDeviation="4" flood-color="#102458" flood-opacity=".22"/>
			</filter>
			<g id="sheet">
				<path d="M0 18Q0 0 18 0H142Q149 0 154 5L188 39Q193 44 193 51V254Q193 270 177 270H16Q0 270 0 254Z"
					fill="url(#paper)" stroke="#cfdef8" stroke-width="2"/>
				<path d="M3 35V17Q3 3 18 3H141" stroke="white" stroke-width="4" stroke-linecap="round"/>
				<path d="M146 1V32Q146 47 161 47H192Q192 43 186 37L156 7Q150 1 146 1Z" fill="url(#fold)"/>
			</g>
			<path id="flap" d="M105 263Q106 242 128 242H263Q280 242 292 229L306 215Q316 204 332 204H500Q526 204 522 231L499 408Q496 435 468 435H125Q99 435 101 409Z"/>
			<path id="spark" d="M0-16Q1-1 14 0Q1 1 0 16Q-1 1-14 0Q-1-1 0-16" fill="currentColor"/>
		</defs>

		<ellipse cx="313" cy="465" rx="190" ry="18" transform="rotate(-4 313 465)" fill="#1956db" opacity=".33" filter="url(#cast)"/>
		<g class="sparks">
			<use href="#spark" x="109" y="84" color="#619eff"/>
			<use href="#spark" transform="translate(517 73) scale(.62)" color="#6382fa"/>
			<use href="#spark" transform="translate(550 349) scale(.88)" color="#78baff"/>
			<circle cx="53" cy="311" r="5" fill="#85d7ff"/>
			<circle cx="445" cy="43" r="4" fill="#82a8ff"/>
		</g>
		<g transform="rotate(-5 300 270)">
			<path d="M101 409 73 176Q70 148 97 148H196Q213 148 226 162L246 183H461Q483 183 486 207L499 408Q498 440 467 440H130Q104 440 101 409Z"
				fill="url(#back)" stroke="#5399ff" stroke-width="2"/>

			<g class="papers" font-family="Segoe UI, Arial, sans-serif" font-weight="600" font-size="44" fill="white" text-anchor="middle">
				<g class="doc word">
					<g transform="translate(48 111) rotate(-12)" filter="url(#depth)">
						<use href="#sheet"/>
						<g filter="url(#tile)">
							<rect x="21" y="24" width="64" height="64" rx="11" fill="url(#word)"/>
							<text x="53" y="72">W</text>
						</g>
						<path d="M101 62h60m-60 19h41M27 113h136M27 134h91M27 155h130M27 176h125M27 197h75"
							stroke="#adc7f5" stroke-width="9" stroke-linecap="round"/>
					</g>
				</g>
				<g class="doc excel">
					<g transform="translate(206 22) rotate(5)" filter="url(#depth)">
						<use href="#sheet"/>
						<g filter="url(#tile)">
							<rect x="21" y="24" width="64" height="64" rx="11" fill="url(#excel)"/>
							<text x="53" y="72">X</text>
						</g>
						<path d="M114 75V64m21 11V49m21 26V58" stroke="#61d0a4" stroke-width="13" stroke-linecap="round"/>
						<rect x="22" y="106" width="149" height="108" rx="5" fill="#c9ecdf"/>
						<path d="M22 112q0-6 6-6h137q6 0 6 6v17H22Z" fill="#59c798"/>
						<path d="M72 106v108m50 0V106M22 129h149M22 151h149M22 173h149M22 195h149" stroke="#fff" stroke-width="4"/>
					</g>
				</g>
				<g class="doc powerpoint">
					<g transform="translate(396 74) rotate(20)" filter="url(#depth)">
						<use href="#sheet"/>
						<g filter="url(#tile)">
							<rect x="21" y="24" width="64" height="64" rx="11" fill="url(#ppt)"/>
							<text x="53" y="72">P</text>
						</g>
						<path d="M105 63h57m-57 18h36M27 116h49M27 136h38M27 156h46" stroke="#f7c7ac" stroke-width="9" stroke-linecap="round"/>
						<path d="M130 104a36 36 0 1 0 36 36h-36Z" fill="#ff996e"/>
						<path d="M136 98a36 36 0 0 1 36 36h-36Z" fill="#ff6234"/>
					</g>
				</g>
			</g>

			<g class="cover">
				<use href="#flap" y="5" fill="#103fd2"/>
				<use href="#flap" fill="url(#glass)" stroke="url(#edge)" stroke-width="3"/>
				<path d="M107 264Q108 244 129 244H265Q280 244 293 231L307 217Q317 206 333 206H489Q337 228 260 285T104 385Z" fill="url(#shine)" opacity=".5"/>
				<path d="M108 282 109 261Q110 246 130 246H265Q283 246 295 233L309 219Q319 208 334 208H500"
					stroke="white" stroke-opacity=".55" stroke-width="2" stroke-linecap="round"/>
				<g transform="translate(310 333) skewX(-4)" fill="#fff" filter="url(#tile)">
					<path d="M-44 17 0 39 44 17 48 20Q51 23 46 26L6 47Q0 50-6 47L-46 26Q-51 23-48 20Z" opacity=".65"/>
					<path d="M-44-3 0 19 44-3 48 0Q51 3 46 6L6 27Q0 30-6 27L-46 6Q-51 3-48 0Z" opacity=".84"/>
					<path d="M-46-21-6-42Q0-45 6-42L46-21Q52-18 46-14L6 7Q0 10-6 7L-46-14Q-52-18-46-21Z"/>
				</g>
			</g>
		</g>
	</svg>
</template>

<style scoped>
.folder {
	width: 100%;
	overflow: visible;
	pointer-events: none;
}
@media (prefers-reduced-motion: no-preference) {
	.doc, .cover {
		transform-origin: 300px 415px;
		transition: transform .6s cubic-bezier(.22, 1, .36, 1);
	}
	.doc {
		animation: unpack 1.1s cubic-bezier(.22, 1, .36, 1) backwards;
	}
	.word { --angle: 18deg; }
	.excel { --angle: 0deg; animation-delay: .1s; }
	.powerpoint { --angle: -18deg; animation-delay: .2s; }
	.sparks { animation: glint .8s .55s backwards; }
	@keyframes unpack {
		from { transform: translateY(103px) rotate(var(--angle)) scale(.72); }
	}
	@keyframes glint {
		from { opacity: 0; transform: translateY(10px); }
	}
	@media (hover: hover) {
		.folder { pointer-events: auto; }
		.folder:hover .word { transform: translateY(-12px) rotate(-4deg); }
		.folder:hover .powerpoint { transform: translateY(-12px) rotate(4deg); }
		.folder:hover .excel { transform: translateY(-22px); }
		.folder:hover .cover { transform: scaleY(.94); }
	}
}
</style>
