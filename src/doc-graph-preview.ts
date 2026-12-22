/**
 * Draws the picture that stands in the text for a Microsoft Graph chart.
 *
 * @module doc-graph-preview
 */
import { drawGraphChart } from './chart-picture/index.js';

/** An enhanced metafile of the chart, or undefined for a chart that cannot be drawn. */
export function graphPreview(stream: Uint8Array, widthTwips: number, heightTwips: number): Uint8Array | undefined {
	try {
		return drawGraphChart(stream, { width: widthTwips / 20, height: heightTwips / 20 });
	} catch {
		// The chart itself is valid; it only goes without a new picture.
		return undefined;
	}
}
