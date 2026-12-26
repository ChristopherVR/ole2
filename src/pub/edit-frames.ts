/**
 * Linking text frames, so that a text flows from one into the next.
 *
 * @module pub/edit-frames
 */

import { PROP, setProps } from '../ppt/edit/shape-props.js';
import { objectType, PO } from './contents.js';
import { leaveStory, numberFrames, setFields } from './edit-shapes.js';
import { addStory } from './edit-text.js';
import { ART, clientRecord } from './escher.js';
import { longField, numberOf, withField } from './fields.js';
import { withoutLayout } from './layout.js';
import { setTextFit } from './text-fit.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

const storyOf = (session: PubSession, handle: number): number => {
	const story = objectType(session.object(handle)) === PO.shape ? numberOf(session.fields(handle), SHAPE.story) : undefined;
	return story ?? refusePub('Only shapes with text can be linked');
};
/** Show another story in a frame. */
function showStory(session: PubSession, handle: number, story: number): void {
	const { shape } = session.shape(handle);
	setFields(session, handle, (fields) => withField(fields, SHAPE.story, longField(SHAPE.story, story)));
	setProps(shape, new Map([[PROP.textId, story]]));
	const at = shape.children!.findIndex((node) => node.type === ART.textbox);
	if (at < 0) refusePub('The shape has no text record');
	shape.children![at] = clientRecord(ART.textbox, [longField(1, story)]);
}

/** Let the text of the last frame of a chain continue in `next`, with the frames that follow it. */
export function linkFrames(session: PubSession, handle: number, next: number): void {
	const story = storyOf(session, handle);
	const other = storyOf(session, next);
	if (story === other) refusePub('The frames already show the same text');
	const frames = session.framesOf(story);
	const added = session.framesOf(other);
	if (frames.at(-1) !== handle) refusePub('The frame already continues in another one');
	if (added[0] !== next) refusePub('Another frame already continues in this one');
	const { start, end } = session.quill.stories[session.storyIndex(other)]!;
	if (end - start > 1) refusePub('Only an empty frame can continue the text of another one');
	setTextFit(session, story, 'none');
	added.forEach((frame) => showStory(session, frame, story));
	leaveStory(session, other);
	numberFrames(session, [...frames, ...added]);
	session.quill = withoutLayout(session.quill);
}
/** End the chain behind a frame. The frames that followed get an empty text of their own. */
export function unlinkFrames(session: PubSession, handle: number): void {
	const frames = session.framesOf(storyOf(session, handle));
	const at = frames.indexOf(handle) + 1;
	if (at === frames.length) refusePub('The frame does not continue in another one');
	const story = addStory(session.quill, ['']);
	session.quill = story.quill;
	const rest = frames.slice(at);
	rest.forEach((frame) => showStory(session, frame, story.id));
	numberFrames(session, frames.slice(0, at));
	numberFrames(session, rest);
	session.quill = withoutLayout(session.quill);
}
