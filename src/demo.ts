import * as fs from 'fs';
import * as path from 'path';
import { Session, isTextField, TEXT_FIELDS } from './flow';

/**
 * The /demo page of the browser preview: the story card opens already filled in with one story
 * (assets/demo/story.json), for presenting the flow. Demo requests never save anything.
 * Nothing here is used by the Teams bot or by the normal preview page.
 */
export interface DemoStory {
  title?: string;
  program: string;
  whatHappened: string;
  whatChanged: string;
  photo?: { file: string; name?: string; contentType?: string } | null;
  audio?: { file: string; seconds: number; field?: string } | null;
}

export function loadDemo(root: string): DemoStory | null {
  try {
    const d = JSON.parse(fs.readFileSync(path.join(root, 'assets', 'demo', 'story.json'), 'utf8')) as DemoStory;
    if (!d.program || !d.whatHappened || !d.whatChanged) return null;
    const exists = (f?: string) => !!f && fs.existsSync(path.join(root, 'assets', 'demo', path.basename(f)));
    if (d.photo && !exists(d.photo.file)) d.photo = null;
    if (d.audio && !exists(d.audio.file)) d.audio = null;
    return d;
  } catch {
    return null;
  }
}

/** The program list for a demo card: the demo story's program sits right after "Camp" if it is not there already. */
export function demoPrograms(programs: string[], demo: DemoStory): string[] {
  if (programs.includes(demo.program)) return programs;
  const at = programs.indexOf('Camp');
  const list = [...programs];
  list.splice(at >= 0 ? at + 1 : 0, 0, demo.program);
  return list;
}

/** Fills a freshly started session with the demo story: program, both answers, the photo and (if added) the recording. */
export function prefillDemo(s: Session, demo: DemoStory) {
  const url = (f: string) => `/assets/demo/${encodeURIComponent(path.basename(f))}`;
  s.values = {
    program: demo.program,
    whatHappened: demo.whatHappened.slice(0, TEXT_FIELDS.whatHappened.max),
    whatChanged: demo.whatChanged.slice(0, TEXT_FIELDS.whatChanged.max),
  };
  s.files = demo.photo
    ? [{ name: demo.photo.name || path.basename(demo.photo.file), url: url(demo.photo.file), contentType: demo.photo.contentType || 'image/png' }]
    : [];
  s.recordings = {};
  const field = demo.audio?.field ?? 'whatHappened';
  if (demo.audio && isTextField(field)) {
    s.recordings[field] = { url: url(demo.audio.file), seconds: Math.max(0, Math.round(demo.audio.seconds || 0)), text: s.values[field] ?? '' };
  }
}
