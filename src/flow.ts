/**
 * The conversation as a small state machine. No Teams or SharePoint code in here,
 * so the same file runs in Teams, in the local terminal, and in the tests.
 *
 * One live story card: program, what happened and what changed sit on the card
 * together. Nothing the worker has picked or typed ever disappears: the card is
 * updated in place (form -> review -> sent) and keeps showing the story.
 */

export interface FileRef {
  name: string;
  url: string;
  contentType?: string;
}

/** Most photos one story can carry. */
export const MAX_FILES = 10;

export type FileKind = 'photo' | 'video' | 'audio' | 'file';

/** Shown for the "Other" program. The stored value stays "Other". */
export const OTHER_LABEL = 'Other (specify what program and what happened)';

/** Only photos can be attached. */
export const isPhoto = (f: FileRef) => fileKind(f) === 'photo';

/** What to call an attachment on the card. */
export function fileKind(f: FileRef): FileKind {
  const t = (f.contentType ?? '').toLowerCase();
  const n = f.name.toLowerCase();
  if (t.startsWith('image/') || /\.(jpe?g|png|gif|heic|heif|webp|bmp)$/.test(n) || /^(jpe?g|png|gif|heic|webp)$/.test(t)) return 'photo';
  if (t.startsWith('video/') || /\.(mp4|mov|m4v|avi|mkv|webm)$/.test(n) || /^(mp4|mov|m4v|webm)$/.test(t)) return 'video';
  if (t.startsWith('audio/') || /\.(mp3|m4a|wav|aac|ogg)$/.test(n) || /^(mp3|m4a|wav)$/.test(t)) return 'audio';
  return 'file';
}

/** A complete, validated story. This is what gets saved. */
export interface Draft {
  program: string;
  whatHappened: string;
  whatChanged: string;
  files: FileRef[];
  startedAt: number;
  /** Voice answers the words came from, per story box. Stores that keep audio save these too. */
  recordings: Recordings;
  /** The worker's own choice: the Foundation may share their voice telling this story on public platforms such as YouTube. */
  voiceConsent: boolean;
}

export interface Values {
  program?: string;
  whatHappened?: string;
  whatChanged?: string;
}

export type Phase = 'idle' | 'form' | 'review' | 'sent';

export interface Session {
  phase: Phase;
  values: Values;
  files: FileRef[];
  startedAt: number;
  error?: string;
  errorField?: keyof Values;
  /** Show the hello line above the very first card. */
  greeting: boolean;
  /** The worker ticked the permission box on the review card. Cleared whenever the story goes back to the form. */
  consent: boolean;
  /** The optional box below it: the worker agrees their voice can be shared publicly. Unticked means no. */
  voiceConsent: boolean;
  /** The latest voice recording for each story box, so the worker can play it back. */
  recordings: Recordings;
}

/** A voice answer for one story box: where the audio is, how long it is, and the words it gave. */
export interface Recording {
  url: string;
  seconds: number;
  text: string;
}
export type Recordings = Partial<Record<TextField, Recording>>;

/** Everything needed to draw the card. */
export interface View {
  kind: 'form' | 'review' | 'sent';
  values: Values;
  files: FileRef[];
  startedAt: number;
  error?: string;
  errorField?: keyof Values;
  greeting: boolean;
  consent: boolean;
  voiceConsent: boolean;
  recordings: Recordings;
  programs: string[];
}

/**
 * The story the review card's Edit and Submit buttons carry. The server can forget a session
 * between two taps (a restart, or a fresh serverless instance on Vercel) while the card is still
 * on screen, so the buttons bring the story back with them.
 */
export interface CarriedStory {
  values: Values;
  files: FileRef[];
  startedAt: number;
  recordings?: Recordings;
}

/** The two story boxes on the form. A voice recording can fill either one. */
export type TextField = 'whatHappened' | 'whatChanged';
export const TEXT_FIELDS: Record<TextField, { label: string; placeholder: string; max: number }> = {
  whatHappened: { label: 'What happened?', placeholder: 'Tell us about the impact moment', max: 1500 },
  whatChanged: { label: 'What changed for the child or family?', placeholder: 'Tell us a story (4-5 sentences work great).', max: 1000 },
};
export const isTextField = (f: unknown): f is TextField => f === 'whatHappened' || f === 'whatChanged';

export type Event =
  | { type: 'start' }
  | { type: 'again' }
  | { type: 'startOver' }
  | { type: 'cancel' }
  | { type: 'help' }
  | { type: 'review'; values: Values }
  | { type: 'edit'; story?: CarriedStory }
  /**
   * `consent` is the permission box on the review card. Nothing is saved without it.
   * `voiceConsent` is the optional box for sharing the worker's voice publicly; the story is saved either way.
   */
  | { type: 'send'; story?: CarriedStory; consent?: boolean; voiceConsent?: boolean }
  /** One or more attachments. `values` is what is typed on the card right now, when the caller can read it. */
  | { type: 'file'; files: FileRef[]; values?: Values }
  | { type: 'removeFile'; index: number; values?: Values }
  /** Words from a voice recording, added to one story box. `audio` is the recording itself, for playing back. */
  | { type: 'voice'; field: TextField; text: string; audio?: { url: string; seconds: number }; values?: Values }
  | { type: 'text'; text: string };

export interface Out {
  /** Draw or update the story card with this. */
  view?: View;
  /** True when a fresh card message should be sent instead of updating the old one. */
  newMessage?: boolean;
  /** A short plain message to send. */
  say?: string;
  /** Set once, when the worker taps Send. The caller saves it. */
  submit?: Draft;
}

export const PRIVACY_NOTE = 'Please leave out names and identifying details.';
export const CONSENT_LABEL =
  'I have permission to share this story. The child, family or person it is about (or their parent or guardian) agreed that the Foundation can use it.';
/** The worker's personal consent, separate from the family's: optional, and the story is sent either way. */
export const VOICE_CONSENT_LABEL =
  'I agree that the Foundation can share recordings of my voice telling this story on public platforms, such as YouTube.';
export const CONSENT_NEEDED = 'Please tick the permission box before you submit. Nothing has been sent.';
export const GREETING = 'Hi, I am Bear Friends Stories. Share a story in about two minutes. ' + PRIVACY_NOTE;

const REMINDER = 'Your story card is above. Fill it in there, or say "start over".';
const ALREADY_SENT = 'That story was already sent. Tap "Share another story" to start a new one.';

export const newSession = (): Session => ({
  phase: 'idle', values: {}, files: [], startedAt: 0, greeting: false, consent: false, voiceConsent: false, recordings: {},
});

/**
 * A light first check, not a guarantee. It catches the obvious (email, phone,
 * links, postal codes, "my name is ...") so the worker can fix it before it is saved.
 * The real safeguard is the human review of every story before it is used.
 */
export function findIdentifyingDetail(text: string): string | null {
  if (/[\w.+-]+@[\w-]+\.[\w.-]+/.test(text)) return 'an email address';
  if (/(?:\+?\d[\s().-]?){7,}/.test(text)) return 'a phone number';
  if (/https?:\/\/|www\./i.test(text)) return 'a link';
  if (/\b[A-Za-z]\d[A-Za-z][ -]?\d[A-Za-z]\d\b/.test(text)) return 'a postal code';
  if (/\b(?:[Mm]y|[Hh]is|[Hh]er|[Tt]heir|[Oo]ur) name is\s+[A-Z][a-z]+|\b(?:named|called|[Nn]amed|[Cc]alled)\s+[A-Z][a-z]+/.test(text)) return 'a name';
  return null;
}

export function viewOf(s: Session, programs: string[]): View {
  return {
    kind: s.phase === 'review' ? 'review' : s.phase === 'sent' ? 'sent' : 'form',
    values: { ...s.values },
    files: [...s.files],
    startedAt: s.startedAt,
    error: s.error,
    errorField: s.errorField,
    greeting: s.greeting && s.phase === 'form',
    consent: s.consent,
    voiceConsent: s.voiceConsent,
    recordings: { ...s.recordings },
    programs,
  };
}

function begin(s: Session, now: number, greeting: boolean) {
  s.phase = 'form';
  s.values = {};
  s.files = [];
  s.error = undefined;
  s.errorField = undefined;
  s.startedAt = now;
  s.greeting = greeting;
  s.consent = false;
  s.voiceConsent = false;
  s.recordings = {};
}

/** A recording as the card or a client sent it back, or undefined if it is not well formed. */
function recordingFrom(r: unknown, text: string): Recording | undefined {
  const x = r as { url?: unknown; seconds?: unknown } | undefined;
  if (!x || typeof x.url !== 'string' || !x.url || x.url.length > 300 || typeof x.seconds !== 'number' || !Number.isFinite(x.seconds)) return undefined;
  return { url: x.url, seconds: Math.min(3600, Math.max(0, Math.round(x.seconds))), text };
}

const clean = (v?: string) => (v ?? '').trim();

/** Turns a typed message into an event. Tapping the card sends events directly. */
export function parseText(text: string): Event {
  const t = clean(text).toLowerCase().replace(/[.!]+$/, '');
  if (['start over', 'restart', 'new story'].includes(t)) return { type: 'startOver' };
  if (['cancel', 'stop', 'quit', 'exit'].includes(t)) return { type: 'cancel' };
  if (t === 'help') return { type: 'help' };
  return { type: 'text', text };
}

/** Keeps what the worker has typed so far, without checking it. */
function keepTyped(s: Session, v: Values) {
  s.values = {
    program: clean(v.program) || undefined,
    whatHappened: v.whatHappened?.trim() ? v.whatHappened : undefined,
    whatChanged: v.whatChanged?.trim() ? v.whatChanged : undefined,
  };
  s.error = undefined;
  s.errorField = undefined;
}

/**
 * Puts a forgotten session back from the story a review card carried, ready for review.
 * The data comes back from the client, so only well-formed parts are kept.
 */
function restore(s: Session, story: CarriedStory, now: number) {
  const str = (x: unknown) => (typeof x === 'string' ? x : undefined);
  const v = (story.values ?? {}) as Record<string, unknown>;
  begin(s, Number.isFinite(story.startedAt) ? story.startedAt : now, false);
  keepTyped(s, { program: str(v.program), whatHappened: str(v.whatHappened), whatChanged: str(v.whatChanged) });
  s.files = (Array.isArray(story.files) ? story.files : [])
    .filter((f) => f && typeof f.url === 'string' && typeof f.name === 'string' && isPhoto(f))
    .slice(0, MAX_FILES)
    .map((f) => ({ name: f.name, url: f.url, contentType: str(f.contentType) }));
  const recs = (story.recordings ?? {}) as Record<string, { text?: unknown } | undefined>;
  for (const f of Object.keys(TEXT_FIELDS) as TextField[]) {
    const r = recordingFrom(recs[f], str(recs[f]?.text) ?? '');
    if (r) s.recordings[f] = r;
  }
  s.phase = 'review';
}

const carried = (story: unknown): story is CarriedStory => !!story && typeof story === 'object';

export function step(s: Session, e: Event, programs: string[], now: number = Date.now()): Out {
  const draw = (newMessage = false): Out => ({ view: viewOf(s, programs), newMessage });

  switch (e.type) {
    case 'help':
      return {
        say:
          'I help you share a short story about a child or family, in about two minutes. ' +
          'Nothing is used until the Foundation team has reviewed it. Say "start over" to begin again, or "cancel" to stop.',
      };

    case 'cancel':
      s.phase = 'idle';
      s.values = {};
      s.files = [];
      s.recordings = {};
      s.error = undefined;
      return { say: 'No problem. Nothing was saved. Message me whenever you are ready.' };

    case 'start':
    case 'text':
      if (s.phase === 'form' || s.phase === 'review') return { say: REMINDER };
      begin(s, now, true);
      return draw(true);

    case 'again':
      begin(s, now, false);
      return draw(true);

    case 'startOver':
      begin(s, now, false);
      return draw(false);

    case 'review': {
      if (s.phase === 'sent') return { say: ALREADY_SENT };
      if (s.phase === 'idle') begin(s, now, false);
      const v = e.values;
      s.values = {
        program: clean(v.program) || undefined,
        whatHappened: clean(v.whatHappened) || undefined,
        whatChanged: clean(v.whatChanged) || undefined,
      };
      s.error = undefined;
      s.errorField = undefined;
      s.consent = false;
      s.voiceConsent = false;

      const fail = (msg: string, field: keyof Values): Out => {
        s.phase = 'form';
        s.error = msg;
        s.errorField = field;
        return draw();
      };
      if (!s.values.program || !programs.includes(s.values.program)) return fail('Please choose a program.', 'program');
      if (!s.values.whatHappened) return fail('Please say what happened.', 'whatHappened');
      if (!s.values.whatChanged) return fail('Please say what changed for the child or family.', 'whatChanged');
      for (const field of ['whatHappened', 'whatChanged'] as const) {
        const found = findIdentifyingDetail(s.values[field]!);
        if (found) {
          return fail(
            `That looks like it may include ${found}. Please remove it and try again. Nothing has been saved.`,
            field,
          );
        }
      }
      s.phase = 'review';
      return draw();
    }

    case 'edit':
      if (s.phase === 'sent') return { say: ALREADY_SENT };
      if (s.phase === 'idle') {
        if (!carried(e.story)) return { say: 'Say hi and I will open a story card for you.' };
        restore(s, e.story, now);
      }
      s.phase = 'form';
      s.consent = false; // a changed story needs the permission box ticked again
      s.voiceConsent = false;
      s.error = undefined;
      s.errorField = undefined;
      return draw();

    case 'file': {
      if (s.phase !== 'form' && s.phase !== 'review') return { say: 'Open a story card first (say hi), then attach your photos.' };
      if (e.values && s.phase === 'form') keepTyped(s, e.values);
      const have = new Set(s.files.map((f) => f.url));
      let added = 0;
      let skipped = 0;
      let notPhotos = 0;
      for (const f of e.files) {
        if (!isPhoto(f)) { notPhotos++; continue; }
        if (have.has(f.url)) continue;
        if (s.files.length >= MAX_FILES) { skipped++; continue; }
        s.files.push(f);
        have.add(f.url);
        added++;
      }
      const notes: string[] = [];
      if (skipped) notes.push(`Only ${MAX_FILES} photos fit on one story, so ${skipped} were left out.`);
      if (notPhotos) notes.push('Only photos can be added, so ' + (notPhotos === 1 ? 'one file was' : `${notPhotos} files were`) + ' left out.');
      const note = notes.length ? notes.join(' ') : undefined;
      // The card can only be redrawn without losing typed text when we know what was typed.
      if (s.phase === 'review' || e.values) return { ...draw(), say: note };
      return {
        say: note ?? `Added ${added || 'your'} photo${added === 1 ? '' : 's'}: ${s.files.length} so far. They will show on your card when you tap Review story.`,
      };
    }

    case 'voice': {
      if (s.phase === 'review') return { say: 'Tap Edit to change your story, then record again.' };
      if (s.phase !== 'form') return { say: 'Open a story card first (say hi), then record your answer.' };
      if (!isTextField(e.field)) return {};
      if (e.values) keepTyped(s, e.values);
      const said = clean(e.text);
      if (!said) return { ...draw(), say: 'I could not hear any words in that recording. Please try again, or type instead.' };
      const box = clean(s.values[e.field]);
      const last = s.recordings[e.field];
      // Recording again replaces the words the last recording gave, while they are still in the box
      // unchanged. Otherwise (first recording, or the worker edited them) the words are added at the end.
      let next = last?.text && box.includes(last.text) ? box.replace(last.text, () => said) : box ? `${box}\n${said}` : said;
      const { max } = TEXT_FIELDS[e.field];
      let say: string | undefined;
      if (next.length > max) {
        next = next.slice(0, max);
        say = `That was more than the box holds (${max} characters), so the end was cut off. Please check it.`;
      }
      s.values[e.field] = next;
      const rec = recordingFrom(e.audio, said);
      if (rec) s.recordings[e.field] = rec;
      else delete s.recordings[e.field];
      return { ...draw(), say };
    }

    case 'removeFile': {
      if (s.phase !== 'form' && s.phase !== 'review') return {};
      if (e.values && s.phase === 'form') keepTyped(s, e.values);
      if (e.index >= 0 && e.index < s.files.length) s.files.splice(e.index, 1);
      return draw();
    }

    case 'send': {
      if (s.phase === 'sent') return { say: ALREADY_SENT };
      if (s.phase === 'idle' && carried(e.story)) {
        restore(s, e.story, now);
        // Check it again exactly as Review does: a story is never saved unchecked.
        const checked = step(s, { type: 'review', values: s.values }, programs, now);
        if (checked.view?.kind !== 'review') return checked;
      }
      if (s.phase !== 'review') return { say: 'Please review your story first.' };
      // Kept even when the permission box is missing, so the card comes back with the worker's choice.
      s.voiceConsent = e.voiceConsent === true;
      if (e.consent !== true) {
        s.consent = false;
        s.error = CONSENT_NEEDED;
        s.errorField = undefined;
        return draw();
      }
      s.consent = true;
      s.error = undefined;
      const draft: Draft = {
        program: s.values.program!,
        whatHappened: s.values.whatHappened!,
        whatChanged: s.values.whatChanged!,
        files: [...s.files],
        startedAt: s.startedAt,
        recordings: { ...s.recordings },
        voiceConsent: s.voiceConsent,
      };
      s.phase = 'sent';
      return { ...draw(), submit: draft };
    }
  }
}
