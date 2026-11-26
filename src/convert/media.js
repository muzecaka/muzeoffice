// Video & audio conversion in the browser with Mediabunny (MPL-2.0), using the device's
// built-in (often hardware-accelerated) WebCodecs encoders. Nothing is uploaded.

export const VIDEO_OUT = ['mp4', 'webm', 'mov', 'mkv'];
// FLAC can be read but not written: browsers don't provide a FLAC encoder (use WAV for lossless).
export const AUDIO_OUT = ['mp3', 'wav', 'ogg', 'm4a'];
export const MEDIA_MIME = {
  mp4: 'video/mp4', webm: 'video/webm', mov: 'video/quicktime', mkv: 'video/x-matroska',
  mp3: 'audio/mpeg', wav: 'audio/wav', ogg: 'audio/ogg', m4a: 'audio/mp4', flac: 'audio/flac',
};

let mb = null;
async function lib() {
  mb ||= await import('mediabunny');
  return mb;
}

/** Duration (s) and video size of a media file, for the converter UI. */
export async function probe(file) {
  const MB = await lib();
  const input = new MB.Input({ source: new MB.BlobSource(file), formats: MB.ALL_FORMATS });
  try {
    const duration = await input.computeDuration();
    const v = await input.getPrimaryVideoTrack();
    const a = await input.getPrimaryAudioTrack();
    return { duration, width: v?.displayWidth, height: v?.displayHeight, hasVideo: !!v, hasAudio: !!a };
  } finally { input.dispose?.(); }
}

const fmtTime = (s) => { s = Math.max(0, s); const m = Math.floor(s / 60); return `${m}:${String(Math.floor(s % 60)).padStart(2, '0')}`; };
export { fmtTime };

/** Parses "1:23", "83" or "1:02:03" into seconds. */
export function parseTime(t) {
  if (t == null || String(t).trim() === '') return undefined;
  const parts = String(t).trim().split(':').map(Number);
  if (parts.some((n) => Number.isNaN(n))) return undefined;
  return parts.reduce((acc, n) => acc * 60 + n, 0);
}

/**
 * Converts one media file.
 * opts: { height, quality: 'high'|'medium'|'low', removeAudio, audioBitrate (kbps), mono, start, end }
 */
export async function convertMedia(file, target, opts = {}, onProgress) {
  const MB = await lib();
  if (target === 'mp3' && !(await MB.canEncodeAudio('mp3'))) {
    const { registerMp3Encoder } = await import('@mediabunny/mp3-encoder');
    registerMp3Encoder();
  }
  const FORMAT = {
    mp4: () => new MB.Mp4OutputFormat(), m4a: () => new MB.Mp4OutputFormat(), mov: () => new MB.MovOutputFormat(),
    webm: () => new MB.WebMOutputFormat(), mkv: () => new MB.MkvOutputFormat(), mp3: () => new MB.Mp3OutputFormat(),
    wav: () => new MB.WavOutputFormat(), ogg: () => new MB.OggOutputFormat(), flac: () => new MB.FlacOutputFormat(),
  };
  if (!FORMAT[target]) throw new Error(`Can't convert to .${target}`);
  const input = new MB.Input({ source: new MB.BlobSource(file), formats: MB.ALL_FORMATS });
  const output = new MB.Output({ format: FORMAT[target](), target: new MB.BufferTarget() });
  const audioOnly = AUDIO_OUT.includes(target);
  const Q = { high: MB.QUALITY_HIGH, medium: MB.QUALITY_MEDIUM, low: MB.QUALITY_LOW };

  // MP4 / MOV / M4A use H.264 + AAC so the files play everywhere (phones, TVs, Windows, QuickTime).
  const compat = ['mp4', 'mov', 'm4a'].includes(target);
  const vCodec = compat && (await MB.canEncodeVideo('avc')) ? 'avc' : undefined;
  const aCodec = compat && (await MB.canEncodeAudio('aac')) ? 'aac' : undefined;
  const video = audioOnly ? { discard: true } : {
    ...(vCodec ? { codec: vCodec } : {}),
    ...(opts.height ? { height: opts.height, fit: 'contain' } : {}),
    ...(opts.quality && opts.quality !== 'original' ? { bitrate: Q[opts.quality] } : {}),
  };
  const audio = opts.removeAudio && !audioOnly ? { discard: true } : {
    ...(aCodec ? { codec: aCodec } : {}),
    ...(opts.audioBitrate && !['wav', 'flac'].includes(target) ? { bitrate: opts.audioBitrate * 1000 } : {}),
    ...(opts.mono ? { numberOfChannels: 1 } : {}),
  };
  const trim = {};
  if (opts.start != null) trim.start = opts.start;
  if (opts.end != null) trim.end = opts.end;

  let conversion;
  try {
    conversion = await MB.Conversion.init({ input, output, video, audio, ...(Object.keys(trim).length ? { trim } : {}) });
  } catch (err) {
    throw new Error(friendly(err, file));
  }
  if (!conversion.isValid) {
    const why = conversion.discardedTracks.map((d) => `${d.track.type} (${d.reason})`).join(', ');
    throw new Error(`This browser can't convert this file to .${target}${why ? `: ${why.replace(/_/g, ' ')}` : ''}. Try another format, such as ${audioOnly ? 'WAV or OGG' : 'WebM'}.`);
  }
  if (audioOnly && !conversion.utilizedTracks.some((t) => t.type === 'audio')) throw new Error('This file has no sound to convert');
  conversion.onProgress = (p) => onProgress?.(p);
  try {
    await conversion.execute();
  } catch (err) {
    throw new Error(friendly(err, file));
  }
  input.dispose?.();
  return new Blob([output.target.buffer], { type: MEDIA_MIME[target] });
}

function friendly(err, file) {
  const msg = String(err?.message || err);
  if (/invalid|incomplete|corrupt|truncat|no segment|unexpected end/i.test(msg)) return `"${file.name}" seems to be damaged or incomplete, so it can't be converted. Try re-saving or re-downloading it.`;
  if (/unsupported|not supported|unknown|could not|format/i.test(msg)) return `"${file.name}" uses a format this browser can't read (${msg}). Supported: MP4, MOV, WebM, MKV, MP3, WAV, OGG, M4A/AAC, FLAC.`;
  return msg;
}
