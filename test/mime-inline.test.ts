import { describe, it, expect } from 'vitest';
import { exportMessageSource, recreateMessageFromSource, createDraft, sendEmail } from '../src/applescript/scripts.js';
import { inlineImagePartFromFile, injectInlineImages, MimeStructureError } from '../src/utils/mime-inline.js';

const CR = '\r';

const image = inlineImagePartFromFile('/tmp/shots/today.png', 'img1', Buffer.alloc(100, 7));

/** Shapes below mirror sources emitted by Outlook for Mac 16.x (bare CR line endings). */
const alternativeOnly = [
    'Subject: t',
    'Mime-version: 1.0',
    'Content-type: multipart/alternative;',
    '\tboundary="ALT"',
    '',
    '> This message is in MIME format.',
    '',
    '--ALT',
    'Content-type: text/plain; charset="UTF-8"',
    '',
    'Hi',
    '--ALT',
    'Content-type: text/html; charset="UTF-8"',
    'Content-transfer-encoding: quoted-printable',
    '',
    '<p>Hi <img src=3D"cid:img1"></p>',
    '--ALT--',
    '',
].join(CR);

const mixedWithAlternative = [
    'Subject: t',
    'Content-type: multipart/mixed;',
    '\tboundary="MIX"',
    '',
    '--MIX',
    'Content-type: multipart/alternative;',
    '\tboundary="ALT"',
    '',
    '',
    '--ALT',
    'Content-type: text/html',
    '',
    '<p><img src=3D"cid:img1"></p>',
    '--ALT--',
    '',
    '--MIX',
    'Content-type: application/zip; name="logs.zip"',
    'Content-transfer-encoding: base64',
    '',
    'UEsDBA==',
    '--MIX--',
    '',
].join(CR);

const replyWithRelated = [
    'In-Reply-To: <a@b>',
    'Content-type: multipart/mixed;',
    '\tboundary="MIX"',
    '',
    '--MIX',
    'Content-type: multipart/related;',
    '\tboundary="REL"',
    '',
    '--REL',
    'Content-type: multipart/alternative;',
    '\tboundary="ALT"',
    '',
    '--ALT',
    'Content-type: text/html',
    '',
    '<p>new <img src=3D"cid:img1"></p><img src=3D"cid:old">',
    '--ALT--',
    '',
    '--REL',
    'Content-type: image/png; name="old.png"',
    'Content-ID: <old>',
    '',
    'AAAA',
    '--REL--',
    '',
    '--MIX--',
    '',
].join(CR);

function boundaryOf(source: string, subtype: string): string {
    const match = new RegExp(`Content-Type: multipart/${subtype}; boundary="([^"]+)"`).exec(source);
    if (match?.[1] == null)
        throw new Error(`no ${subtype} boundary`);
    return match[1];
}

describe('injectInlineImages', () => {
    it('wraps a top-level multipart/alternative body in a new multipart/related', () => {
        const result = injectInlineImages(alternativeOnly, [image]);
        const rel = boundaryOf(result, 'related');
        expect(result).toContain(`Content-Type: multipart/related; boundary="${rel}"; type="multipart/alternative"${CR}${CR}--${rel}${CR}Content-Type: multipart/alternative; boundary="ALT"${CR}${CR}`);
        expect(result).not.toMatch(/Content-type: multipart\/alternative;\s+boundary/);
        expect(result).toContain(`--ALT--${CR}${CR}--${rel}${CR}Content-Type: image/png; name="today.png"${CR}Content-ID: <img1>${CR}`);
        expect(result.trimEnd().endsWith(`--${rel}--`)).toBe(true);
        expect(result.indexOf('Subject: t')).toBe(0);
    });

    it('wraps a nested multipart/alternative and leaves sibling attachments intact', () => {
        const result = injectInlineImages(mixedWithAlternative, [image]);
        const rel = boundaryOf(result, 'related');
        const relClose = result.indexOf(`--${rel}--`);
        expect(result.indexOf('Content-ID: <img1>')).toBeLessThan(relClose);
        expect(relClose).toBeLessThan(result.indexOf('--MIX\rContent-type: application/zip'));
        expect(result).toContain('--MIX--');
    });

    it('appends parts to an existing multipart/related section without adding another', () => {
        const result = injectInlineImages(replyWithRelated, [image]);
        expect(result.match(/multipart\/related/gi)).toHaveLength(1);
        const newPart = result.indexOf('Content-ID: <img1>');
        expect(newPart).toBeGreaterThan(result.indexOf('Content-ID: <old>'));
        expect(newPart).toBeLessThan(result.indexOf('--REL--'));
        expect(result).toContain('In-Reply-To: <a@b>');
    });

    it('emits base64 in 76-character lines using the source line ending', () => {
        const big = inlineImagePartFromFile('/x/a.jpg', 'big', Buffer.alloc(300, 1));
        const result = injectInlineImages(alternativeOnly.replace(/\r/g, '\r\n'), [big]);
        expect(result).toContain('Content-Type: image/jpeg; name="a.jpg"\r\n');
        const body = result.slice(result.indexOf('base64\r\n\r\n') + 10).split('\r\n');
        expect(body[0]).toHaveLength(76);
        expect(Buffer.from(body.slice(0, 6).join(''), 'base64')).toEqual(Buffer.alloc(300, 1));
    });

    it('returns the source unchanged when there are no images', () => {
        expect(injectInlineImages(alternativeOnly, [])).toBe(alternativeOnly);
    });

    it('rejects sources without an HTML alternative body', () => {
        expect(() => injectInlineImages('Content-type: text/plain\r\rhello', [image])).toThrow(MimeStructureError);
    });
});

describe('MIME source AppleScript templates', () => {
    it('exportMessageSource writes the source as UTF-8 outside the Outlook tell block', () => {
        const script = exportMessageSource(42, '/tmp/w/original.eml');
        expect(script).toContain('set src to source of message id 42');
        expect(script).toContain('write src to fileRef as «class utf8»');
        expect(script.indexOf('end tell')).toBeLessThan(script.indexOf('open for access'));
    });

    it('recreateMessageFromSource creates from source, deletes the old draft, and only sends when asked', () => {
        const draft = recreateMessageFromSource(42, '/tmp/w/patched.eml', false);
        expect(draft).toContain('make new outgoing message with properties {source:src}');
        expect(draft).toContain('delete (message id 42)');
        expect(draft).not.toContain('send newMessage');
        expect(recreateMessageFromSource(42, '/tmp/w/patched.eml', true)).toContain('send newMessage');
    });

    it('sendEmail/createDraft templates no longer reference the nonexistent content id property', () => {
        const params = { to: ['a@b.c'], subject: 's', body: '<img src="cid:x">', bodyType: 'html' as const };
        expect(sendEmail(params)).not.toContain('content id');
        expect(createDraft(params)).not.toContain('content id');
    });
});
