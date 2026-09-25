import { randomUUID } from 'node:crypto';
import { basename, extname } from 'node:path';

/** Maps common image file extensions to their MIME type. */
const IMAGE_MIME_TYPES: Readonly<Record<string, string>> = {
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.gif': 'image/gif',
    '.bmp': 'image/bmp',
    '.webp': 'image/webp',
};

/** An image to embed as a `multipart/related` part, referenced from HTML via `cid:<contentId>`. */
export interface InlineImagePart {
    readonly contentId: string;
    readonly filename: string;
    readonly contentType: string;
    readonly data: Buffer;
}

/** Builds an inline image part from a file path and its bytes. */
export function inlineImagePartFromFile(path: string, contentId: string, data: Buffer): InlineImagePart {
    return {
        contentId,
        filename: basename(path),
        contentType: IMAGE_MIME_TYPES[extname(path).toLowerCase()] ?? 'application/octet-stream',
        data,
    };
}

/** Error raised when a MIME source has no structure the images can be attached to. */
export class MimeStructureError extends Error {
    constructor(message: string) {
        super(message);
        this.name = 'MimeStructureError';
    }
}

/** Outlook for Mac emits bare CR line endings; other producers use CRLF or LF. */
function detectEol(source: string): string {
    const crlf = source.indexOf('\r\n');
    const cr = source.indexOf('\r');
    const lf = source.indexOf('\n');
    if (crlf !== -1 && crlf === cr)
        return '\r\n';
    if (cr !== -1 && (lf === -1 || cr < lf))
        return '\r';
    return '\n';
}

function escapeRegExp(value: string): string {
    return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

interface HeaderField {
    readonly start: number;
    readonly end: number;
    readonly boundary: string;
}

/**
 * Locates the first `Content-Type: multipart/<subtype>` header field (including
 * folded continuation lines) and extracts its boundary.
 */
function findMultipartField(source: string, eol: string, subtype: string): HeaderField | null {
    const e = escapeRegExp(eol);
    const pattern = new RegExp(`(^|${e})(content-type:[ \\t]*multipart/${subtype}\\b(?:[^\\r\\n]|${e}[ \\t])*)`, 'i');
    const match = pattern.exec(source);
    if (match == null || match[2] == null)
        return null;
    const field = match[2];
    const boundaryMatch = /boundary=(?:"([^"]+)"|([^;\s]+))/i.exec(field);
    const boundary = boundaryMatch?.[1] ?? boundaryMatch?.[2];
    if (boundary == null)
        return null;
    const start = match.index + (match[1]?.length ?? 0);
    return { start, end: start + field.length, boundary };
}

/** Returns the index of the closing delimiter line `--boundary--`, which must start a line. */
function findClosingDelimiter(source: string, eol: string, boundary: string, from: number): number {
    const delimiter = `${eol}--${boundary}--`;
    const index = source.indexOf(delimiter, from);
    return index === -1 ? -1 : index + eol.length;
}

function quoteParam(value: string): string {
    return value.replace(/[\\"\r\n]/g, '_');
}

function renderImagePart(image: InlineImagePart, boundary: string, eol: string): string {
    const base64Lines = image.data.toString('base64').match(/.{1,76}/g) ?? [];
    const filename = quoteParam(image.filename);
    return [
        `--${boundary}`,
        `Content-Type: ${image.contentType}; name="${filename}"`,
        `Content-ID: <${image.contentId}>`,
        `Content-Disposition: inline; filename="${filename}"`,
        'Content-Transfer-Encoding: base64',
        '',
        ...base64Lines,
        '',
    ].join(eol) + eol;
}

/**
 * Adds images as `cid:`-addressable parts of a message's `multipart/related`
 * section, creating that section around the `multipart/alternative` body when
 * the message doesn't have one yet.
 * @throws MimeStructureError when the source has no HTML alternative body.
 */
export function injectInlineImages(source: string, images: readonly InlineImagePart[]): string {
    if (images.length === 0)
        return source;
    const eol = detectEol(source);

    const related = findMultipartField(source, eol, 'related');
    if (related != null) {
        const closing = findClosingDelimiter(source, eol, related.boundary, related.end);
        if (closing === -1)
            throw new MimeStructureError(`Unterminated multipart/related section (boundary ${related.boundary})`);
        const parts = images.map(image => renderImagePart(image, related.boundary, eol)).join('');
        return source.slice(0, closing) + parts + source.slice(closing);
    }

    const alternative = findMultipartField(source, eol, 'alternative');
    if (alternative == null)
        throw new MimeStructureError('Message has no multipart/alternative HTML body to attach inline images to');
    const headerEnd = source.indexOf(eol + eol, alternative.end);
    const closing = findClosingDelimiter(source, eol, alternative.boundary, alternative.end);
    if (headerEnd === -1 || closing === -1)
        throw new MimeStructureError(`Malformed multipart/alternative section (boundary ${alternative.boundary})`);
    const closingLineEnd = closing + `--${alternative.boundary}--`.length;

    const relatedBoundary = `REL_${randomUUID().replace(/-/g, '')}`;
    const bodyStart = headerEnd + 2 * eol.length;
    const parts = images.map(image => renderImagePart(image, relatedBoundary, eol)).join('');
    return source.slice(0, alternative.start)
        + `Content-Type: multipart/related; boundary="${relatedBoundary}"; type="multipart/alternative"`
        + source.slice(alternative.end, bodyStart)
        + `--${relatedBoundary}${eol}`
        + `Content-Type: multipart/alternative; boundary="${alternative.boundary}"${eol}${eol}`
        + source.slice(bodyStart, closingLineEnd)
        + eol + eol
        + parts
        + `--${relatedBoundary}--`
        + source.slice(closingLineEnd);
}
