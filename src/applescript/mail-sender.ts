import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { executeAppleScriptOrThrow } from './executor.js';
import * as scripts from './scripts.js';
import { parseSendEmailResult } from './parser.js';
import { AppleScriptError, AttachmentNotFoundError, MailSendError, ValidationError } from '../utils/errors.js';
import { inlineImagePartFromFile, injectInlineImages, MimeStructureError } from '../utils/mime-inline.js';

/** Reply drafts can carry a multi-megabyte quoted thread through `source`. */
const MIME_SOURCE_TIMEOUT_MS = 120_000;

function assertFilesExist(files: readonly { readonly path: string }[] | undefined): void {
    for (const file of files ?? []) {
        if (!existsSync(file.path)) {
            throw new AttachmentNotFoundError(file.path);
        }
    }
}

function assertInlineImagesUsable(params: { readonly bodyType: 'plain' | 'html'; readonly inlineImages?: readonly InlineImage[] }): void {
    if (params.inlineImages == null || params.inlineImages.length === 0)
        return;
    if (params.bodyType !== 'html')
        throw new ValidationError('inline_images require body_type "html" with <img src="cid:..."> references');
    assertFilesExist(params.inlineImages);
}

function runSendScript(script: string, operation: string, timeoutMs?: number): SentEmail {
    const output = executeAppleScriptOrThrow(script, timeoutMs != null ? { timeoutMs } : {});
    const result = parseSendEmailResult(output);
    if (result == null) {
        throw new AppleScriptError(`Failed to parse ${operation} response`);
    }
    if (!result.success) {
        throw new MailSendError(result.error ?? 'Unknown error');
    }
    return {
        messageId: result.messageId ?? '',
        sentAt: result.sentAt ?? '',
    };
}

/**
 * Rebuilds a draft with the images embedded as `multipart/related` parts, so
 * `cid:` references in its HTML body render inline.
 *
 * Outlook's AppleScript attachment class has no content-id property, so the
 * draft's MIME source is exported, patched, and fed back through
 * `make new outgoing message with properties {source:...}`.
 */
function embedInlineImagesInDraft(draftId: string, inlineImages: readonly InlineImage[], send: boolean): SentEmail {
    const messageId = Number(draftId);
    if (!Number.isInteger(messageId)) {
        throw new AppleScriptError(`Unexpected draft id "${draftId}"`);
    }
    const workDir = mkdtempSync(join(tmpdir(), 'outlook-inline-'));
    try {
        const originalPath = join(workDir, 'original.eml');
        const patchedPath = join(workDir, 'patched.eml');
        runSendScript(scripts.exportMessageSource(messageId, originalPath), 'export message source', MIME_SOURCE_TIMEOUT_MS);
        const parts = inlineImages.map(image => inlineImagePartFromFile(image.path, image.contentId, readFileSync(image.path)));
        let patched: string;
        try {
            patched = injectInlineImages(readFileSync(originalPath, 'utf8'), parts);
        }
        catch (error) {
            if (error instanceof MimeStructureError)
                throw new MailSendError(`Cannot embed inline images: ${error.message}`);
            throw error;
        }
        writeFileSync(patchedPath, patched, 'utf8');
        return runSendScript(scripts.recreateMessageFromSource(messageId, patchedPath, send), 'recreate message from source', MIME_SOURCE_TIMEOUT_MS);
    }
    finally {
        rmSync(workDir, { recursive: true, force: true });
    }
}

/** A file attachment identified by its filesystem path and optional display name. */
export interface Attachment {
    readonly path: string;
    readonly name?: string;
}

/** An inline image embedded in an HTML email body, referenced by content ID. */
export interface InlineImage {
    readonly path: string;
    readonly contentId: string;
}

/** Re-export reply parameters used by this sender. */
export type ReplyEmailParams = scripts.ReplyEmailParams;
/**
 * Input parameters for creating a reply-all draft. `inlineImages` are
 * referenced from an HTML `body` via `cid:<contentId>`.
 */
export interface ReplyAllEmailAsDraftParams extends scripts.ReplyAllEmailAsDraftParams {
    readonly inlineImages?: readonly InlineImage[];
}

/** Input parameters for composing and sending an email. */
export interface MailSenderParams {
    readonly to: readonly string[];
    readonly subject: string;
    readonly body: string;
    readonly bodyType: 'plain' | 'html';
    readonly cc?: readonly string[];
    readonly bcc?: readonly string[];
    readonly replyTo?: string;
    readonly attachments?: readonly Attachment[];
    readonly inlineImages?: readonly InlineImage[];
    readonly accountId?: number;
}

/** Metadata returned after an email is successfully sent. */
export interface SentEmail {
    readonly messageId: string;
    readonly sentAt: string;
}

/** Contract for sending email through Outlook. */
export interface IMailSender {
    /** Composes and sends an email with the given parameters. */
    sendEmail(params: MailSenderParams): SentEmail;
    /** Composes and sends a reply to an existing email. */
    replyEmail(params: scripts.ReplyEmailParams): SentEmail;
    /** Creates a reply-all draft for an existing email. */
    replyAllEmailAsDraft(params: ReplyAllEmailAsDraftParams): SentEmail;
    /** Creates a new outgoing message draft and saves it without sending. */
    createDraft(params: MailSenderParams): { draftId: string };
}

/** Sends email through Outlook via AppleScript. */
export class AppleScriptMailSender implements IMailSender {
    /**
     * Validates attachment paths, builds the send-email AppleScript, executes
     * it, and parses the result. With inline images, the message is first
     * saved as a draft so its MIME source can be patched before sending.
     * @param params - Email composition parameters (recipients, body, attachments, etc.).
     * @returns The sent message's ID and timestamp.
     * @throws AttachmentNotFoundError if any attachment or inline image path does not exist.
     * @throws ValidationError if inline images are given with a plain-text body.
     * @throws MailSendError if Outlook reports a send failure.
     */
    sendEmail(params: MailSenderParams): SentEmail {
        assertFilesExist(params.attachments);
        assertInlineImagesUsable(params);
        if (params.inlineImages != null && params.inlineImages.length > 0) {
            const { draftId } = this.createPlainDraft(params);
            return embedInlineImagesInDraft(draftId, params.inlineImages, true);
        }
        return runSendScript(scripts.sendEmail(toScriptParams(params)), 'send email');
    }

    /**
     * Sends a reply to an existing email via AppleScript.
     * @param params - Contains the source message ID and reply body/type.
     * @returns The sent reply's message ID and timestamp.
     * @throws MailSendError if Outlook reports a send failure.
     */
    replyEmail(params: scripts.ReplyEmailParams): SentEmail {
        return runSendScript(scripts.replyEmail(params), 'reply email');
    }

    /**
     * Creates a reply-all draft for an existing email via AppleScript.
     * @param params - Contains the source message ID, reply body/type, attachments and inline images.
     * @returns The saved draft message ID.
     * @throws AttachmentNotFoundError if any attachment or inline image path does not exist.
     * @throws ValidationError if inline images are given with a plain-text body.
     * @throws MailSendError if Outlook reports a failure or the draft cannot be saved.
     */
    replyAllEmailAsDraft(params: ReplyAllEmailAsDraftParams): SentEmail {
        assertFilesExist(params.attachments);
        assertInlineImagesUsable(params);
        const draft = runSendScript(scripts.replyAllEmailAsDraft({
            messageId: params.messageId,
            body: params.body,
            bodyType: params.bodyType,
            ...(params.attachments != null ? { attachments: params.attachments } : {}),
        }), 'reply-all draft');
        if (params.inlineImages == null || params.inlineImages.length === 0)
            return draft;
        const rebuilt = embedInlineImagesInDraft(draft.messageId, params.inlineImages, false);
        return { messageId: rebuilt.messageId, sentAt: draft.sentAt };
    }

    /**
     * Creates a new outgoing message draft and saves it to the Drafts folder.
     * @param params - Email composition parameters (same as sendEmail).
     * @returns The saved draft's message ID.
     * @throws AttachmentNotFoundError if any attachment or inline image path does not exist.
     * @throws ValidationError if inline images are given with a plain-text body.
     * @throws MailSendError if Outlook reports a failure saving the draft.
     */
    createDraft(params: MailSenderParams): { draftId: string } {
        assertFilesExist(params.attachments);
        assertInlineImagesUsable(params);
        const draft = this.createPlainDraft(params);
        if (params.inlineImages == null || params.inlineImages.length === 0)
            return draft;
        return { draftId: embedInlineImagesInDraft(draft.draftId, params.inlineImages, false).messageId };
    }

    private createPlainDraft(params: MailSenderParams): { draftId: string } {
        const { messageId } = runSendScript(scripts.createDraft(toScriptParams(params)), 'create draft');
        return { draftId: messageId };
    }
}

function toScriptParams(params: MailSenderParams): scripts.SendEmailParams {
    let scriptParams: scripts.SendEmailParams = {
        to: params.to,
        subject: params.subject,
        body: params.body,
        bodyType: params.bodyType,
    };
    if (params.cc != null)
        scriptParams = { ...scriptParams, cc: params.cc };
    if (params.bcc != null)
        scriptParams = { ...scriptParams, bcc: params.bcc };
    if (params.replyTo != null)
        scriptParams = { ...scriptParams, replyTo: params.replyTo };
    if (params.attachments != null)
        scriptParams = { ...scriptParams, attachments: params.attachments };
    if (params.accountId != null)
        scriptParams = { ...scriptParams, accountId: params.accountId };
    return scriptParams;
}

/** Creates a new AppleScriptMailSender instance. */
export function createMailSender(): IMailSender {
    return new AppleScriptMailSender();
}
