/**
 * --preset mail-lean: a read-only mail surface for agents that pay per token.
 *
 * The preset keeps the three mail read endpoints (list-mail-messages,
 * get-mail-message, list-mail-folders), so login scopes, allowed scopes and the
 * account selector work as for any Graph tool. What changes is what the model
 * sees: a one-line description, a handful of parameters, and a compact result
 * instead of the raw Graph JSON.
 *
 * - list-mail-messages: { messages: [{ id, subject, from, received, isRead,
 *   hasAttachments, preview, webLink }], next? }, newest first.
 * - get-mail-message: the same fields plus to/cc and body, the body as plain
 *   text with quoted reply history and a delimited signature cut, capped.
 * - list-mail-folders: [{ id, name, unread, total, children? }].
 *
 * Graph is asked for text bodies (Prefer: outlook.body-content-type="text"); an
 * HTML body that comes back anyway goes through htmlToText(). Cleaning of the
 * text (quoted history, wrapped links, invisible padding) is cleanMailText()
 * from mail-text.ts, the same as read-mail-text.
 */
import { parseFragment } from 'parse5';
import { z } from 'zod';
import { cleanMailText, cutText, isForwardSubject, PREFER_TEXT_BODY } from './mail-text.js';

export const MAIL_LEAN_PRESET = 'mail-lean';

export const LEAN_BODY_CHARS_ENV = 'MS365_MCP_LEAN_BODY_CHARS';
export const LEAN_PREVIEW_CHARS_ENV = 'MS365_MCP_LEAN_PREVIEW_CHARS';
export const LEAN_DEFAULT_BODY_CHARS = 4_000;
export const LEAN_DEFAULT_PREVIEW_CHARS = 160;
export const LEAN_MAX_BODY_CHARS = 100_000;
export const LEAN_DEFAULT_TOP = 20;
export const LEAN_MAX_TOP = 50;
const LEAN_MAX_RECIPIENTS = 10;

const LIST_SELECT = 'id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview,webLink';
const GET_SELECT =
  'id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,hasAttachments,webLink,body';
const FOLDER_SELECT = 'id,displayName,unreadItemCount,totalItemCount,childFolderCount';

function envChars(name: string, fallback: number): number {
  const n = Number(process.env[name]);
  return Number.isInteger(n) && n > 0 ? n : fallback;
}

// ---------------------------------------------------------------------------
// HTML to text
// ---------------------------------------------------------------------------

interface HtmlNode {
  nodeName: string;
  tagName?: string;
  value?: string;
  attrs?: Array<{ name: string; value: string }>;
  childNodes?: HtmlNode[];
}

const SKIP_TAGS = new Set(['head', 'script', 'style', 'title', 'template', 'noscript', 'img']);
const BLOCK_TAGS = new Set([
  'address',
  'article',
  'aside',
  'blockquote',
  'div',
  'dl',
  'dt',
  'dd',
  'fieldset',
  'figure',
  'footer',
  'form',
  'h1',
  'h2',
  'h3',
  'h4',
  'h5',
  'h6',
  'header',
  'hr',
  'li',
  'main',
  'nav',
  'ol',
  'p',
  'pre',
  'section',
  'table',
  'tr',
  'ul',
]);

/**
 * Plain text of an HTML mail body: tags dropped, entities decoded, blocks and
 * <br> as line breaks, list items as "- ", table cells separated by a space,
 * and links written as "label <url>" (Graph's own text form, which
 * cleanMailText() then unwraps). Scripts, styles and images are left out.
 */
export function htmlToText(html: string): string {
  const out: string[] = [];
  const newline = () => {
    if (out.length > 0 && !out[out.length - 1].endsWith('\n')) out.push('\n');
  };
  const walk = (node: HtmlNode, pre: boolean): void => {
    if (node.nodeName === '#text') {
      const v = node.value ?? '';
      if (pre) {
        out.push(v);
        return;
      }
      const t = v.replace(/[ \t\r\n\f]+/g, ' ');
      const atLineStart = out.length === 0 || out[out.length - 1].endsWith('\n');
      out.push(atLineStart ? t.replace(/^ /, '') : t);
      return;
    }
    if (node.nodeName.startsWith('#') && node.nodeName !== '#document-fragment') return; // comments
    const tag = node.tagName ?? node.nodeName;
    if (SKIP_TAGS.has(tag)) return;
    if (tag === 'br') {
      out.push('\n');
      return;
    }
    const block = BLOCK_TAGS.has(tag);
    if (block) newline();
    if (tag === 'li') out.push('- ');
    const start = out.length;
    for (const child of node.childNodes ?? []) walk(child, pre || tag === 'pre');
    if (tag === 'a') {
      const href = node.attrs?.find((a) => a.name === 'href')?.value?.trim();
      const label = out.slice(start).join('').trim();
      if (href && /^https?:/i.test(href) && href !== label) out.push(` <${href}>`);
    }
    if (tag === 'td' || tag === 'th') out.push(' ');
    if (block) newline();
  };
  walk(parseFragment(String(html ?? '')) as unknown as HtmlNode, false);
  return out
    .join('')
    .split('\n')
    .map((l) => l.replace(/[ \t\u00a0]+$/g, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// ---------------------------------------------------------------------------
// Signature cut
// ---------------------------------------------------------------------------

// Only cuts that cannot remove message content: the standard "-- " delimiter
// (RFC 3676) with text above it, and mobile-client taglines at the very end.
const SIG_DELIMITER = /^-- ?$/;
const MOBILE_TAGLINE =
  /^(Sent from my (iPhone|iPad|Android|mobile device|Galaxy)|Sent from (Outlook|Mail) for (iOS|Android|Windows)|Get Outlook for (iOS|Android))\b.{0,60}$/i;

export function cutSignature(text: string): string {
  const lines = text.split('\n');
  for (let i = 1; i < lines.length; i++) {
    if (SIG_DELIMITER.test(lines[i]) && lines.slice(0, i).join('').trim()) {
      lines.length = i;
      break;
    }
  }
  let end = lines.length;
  while (end > 0 && !lines[end - 1].trim()) end--;
  if (end > 1 && MOBILE_TAGLINE.test(lines[end - 1].trim())) end--;
  return lines.slice(0, end).join('\n').trimEnd();
}

/** A message body as the lean text: HTML stripped, quoted history and signature cut. */
export function leanBodyText(
  body: { contentType?: string; content?: string } | undefined,
  subject: string
): string {
  const raw = body?.content ?? '';
  const text = body?.contentType?.toLowerCase() === 'html' ? htmlToText(raw) : raw;
  // A forward's quoted part is the content: keep it, as read-mail-text does.
  const cleaned = cleanMailText(text, { keepQuoted: isForwardSubject(subject) });
  return cutSignature(cleaned.replace(/\n{3,}/g, '\n\n').trim());
}

// ---------------------------------------------------------------------------
// Compact shapes
// ---------------------------------------------------------------------------

interface GraphAddress {
  emailAddress?: { name?: string; address?: string };
}

export interface GraphLeanMessage {
  id?: string;
  subject?: string;
  from?: GraphAddress;
  toRecipients?: GraphAddress[];
  ccRecipients?: GraphAddress[];
  receivedDateTime?: string;
  isRead?: boolean;
  hasAttachments?: boolean;
  bodyPreview?: string;
  webLink?: string;
  body?: { contentType?: string; content?: string };
}

export function formatLeanAddress(r?: GraphAddress): string {
  const e = r?.emailAddress;
  if (!e) return '';
  return e.name && e.address && e.name !== e.address
    ? `${e.name} <${e.address}>`
    : e.address || e.name || '';
}

export interface LeanListItem {
  id: string;
  subject: string;
  from: string;
  received?: string;
  isRead: boolean;
  hasAttachments: boolean;
  preview: string;
  webLink?: string;
}

export function toLeanListItem(
  m: GraphLeanMessage,
  previewChars = envChars(LEAN_PREVIEW_CHARS_ENV, LEAN_DEFAULT_PREVIEW_CHARS)
): LeanListItem {
  const preview = (m.bodyPreview ?? '')
    .replace(/(?:[\u200b-\u200d\u2060\ufeff\u00ad]|\u034f)/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  return {
    id: m.id ?? '',
    subject: m.subject ?? '',
    from: formatLeanAddress(m.from),
    received: m.receivedDateTime,
    isRead: !!m.isRead,
    hasAttachments: !!m.hasAttachments,
    preview: cutText(preview, previewChars),
    webLink: m.webLink,
  };
}

export interface LeanMessage extends Omit<LeanListItem, 'preview'> {
  to: string[];
  toMore?: number;
  cc?: string[];
  ccMore?: number;
  body: string;
  truncated?: true;
}

export function toLeanMessage(
  m: GraphLeanMessage,
  maxChars = envChars(LEAN_BODY_CHARS_ENV, LEAN_DEFAULT_BODY_CHARS)
): LeanMessage {
  const subject = m.subject ?? '';
  const text = leanBodyText(m.body, subject);
  const body = cutText(text, maxChars);
  const to = m.toRecipients ?? [];
  const cc = m.ccRecipients ?? [];
  return {
    id: m.id ?? '',
    subject,
    from: formatLeanAddress(m.from),
    to: to.slice(0, LEAN_MAX_RECIPIENTS).map(formatLeanAddress),
    ...(to.length > LEAN_MAX_RECIPIENTS && { toMore: to.length - LEAN_MAX_RECIPIENTS }),
    ...(cc.length > 0 && { cc: cc.slice(0, LEAN_MAX_RECIPIENTS).map(formatLeanAddress) }),
    ...(cc.length > LEAN_MAX_RECIPIENTS && { ccMore: cc.length - LEAN_MAX_RECIPIENTS }),
    received: m.receivedDateTime,
    isRead: !!m.isRead,
    hasAttachments: !!m.hasAttachments,
    webLink: m.webLink,
    body,
    ...(body.length < text.length && { truncated: true as const }),
  };
}

export interface LeanFolder {
  id: string;
  name: string;
  unread: number;
  total: number;
  children?: number;
}

export function toLeanFolder(f: Record<string, unknown>): LeanFolder {
  const n = (v: unknown) => (typeof v === 'number' ? v : 0);
  const children = n(f.childFolderCount);
  return {
    id: String(f.id ?? ''),
    name: String(f.displayName ?? ''),
    unread: n(f.unreadItemCount),
    total: n(f.totalItemCount),
    ...(children > 0 && { children }),
  };
}

/** The paging cursor of an @odata.nextLink: "$skiptoken=..." or "$skip=N". */
export function nextCursor(nextLink: unknown): string | undefined {
  if (typeof nextLink !== 'string') return undefined;
  const m = nextLink.match(/[?&]((?:\$|%24)(?:skiptoken|skip)=[^&#]+)/i);
  return m ? m[1].replace(/^%24/, '$') : undefined;
}

// ---------------------------------------------------------------------------
// Tool definitions
// ---------------------------------------------------------------------------

export interface LeanToolResult {
  content: Array<{ type: 'text'; text: string }>;
  isError?: boolean;
  [key: string]: unknown;
}

/**
 * What a lean tool needs from the server: a Graph GET as the chosen account
 * (the error is the server's own tool result, passed on as is), and the query
 * repairs the generic tools apply to $search and $skiptoken.
 */
export interface LeanMailDeps<E> {
  getJson: (
    endpoint: string,
    headers?: Record<string, string>
  ) => Promise<{ data?: Record<string, unknown>; error?: E }>;
  normalizeQuery: (queryParams: Record<string, string>) => E | undefined;
}

export interface LeanMailTool {
  description: string;
  schema: Record<string, z.ZodTypeAny>;
  execute: <E>(
    params: Record<string, unknown>,
    deps: LeanMailDeps<E>
  ) => Promise<LeanToolResult | E>;
}

const ok = (payload: unknown): LeanToolResult => ({
  content: [{ type: 'text', text: JSON.stringify(payload) }],
});
const fail = (error: string): LeanToolResult => ({
  content: [{ type: 'text', text: JSON.stringify({ error }) }],
  isError: true,
});
const str = (v: unknown): string | undefined =>
  typeof v === 'string' && v.trim() ? v.trim() : undefined;
const folderPath = (folder: string) => `/me/mailFolders/${encodeURIComponent(folder)}`;

// Graph refuses $orderby on a property that is not the first term of $filter;
// this always-true term, put first, keeps any filter newest first.
const ALL_DATES = 'receivedDateTime ge 1900-01-01T00:00:00Z';

/** Which compact shape an endpoint gets: its endpoints.json `mailLean` field. */
export type LeanMailKind = 'list' | 'get' | 'folders';

export const LEAN_MAIL_TOOLS: Record<LeanMailKind, LeanMailTool> = {
  list: {
    description:
      'List or search mail, newest first. Returns {messages:[{id,subject,from,received,isRead,hasAttachments,preview,webLink}],next?}.',
    schema: {
      folder: z
        .string()
        .optional()
        .describe('inbox, archive, sentitems, ... or a folder id. Omit for all folders.'),
      search: z.string().optional().describe('KQL, e.g. from:anna subject:feedback'),
      filter: z.string().optional().describe('OData filter, e.g. isRead eq false'),
      top: z
        .number()
        .int()
        .min(1)
        .max(LEAN_MAX_TOP)
        .optional()
        .describe(`Default ${LEAN_DEFAULT_TOP}`),
      next: z.string().optional().describe('next from the previous result'),
    },
    async execute(params, deps) {
      const folder = str(params.folder);
      const search = str(params.search);
      const filter = str(params.filter);
      const next = str(params.next);
      const top = params.top ?? LEAN_DEFAULT_TOP;
      if (typeof top !== 'number' || !Number.isInteger(top) || top < 1 || top > LEAN_MAX_TOP) {
        return fail(`top must be an integer from 1 to ${LEAN_MAX_TOP}.`);
      }
      if (search && filter) return fail('Graph cannot combine search and filter; use one.');
      const q: Record<string, string> = { $select: LIST_SELECT, $top: String(top) };
      if (search) {
        q['$search'] = search;
      } else {
        if (filter) {
          q['$filter'] = /^[\s(]*receivedDateTime\b/i.test(filter)
            ? filter
            : `${ALL_DATES} and (${filter})`;
        }
        q['$orderby'] = 'receivedDateTime desc';
      }
      if (next) q['$skiptoken'] = next;
      const repaired = deps.normalizeQuery(q);
      if (repaired) return repaired;
      const base = folder ? folderPath(folder) : '/me';
      const r = await deps.getJson(`${base}/messages?${new URLSearchParams(q)}`);
      if (r.error) return r.error;
      const messages = ((r.data?.value ?? []) as GraphLeanMessage[]).map((m) => toLeanListItem(m));
      const cursor = nextCursor(r.data?.['@odata.nextLink']);
      return ok(cursor ? { messages, next: cursor } : { messages });
    },
  },
  get: {
    description:
      'Read one message as plain text (quoted history and signature cut). Returns {id,subject,from,to,cc?,received,isRead,hasAttachments,webLink,body,truncated?}.',
    schema: {
      id: z.string().describe('Message id'),
      maxChars: z
        .number()
        .int()
        .min(1)
        .max(LEAN_MAX_BODY_CHARS)
        .optional()
        .describe('Body length cap'),
    },
    async execute(params, deps) {
      const id = str(params.id);
      if (!id) return fail('id is required.');
      const maxChars = params.maxChars;
      if (
        maxChars !== undefined &&
        (typeof maxChars !== 'number' ||
          !Number.isInteger(maxChars) ||
          maxChars < 1 ||
          maxChars > LEAN_MAX_BODY_CHARS)
      ) {
        return fail(`maxChars must be an integer from 1 to ${LEAN_MAX_BODY_CHARS}.`);
      }
      const r = await deps.getJson(`/me/messages/${encodeURIComponent(id)}?$select=${GET_SELECT}`, {
        Prefer: PREFER_TEXT_BODY,
      });
      if (r.error) return r.error;
      return ok(toLeanMessage((r.data ?? {}) as GraphLeanMessage, maxChars as number | undefined));
    },
  },
  folders: {
    description:
      'List mail folders. Returns [{id,name,unread,total,children?}]; pass parent to list its subfolders.',
    schema: {
      parent: z.string().optional().describe('Folder id or name'),
    },
    async execute(params, deps) {
      const parent = str(params.parent);
      const base = parent ? `${folderPath(parent)}/childFolders` : '/me/mailFolders';
      const r = await deps.getJson(`${base}?$select=${FOLDER_SELECT}&$top=100`);
      if (r.error) return r.error;
      return ok(((r.data?.value ?? []) as Array<Record<string, unknown>>).map(toLeanFolder));
    },
  },
};

/** The account parameter, short: the known addresses, or where to find them. */
export function leanAccountDescription(accountNames: string[]): string {
  return accountNames.length > 0
    ? `Account email: ${accountNames.join(', ')}`
    : 'Account email (see list-accounts)';
}
