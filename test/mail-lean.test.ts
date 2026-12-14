import { Client } from '@modelcontextprotocol/client';
import { InMemoryTransport, McpServer } from '@modelcontextprotocol/server';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { resolveAuthScopes } from '../src/auth.js';
import type { GraphClient } from '../src/graph-client.js';
import { registerGraphTools } from '../src/graph-tools.js';
import {
  cutSignature,
  htmlToText,
  LEAN_BODY_CHARS_ENV,
  leanBodyText,
  nextCursor,
  toLeanFolder,
  toLeanListItem,
  toLeanMessage,
} from '../src/lib/mail-lean.js';
import { getCombinedPresetPattern, listPresets } from '../src/tool-categories.js';
import { graphMessage, graphMessagePage } from './fixtures/mail-lean-graph.js';

vi.mock('../src/logger.js', () => ({
  default: { info: vi.fn(), error: vi.fn(), warn: vi.fn(), debug: vi.fn() },
}));

describe('htmlToText', () => {
  it('drops markup, styles and images and decodes entities', () => {
    expect(
      htmlToText(
        '<html><head><style>p{color:red}</style><title>t</title></head><body><p>Fish &amp; chips &lt;3</p><img src="x.png"><p>Next&nbsp;line</p></body></html>'
      )
    ).toBe('Fish & chips <3\nNext\u00a0line');
  });

  it('writes <br> and block elements as line breaks and collapses blank runs', () => {
    expect(htmlToText('<div>a<br>b</div><div><br></div><div><br></div><div>c</div>')).toBe(
      'a\nb\n\nc'
    );
  });

  it('writes list items with a dash and links as label <url>', () => {
    expect(
      htmlToText(
        '<ul><li>one</li><li><a href="https://example.com/x">two</a></li></ul><a href="https://example.com/y">https://example.com/y</a>'
      )
    ).toBe('- one\n- two <https://example.com/x>\nhttps://example.com/y');
  });

  it('keeps preformatted whitespace and ignores script and comments', () => {
    expect(htmlToText('<pre>a  b\n  c</pre><script>alert(1)</script><!-- hidden -->')).toBe(
      'a  b\n  c'
    );
  });

  it('separates table cells', () => {
    expect(htmlToText('<table><tr><td>Name</td><td>Value</td></tr></table>')).toBe('Name Value');
  });
});

describe('cutSignature', () => {
  it('cuts at the "-- " delimiter when there is text above it', () => {
    expect(cutSignature('Please check.\n\nAnna\n-- \nAnna Example\nExample AG')).toBe(
      'Please check.\n\nAnna'
    );
  });

  it('keeps a message that starts with the delimiter or has none', () => {
    expect(cutSignature('-- \nonly a signature')).toBe('-- \nonly a signature');
    expect(cutSignature('a -- b\nc')).toBe('a -- b\nc');
  });

  it('drops a trailing mobile tagline only at the end', () => {
    expect(cutSignature('Yes, fine.\n\nSent from my iPhone\n')).toBe('Yes, fine.');
    expect(cutSignature('Sent from my iPhone is a phrase.\nMore text')).toBe(
      'Sent from my iPhone is a phrase.\nMore text'
    );
  });
});

describe('leanBodyText', () => {
  it('turns an Outlook HTML reply into the new text only', () => {
    const m = graphMessage(3);
    const text = leanBodyText(m.body as { contentType: string; content: string }, 'RE: x');
    expect(text).toBe(
      'Hi Sam,\n\nFeedback item 3: the summary export cuts the last paragraph when the text has a table. Steps are in the ticket <https://example.com/tickets/3>. Could you check it this week?\n\nThanks,\nAnna'
    );
  });

  it('keeps the quoted part of a forward', () => {
    const body = {
      contentType: 'text',
      content: 'FYI\n\nFrom: A\nSent: Mon\nTo: B\nSubject: s\n\nold',
    };
    expect(leanBodyText(body, 'RE: s')).toBe('FYI');
    expect(leanBodyText(body, 'FW: s')).toContain('old');
  });
});

describe('compact shapes', () => {
  it('list item has only the triage fields', () => {
    const item = toLeanListItem(graphMessage(4) as never, 40);
    expect(Object.keys(item)).toEqual([
      'id',
      'subject',
      'from',
      'received',
      'isRead',
      'hasAttachments',
      'preview',
      'webLink',
    ]);
    expect(item.from).toBe('Anna Example <anna@example.com>');
    expect(item.preview).toBe('Hi Sam, Feedback item 4: the summary exp');
    expect(item.hasAttachments).toBe(true);
  });

  it('message caps the body and marks it truncated', () => {
    const msg = toLeanMessage(graphMessage(1) as never, 10);
    expect(msg.body).toBe('Hi Sam,\n\nF');
    expect(msg.truncated).toBe(true);
    expect(msg.to).toEqual(['Sam Doe <sam@example.com>']);
    expect(msg.cc).toEqual(['Feedback List <feedback@example.com>']);
    expect(JSON.stringify(msg)).not.toContain('@odata');
  });

  it('message omits empty cc and truncated when not cut', () => {
    const msg = toLeanMessage({
      id: 'a',
      subject: 's',
      body: { contentType: 'text', content: 'hi' },
    });
    expect(msg).not.toHaveProperty('cc');
    expect(msg).not.toHaveProperty('truncated');
  });

  it('folder keeps counts and omits zero children', () => {
    expect(
      toLeanFolder({
        '@odata.etag': 'x',
        id: 'f1',
        displayName: 'Inbox',
        unreadItemCount: 3,
        totalItemCount: 10,
        childFolderCount: 0,
      })
    ).toEqual({ id: 'f1', name: 'Inbox', unread: 3, total: 10 });
  });

  it('nextCursor keeps only the paging cursor', () => {
    expect(nextCursor('https://graph.microsoft.com/v1.0/me/messages?$top=20&$skip=20')).toBe(
      '$skip=20'
    );
    expect(nextCursor('https://graph.microsoft.com/v1.0/me/messages?%24skiptoken=abc&x=1')).toBe(
      '$skiptoken=abc'
    );
    expect(nextCursor(undefined)).toBeUndefined();
  });
});

describe('mail-lean preset', () => {
  const pattern = () => new RegExp(getCombinedPresetPattern(['mail-lean']), 'i');

  it('is listed and holds only the mail read tools and account tools', () => {
    expect(listPresets().map((p) => p.name)).toContain('mail-lean');
    const re = pattern();
    for (const t of ['list-mail-messages', 'get-mail-message', 'list-mail-folders']) {
      expect(re.test(t)).toBe(true);
    }
    for (const t of [
      'send-mail',
      'list-mail-folder-messages',
      'download-bytes',
      'read-mail-text',
      'get-mail-attachment-content',
    ]) {
      expect(re.test(t)).toBe(false);
    }
  });

  it('asks for Mail.Read only', () => {
    expect(
      resolveAuthScopes({ enabledTools: getCombinedPresetPattern(['mail-lean']), readOnly: true })
    ).toEqual(['Mail.Read']);
  });
});

describe('mail-lean tools through MCP', () => {
  let graphRequest: ReturnType<typeof vi.fn>;
  let getTokenForAccount: ReturnType<typeof vi.fn>;

  beforeEach(() => {
    graphRequest = vi.fn(async (endpoint: string) => {
      const json = (data: unknown) => ({ content: [{ type: 'text', text: JSON.stringify(data) }] });
      if (endpoint.startsWith('/me/messages/')) return json(graphMessage(2));
      if (endpoint.includes('mailFolders') && !endpoint.includes('/messages')) {
        return json({
          value: [
            {
              id: 'i',
              displayName: 'Inbox',
              unreadItemCount: 2,
              totalItemCount: 9,
              childFolderCount: 1,
            },
          ],
        });
      }
      return json(graphMessagePage(20));
    });
    getTokenForAccount = vi.fn(async () => 'token');
  });

  afterEach(() => {
    delete process.env[LEAN_BODY_CHARS_ENV];
  });

  async function connect(multiAccount = true): Promise<Client> {
    const server = new McpServer({ name: 'test', version: '1.0.0' });
    registerGraphTools(server, { graphRequest } as unknown as GraphClient, {
      readOnly: true,
      mailLean: true,
      enabledTools: getCombinedPresetPattern(['mail-lean']),
      multiAccount,
      accountNames: ['a@one.example', 'b@two.example'],
      authManager: {
        isOAuthModeEnabled: () => false,
        getTokenForAccount,
      } as never,
    });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    const client = new Client({ name: 'c', version: '1' });
    await client.connect(clientTransport);
    return client;
  }

  const textOf = (r: unknown) =>
    JSON.parse((r as { content: Array<{ text: string }> }).content[0].text);

  it('lists three short tools with small schemas and the account selector', async () => {
    const { tools } = await (await connect()).listTools();
    expect(tools.map((t) => t.name).sort()).toEqual([
      'get-mail-message',
      'list-mail-folders',
      'list-mail-messages',
    ]);
    for (const t of tools) {
      expect(t.description!.length).toBeLessThan(200);
      expect(t.annotations?.readOnlyHint).toBe(true);
      expect(Object.keys(t.inputSchema.properties ?? {})).toContain('account');
    }
    const list = tools.find((t) => t.name === 'list-mail-messages')!;
    expect(Object.keys(list.inputSchema.properties ?? {}).sort()).toEqual([
      'account',
      'filter',
      'folder',
      'next',
      'search',
      'top',
    ]);
    expect(JSON.stringify(tools).length).toBeLessThan(3000);
  });

  it('list-mail-messages returns compact items and the next cursor, as the chosen account', async () => {
    const client = await connect();
    const r = await client.callTool({
      name: 'list-mail-messages',
      arguments: { account: 'b@two.example', folder: 'inbox', filter: 'isRead eq false' },
    });
    const out = textOf(r);
    expect(out.messages).toHaveLength(20);
    expect(out.next).toBe('$skip=20');
    expect(JSON.stringify(out)).not.toMatch(/@odata|bodyPreview|conversationId|<div/);
    expect(getTokenForAccount).toHaveBeenCalledWith('b@two.example');
    const [endpoint, opts] = graphRequest.mock.calls[0];
    const url = new URL(endpoint, 'https://graph.microsoft.com');
    expect(url.pathname).toBe('/me/mailFolders/inbox/messages');
    expect(url.searchParams.get('$filter')).toBe(
      'receivedDateTime ge 1900-01-01T00:00:00Z and (isRead eq false)'
    );
    expect(url.searchParams.get('$orderby')).toBe('receivedDateTime desc');
    expect(url.searchParams.get('$top')).toBe('20');
    expect(url.searchParams.get('$select')).toBe(
      'id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview,webLink'
    );
    expect(opts.accessToken).toBe('token');
  });

  it('list-mail-messages quotes a KQL search and pages with next', async () => {
    const client = await connect();
    await client.callTool({
      name: 'list-mail-messages',
      arguments: { account: 'a@one.example', search: 'from:anna', next: '$skiptoken=abc' },
    });
    const url = new URL(graphRequest.mock.calls[0][0], 'https://graph.microsoft.com');
    expect(url.pathname).toBe('/me/messages');
    expect(url.searchParams.get('$search')).toBe('"from:anna"');
    expect(url.searchParams.get('$skiptoken')).toBe('abc');
    expect(url.searchParams.has('$orderby')).toBe(false);
  });

  it('refuses search together with filter', async () => {
    const r = await (
      await connect()
    ).callTool({
      name: 'list-mail-messages',
      arguments: { account: 'a@one.example', search: 'x', filter: 'isRead eq false' },
    });
    expect(r.isError).toBe(true);
    expect(graphRequest).not.toHaveBeenCalled();
  });

  it('get-mail-message asks for a text body and returns plain, capped text', async () => {
    process.env[LEAN_BODY_CHARS_ENV] = '20';
    const r = await (
      await connect()
    ).callTool({
      name: 'get-mail-message',
      arguments: { account: 'a@one.example', id: 'A/B=' },
    });
    const [endpoint, opts] = graphRequest.mock.calls[0];
    expect(endpoint).toMatch(/^\/me\/messages\/A%2FB%3D\?\$select=/);
    expect(opts.headers).toEqual({ Prefer: 'outlook.body-content-type="text"' });
    const out = textOf(r);
    expect(out.body).toBe('Hi Sam,\n\nFeedback it');
    expect(out.truncated).toBe(true);
  });

  it('list-mail-folders returns compact folders', async () => {
    const r = await (await connect(false)).callTool({ name: 'list-mail-folders', arguments: {} });
    expect(textOf(r)).toEqual([{ id: 'i', name: 'Inbox', unread: 2, total: 9, children: 1 }]);
    expect(graphRequest.mock.calls[0][0]).toBe(
      '/me/mailFolders?$select=id,displayName,unreadItemCount,totalItemCount,childFolderCount&$top=100'
    );
  });

  it('leaves the upstream tools unchanged without the preset', async () => {
    const server = new McpServer({ name: 'test', version: '1.0.0' });
    registerGraphTools(server, { graphRequest } as unknown as GraphClient, {
      readOnly: true,
      enabledTools: getCombinedPresetPattern(['mail-lean']),
    });
    const [ct, st] = InMemoryTransport.createLinkedPair();
    await server.connect(st);
    const client = new Client({ name: 'c', version: '1' });
    await client.connect(ct);
    const { tools } = await client.listTools();
    const list = tools.find((t) => t.name === 'list-mail-messages')!;
    expect(Object.keys(list.inputSchema.properties ?? {})).toContain('includeHeaders');
  });
});
