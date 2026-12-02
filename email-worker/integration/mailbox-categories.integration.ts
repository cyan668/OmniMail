import { env } from 'cloudflare:workers'
import { applyD1Migrations, createExecutionContext } from 'cloudflare:test'
import { beforeAll, describe, expect, it } from 'vitest'
import worker from '../src/index'
import { createSessionToken, storeSession } from '../src/features/auth/session/auth'
import { MAILBOX_CATEGORIES_MIGRATION } from '../src/platform/d1/schema-migration-mailbox-categories'
import { MAILBOX_LIFECYCLE_MIGRATION } from '../src/platform/d1/schema-migration-mailbox-lifecycle'
import { ensureSchema } from '../src/platform/d1/schema'

const ownerToken = createSessionToken()
const otherToken = createSessionToken()
const noPrimaryToken = createSessionToken()
const primary = 'primary@categories.example.com'

beforeAll(async () => {
  // The deployed 1.3 fork already has its own 0042_microsoft_graph.sql in the ledger.
  await applyD1Migrations(env.DB, env.TEST_MIGRATIONS.filter(({ name }) =>
    name !== MAILBOX_CATEGORIES_MIGRATION && name !== MAILBOX_LIFECYCLE_MIGRATION))
  await env.DB.batch([
    ...['category-owner', 'category-other', 'category-new'].map((id) => env.DB.prepare(
      `INSERT INTO users (id, email, display_name, password_hash, role, mailbox_limit, can_create_mailboxes)
       VALUES (?, ?, 'Mailbox tester', 'test', 'user', 3, 1)`,
    ).bind(id, `${id}@example.com`)),
    env.DB.prepare("INSERT INTO domains (name) VALUES ('categories.example.com')"),
    env.DB.prepare("INSERT INTO mailboxes (address, user_id, is_primary) VALUES (?, 'category-owner', 1)").bind(primary),
    env.DB.prepare(`INSERT INTO microsoft_imap_accounts
      (id,user_id,name,provided_email,normalized_email,auth_mode,protocol,client_id,refresh_token_cipher,created_at,updated_at)
      VALUES ('category-graph','category-owner','Graph','graph@example.com','graph@example.com','oauth2','graph','client','test-cipher',1,1)`),
    env.DB.prepare("INSERT INTO microsoft_imap_folders(account_id,path,display_name,last_listed_at) VALUES('category-graph','INBOX','Inbox',1)"),
    env.DB.prepare(`INSERT INTO microsoft_imap_messages(id,account_id,folder_path,graph_message_id,received_at,created_at,updated_at)
      VALUES('indexed-before-upgrade','category-graph','INBOX','immutable-id',1,1,1)`),
  ])
  await ensureSchema(env.DB)
  await applyD1Migrations(env.DB, env.TEST_MIGRATIONS)
  await Promise.all([
    storeSession(env.DB, 'category-owner', ownerToken),
    storeSession(env.DB, 'category-other', otherToken),
    storeSession(env.DB, 'category-new', noPrimaryToken),
  ])
})

async function mailboxes(method: string, token: string, body?: unknown, address?: string) {
  const path = address ? `/api/mailboxes/${encodeURIComponent(address)}` : '/api/mailboxes'
  return worker.fetch(new Request(`https://mail.example.com${path}`, {
    method, headers: {
      Cookie: `omnimail_session=${token}`, Origin: 'https://mail.example.com', 'Content-Type': 'application/json',
    },
    body: body === undefined ? undefined : JSON.stringify(body),
  }), env, createExecutionContext())
}

describe('domain mailbox categories', () => {
  it('preserves the fork account and indexed message, with expiration off for an existing mailbox', async () => {
    expect(await env.DB.prepare(`SELECT a.protocol, a.refresh_token_cipher, m.graph_message_id
      FROM microsoft_imap_accounts a JOIN microsoft_imap_messages m ON m.account_id = a.id
      WHERE m.id = 'indexed-before-upgrade'`).first())
      .toEqual({ protocol: 'graph', refresh_token_cipher: 'test-cipher', graph_message_id: 'immutable-id' })
    expect(await env.DB.prepare('SELECT category, expires_at FROM mailboxes WHERE address = ?').bind(primary).first())
      .toEqual({ category: 'daily', expires_at: null })
  })
  it('backfills existing visible mailboxes to daily and permits create, recategorize and old clients', async () => {
    const initial = await mailboxes('GET', ownerToken)
    expect(initial.status).toBe(200)
    await expect(initial.json()).resolves.toMatchObject({ mailboxes: [{ address: primary, category: 'daily', isPrimary: true }] })

    const secondary = 'secondary@categories.example.com'
    const created = await mailboxes('POST', ownerToken, { address: secondary, category: 'temporary' })
    expect(created.status).toBe(201)
    await expect(created.json()).resolves.toMatchObject({ mailbox: { category: 'temporary', isPrimary: false } })
    const moved = await mailboxes('PATCH', ownerToken, { category: 'automation' }, secondary)
    expect(moved.status).toBe(200)
    await expect(moved.json()).resolves.toMatchObject({ mailbox: { category: 'automation', isActive: true } })
    expect((await mailboxes('PATCH', ownerToken, { isPrimary: true }, secondary)).status).toBe(409)
    const disabled = await mailboxes('PATCH', ownerToken, { isActive: false }, secondary)
    expect(disabled.status).toBe(200)
    const enabled = await mailboxes('POST', ownerToken, { address: secondary })
    expect(enabled.status).toBe(200)
    await expect(enabled.json()).resolves.toMatchObject({ mailbox: { category: 'automation', isActive: true } })

    const normal = await mailboxes('POST', ownerToken, { address: 'normal@categories.example.com' })
    expect(normal.status).toBe(201)
    await expect(normal.json()).resolves.toMatchObject({ mailbox: { category: 'daily' } })
    expect((await mailboxes('POST', ownerToken, { address: 'over@categories.example.com', category: 'automation' })).status).toBe(403)
  })

  it('keeps primary mailboxes daily and denies cross-account and malformed updates', async () => {
    expect((await mailboxes('PATCH', otherToken, { category: 'temporary' }, primary)).status).toBe(404)
    expect((await mailboxes('PATCH', ownerToken, { category: 'temporary' }, primary)).status).toBe(409)
    expect((await mailboxes('PATCH', ownerToken, { category: null }, primary)).status).toBe(400)
    expect((await mailboxes('PATCH', ownerToken, { isActive: true, category: 'daily' }, primary)).status).toBe(400)
    expect((await mailboxes('POST', ownerToken, { address: 'bad@categories.example.com', category: ['daily'] })).status).toBe(400)
    expect((await mailboxes('POST', ownerToken, { address: 42, category: 'daily' })).status).toBe(400)
    expect((await mailboxes('POST', noPrimaryToken, { address: 'first@categories.example.com', category: 'temporary' })).status).toBe(409)
  })
})
