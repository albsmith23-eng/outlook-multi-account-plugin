import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { AccountStore } from '../src/store.mjs';
import { makeTempDir } from './helpers/mock-servers.mjs';

test('AccountStore supports unlimited named accounts, email resolution, defaults, and sanitization', () => {
  const dir = makeTempDir();
  try {
    const store = new AccountStore({ configDir: dir });

    // Save 5 named accounts to verify unlimited account support
    for (let i = 1; i <= 5; i++) {
      store.saveAccount(`acct-${i}`, {
        email: `user${i}@example.com`,
        displayName: `User ${i}`,
        tenantId: i % 2 === 0 ? 'consumers' : 'common',
        accessToken: `secret-access-${i}`,
        refreshToken: `secret-refresh-${i}`,
        expiresAt: Date.now() + 3600_000,
      });
    }

    const list = store.listAccounts();
    assert.equal(list.length, 5);
    assert.equal(list[0].alias, 'acct-1');
    assert.equal(list[0].isDefault, true);

    // Ensure raw tokens are never leaked by listAccounts()
    for (const item of list) {
      assert.equal('accessToken' in item, false);
      assert.equal('refreshToken' in item, false);
      assert.equal(item.tokenStatus, 'valid');
      assert.equal(item.hasRefreshToken, true);
    }

    // Resolve by email address
    const byEmail = store.getAccount('USER3@EXAMPLE.COM');
    assert.equal(byEmail.alias, 'acct-3');

    // Change default and verify
    store.setDefaultAccount('acct-4');
    assert.equal(store.getConfig().defaultAccount, 'acct-4');

    // Resolve "all" returns all 5 accounts
    const allTargets = store.resolveTargets('all');
    assert.equal(allTargets.length, 5);

    // Resolve comma-separated subset deduplicates
    const subset = store.resolveTargets('acct-2, user5@example.com, acct-2');
    assert.deepEqual(
      subset.map((a) => a.alias),
      ['acct-2', 'acct-5']
    );

    // Write operations reject "all" and multi-account specs
    assert.throws(() => store.resolveTargets('all', { allowMultiple: false }), /single explicit account/);
    assert.throws(() => store.resolveTargets('acct-1,acct-2', { allowMultiple: false }), /single explicit account/);

    // Removing default falls back to next remaining account
    const removed = store.removeAccount('acct-4');
    assert.equal(removed.removed, 'acct-4');
    assert.equal(removed.defaultAccount, 'acct-1');
    assert.equal(store.listAccounts().length, 4);

    // POSIX file permissions are 0600 on accounts file
    if (process.platform !== 'win32') {
      const mode = fs.statSync(store.accountsPath).mode & 0o777;
      assert.equal(mode, 0o600);
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('AccountStore rejects reserved alias "all" and invalid alias characters', () => {
  const dir = makeTempDir();
  try {
    const store = new AccountStore({ configDir: dir });
    assert.throws(() => store.saveAccount('all', { accessToken: 'x' }), /reserved/i);
    assert.throws(() => store.saveAccount('ALL', { accessToken: 'x' }), /reserved/i);
    assert.throws(() => store.saveAccount('../evil', { accessToken: 'x' }), /Invalid account alias/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('AccountStore supports optional AES-256-GCM encryption at rest', () => {
  const dir = makeTempDir();
  try {
    const encryptedStore = new AccountStore({
      configDir: dir,
      encryptionKey: 'super-secret-passphrase',
    });

    encryptedStore.saveAccount('work', {
      email: 'alex@contoso.com',
      accessToken: 'top-secret-access-token',
      refreshToken: 'top-secret-refresh-token',
      expiresAt: Date.now() + 3600_000,
    });

    // Raw file on disk must not contain plaintext token
    const rawDisk = fs.readFileSync(encryptedStore.accountsPath, 'utf8');
    assert.equal(rawDisk.includes('top-secret-access-token'), false);
    assert.equal(rawDisk.includes('aes-256-gcm'), true);

    // Re-opening with correct key decrypts cleanly
    const reader = new AccountStore({
      configDir: dir,
      encryptionKey: 'super-secret-passphrase',
    });
    const loaded = reader.getAccount('work');
    assert.equal(loaded.accessToken, 'top-secret-access-token');
    assert.equal(loaded.refreshToken, 'top-secret-refresh-token');

    // Wrong key fails with clear error
    const wrongReader = new AccountStore({
      configDir: dir,
      encryptionKey: 'wrong-passphrase',
    });
    assert.throws(() => wrongReader.listAccounts(), /Failed to decrypt account store/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
