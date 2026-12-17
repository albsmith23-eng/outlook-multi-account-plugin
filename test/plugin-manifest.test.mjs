import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

test('Antigravity plugin manifest, mcp_config.json, SKILL.md, AGENTS.md, and zero-dependency package.json are valid', () => {
  // 1. plugin.json
  const pluginJson = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'plugin.json'), 'utf8'));
  assert.equal(pluginJson.name, 'outlook-multi-account');
  assert.ok(pluginJson.displayName);
  assert.ok(pluginJson.version);
  assert.ok(pluginJson.description);
  assert.ok(Array.isArray(pluginJson.suggestedPrompts) && pluginJson.suggestedPrompts.length >= 3);

  // 2. mcp_config.json
  const mcpConfig = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'mcp_config.json'), 'utf8'));
  const server = mcpConfig.mcpServers['outlook-multi-account'];
  assert.ok(server);
  assert.equal(server.command, 'node');
  assert.deepEqual(server.args, ['${PLUGIN_ROOT}/src/mcp-server.mjs']);
  assert.equal(fs.existsSync(path.join(REPO_ROOT, 'src', 'mcp-server.mjs')), true);

  // 3. package.json strictly zero-dependency
  const pkg = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'package.json'), 'utf8'));
  assert.equal(pkg.type, 'module');
  assert.deepEqual(pkg.dependencies || {}, {});
  assert.equal('devDependencies' in pkg, false);

  // 4. skills/outlook-multi-account/SKILL.md YAML frontmatter
  const skillMd = fs.readFileSync(
    path.join(REPO_ROOT, 'skills', 'outlook-multi-account', 'SKILL.md'),
    'utf8'
  );
  assert.match(skillMd, /^---\n[\s\S]*?name:\s*outlook-multi-account[\s\S]*?description:/);
  assert.match(skillMd, /prompt=select_account/);
  assert.match(skillMd, /account:\s*"all"/);

  // 5. rules/AGENTS.md & root AGENTS.md exist and are within Antigravity 24KB limit
  const rulesAgents = fs.readFileSync(path.join(REPO_ROOT, 'rules', 'AGENTS.md'), 'utf8');
  const rootAgents = fs.readFileSync(path.join(REPO_ROOT, 'AGENTS.md'), 'utf8');
  assert.ok(rulesAgents.length > 200 && rulesAgents.length < 24_000);
  assert.ok(rootAgents.length > 200 && rootAgents.length < 24_000);
});
