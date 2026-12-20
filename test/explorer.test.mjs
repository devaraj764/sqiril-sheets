import test from 'node:test';
import assert from 'node:assert/strict';
import { ago, cleanName, dirOf, folders, select, sizeLabel } from '../ui-src/explorer.js';

const F = (p, modified = 0, size = 100) => ({ path: p, name: p.split(/[\\/]/).pop(), modified, size });
const files = [
  F('/home/me/.sqiril-copilot/my-files/ab12cd34-Budget.xlsx', 300, 5000), F('/home/me/.sqiril-copilot/chat-files/made-files/bca8bd04-03d4-4084-ad49-178adf9b7253-Leave report.xlsx', 500, 20000),
  F('/home/me/Documents/docs/Plan.xlsx', 100, 90000), F('/home/me/Downloads/docs/Plan.xlsx', 200, 1000), F('/home/me/Downloads/alpha.xlsx', 400, 2_500_000),
];

test("a file in Sqiril's own folders is known by its name, without the id put in front of it; no other file is touched", () => {
  assert.equal(cleanName(files[0]), 'Budget.xlsx'); assert.equal(cleanName(files[1]), 'Leave report.xlsx'); assert.equal(cleanName(files[2]), 'Plan.xlsx')
  assert.equal(cleanName(F('/home/me/Documents/ab12cd34-notes.xlsx')), 'ab12cd34-notes.xlsx', 'only Sqiril\'s own folders')
  assert.equal(cleanName(F('C:\\Users\\me\\.sqiril-copilot\\my-files\\ab12cd34-Budget.xlsx')), 'Budget.xlsx', 'a Windows path too')
  assert.equal(cleanName(F('/x/my-files/ab12cd34-')), 'ab12cd34-', 'nothing left of the name: keep it')
})

test('folders are counted, named for what they hold, and told apart when two share a name', () => {
  const g = folders(files)
  assert.deepEqual(g.map((x) => [x.label, x.count]).sort(), [['Downloads', 1], ['Made by the Copilot', 1], ['My files', 1], ['Documents/docs', 1], ['Downloads/docs', 1]].sort())
  assert.equal(dirOf('/a/b/c.xlsx'), '/a/b'); assert.equal(dirOf('C:\\a\\b.xlsx'), 'C:\\a')
  assert.deepEqual(folders([files[2], files[3], files[4]])[0].count, 1)
})

test('search finds every word in the name or the folder, a folder narrows, and the sort is recent, name or largest', () => {
  assert.deepEqual(select(files).map((f) => f.modified), [500, 400, 300, 200, 100], 'recent first')
  assert.deepEqual(select(files, { sort: 'name' }).map(cleanName), ['alpha.xlsx', 'Budget.xlsx', 'Leave report.xlsx', 'Plan.xlsx', 'Plan.xlsx'])
  assert.deepEqual(select(files, { sort: 'size' })[0].size, 2_500_000)
  assert.equal(select(files, { q: 'plan' }).length, 2); assert.equal(select(files, { q: 'leave copilot' }).length, 1, 'name and folder together')
  assert.equal(select(files, { q: 'budget' })[0].modified, 300, 'by the name it is shown under'); assert.equal(select(files, { q: 'ab12cd34' }).length, 1, 'and by the stored one')
  assert.equal(select(files, { q: 'nothing like it' }).length, 0)
  assert.equal(select(files, { dir: '/home/me/Downloads/docs' }).length, 1); assert.equal(select(files, { dir: '/home/me/Downloads', q: 'alpha' }).length, 1)
  assert.equal(select(files, { sort: 'bogus' }).length, 5, 'an unknown sort is the default')
})

test('how long ago and how big read the way a person says them', () => {
  const now = Date.UTC(2026, 11, 20, 12)
  assert.equal(ago(now - 5_000, now), 'just now'); assert.equal(ago(now - 60_000, now), '1 minute ago'); assert.equal(ago(now - 5 * 60_000, now), '5 minutes ago')
  assert.equal(ago(now - 3 * 3600_000, now), '3 hours ago'); assert.equal(ago(now - 26 * 3600_000, now), 'yesterday'); assert.equal(ago(now - 4 * 86400_000, now), '4 days ago')
  assert.equal(ago(now - 9 * 86400_000, now), new Date(now - 9 * 86400_000).toLocaleDateString()); assert.equal(ago(now + 5000, now), new Date(now + 5000).toLocaleDateString())
  assert.equal(sizeLabel(800), '800 B'); assert.equal(sizeLabel(12 * 1024), '12 KB'); assert.equal(sizeLabel(3.4 * 1024 * 1024), '3.4 MB')
})
