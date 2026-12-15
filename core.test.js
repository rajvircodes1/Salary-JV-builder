const assert = require('node:assert/strict');
const test = require('node:test');
require('./core.js');

const { mergeEmployeeRows } = globalThis.SalJV;

test('uploaded rows replace built-in rows by CardNumber and retain absent built-in staff', () => {
  const base = [
    ['101', 'Original name'],
    ['202', 'Retained name']
  ];
  const uploaded = [['101', 'Updated name']];

  assert.deepEqual(mergeEmployeeRows(base, uploaded), [
    ['101', 'Updated name'],
    ['202', 'Retained name']
  ]);
});

test('new uploaded staff are appended and CardNumber numeric suffixes match', () => {
  const base = [['101.0', 'Built-in name']];
  const uploaded = [
    ['101', 'Uploaded name'],
    ['303', 'New staff']
  ];

  assert.deepEqual(mergeEmployeeRows(base, uploaded), [
    ['101', 'Uploaded name'],
    ['303', 'New staff']
  ]);
});
