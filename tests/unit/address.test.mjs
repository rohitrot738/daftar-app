import assert from 'node:assert/strict';
import { test } from 'node:test';
import { addressOf, canBeBookmark } from '../../web/js/editor/menus/links.js';
import { addressToOpen } from '../../web/js/editor/open-link.js';

for (const [written, address] of [
  ['example.com', 'https://example.com'], [' www.example.com/a b ', 'https://www.example.com/a b'], ['http://example.com', 'http://example.com'], ['HTTPS://example.com', 'HTTPS://example.com'],
  ['name@example.com', 'mailto:name@example.com'], ['mailto:name@example.com', 'mailto:name@example.com'], ['+91 98765 43210', 'tel:+919876543210'], ['1930', 'https://1930'], ['', ''], ['  ', ''],
]) test(`"${written}" is the address "${address}"`, () => assert.equal(addressOf(written), address));

for (const [name, isGood] of [['खास_जगह', true], ['Part2', true], ['2nd', false], ['_a', false], ['a b', false], ['', false], ['a'.repeat(40), true], ['a'.repeat(41), false], ['क्षेत्र', true], ['a-b', false]]) {
  test(`"${name}" ${isGood ? 'can' : 'cannot'} be a bookmark`, () => assert.equal(canBeBookmark(name), isGood));
}

test('only addresses that other apps show are opened', () => {
  const places = { 'https://example.com/a?b=1#c': 'example.com', 'HTTP://Example.com': 'example.com', 'www.example.com/x': 'www.example.com', 'mailto:a@example.com?subject=x': 'a@example.com', 'a@example.com': 'a@example.com', 'tel:+91 98': '+91 98' };
  for (const [address, place] of Object.entries(places)) assert.equal(addressToOpen(address)?.place, place, address);
  assert.equal(addressToOpen('www.example.com/x').address, 'https://www.example.com/x');
  assert.equal(addressToOpen('https://bank.example@evil.example/').place, 'evil.example', 'where it really leads');
  for (const address of ['', 'file:///a', 'other.docx', '..\\a.xlsx', 'javascript:alert(1)', 'content://x/y', 'intent://x#Intent;end', 'https://', 'mailto:', '#place']) assert.equal(addressToOpen(address), null, address);
});
