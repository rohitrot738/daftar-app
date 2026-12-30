import { test } from 'node:test';
import { createFakePlatform } from '../support/fake-platform.mjs';
import '../support/platform-contract.js';

const { platform, given } = createFakePlatform();

for (const { name, run } of globalThis.platformContract(platform, given)) test(`fake platform: ${name}`, run);
