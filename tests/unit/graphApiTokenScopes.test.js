'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');

const { decodeTokenClaims } = require('../../app/graphApi');

// Build a fake JWT (header.payload.signature) with a base64url payload.
function fakeJwt(claims) {
  const b64 = (o) => Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${b64({ alg: 'none', typ: 'JWT' })}.${b64(claims)}.sig`;
}

describe('decodeTokenClaims', () => {
  it('extracts the delegated scopes (scp) from a Graph token', () => {
    const token = fakeJwt({ scp: 'User.Read Calendars.ReadWrite', aud: 'https://graph.microsoft.com' });
    const claims = decodeTokenClaims(token);
    assert.strictEqual(claims.scp, 'User.Read Calendars.ReadWrite');
    assert.strictEqual(claims.aud, 'https://graph.microsoft.com');
  });

  it('returns {} for a malformed or empty token instead of throwing', () => {
    assert.deepStrictEqual(decodeTokenClaims('not-a-jwt'), {});
    assert.deepStrictEqual(decodeTokenClaims(''), {});
    assert.deepStrictEqual(decodeTokenClaims(undefined), {});
  });
});
