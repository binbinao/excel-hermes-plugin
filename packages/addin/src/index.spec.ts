import { describe, it, expect } from 'vitest';
import { hello } from '@excel-hermes/shared';

describe('@excel-hermes/addin', () => {
  it('can import from @excel-hermes/shared', () => {
    expect(hello()).toMatch(/Excel Hermes shared v/);
  });
});
