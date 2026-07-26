import { describe, it, expect } from 'vitest';
import { VERSION, hello } from './index.js';

describe('@excel-hermes/shared', () => {
  it('exports VERSION = "0.1.0"', () => {
    expect(VERSION).toBe('0.1.0');
  });

  it('hello() returns the version banner', () => {
    expect(hello()).toBe('Excel Hermes shared v0.1.0');
  });
});
