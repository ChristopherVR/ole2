// Edits of large workbooks take seconds on a busy machine. Tests that guard speed set their own limit.
export default { test: { include: ['test/**/*.test.ts'], testTimeout: 30_000 } };
