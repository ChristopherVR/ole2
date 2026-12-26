/** Errors thrown while opening a document. */

export type Ole2PasswordErrorCode = 'password-required' | 'wrong-password' | 'invalid-password' | 'unsupported-encryption' | 'damaged-package' | 'key-required' | 'wrong-key';
export type Ole2DocumentErrorCode = 'format-mismatch' | 'ambiguous-format' | 'invalid-format' | 'unsupported-model' | Ole2PasswordErrorCode;
export class Ole2DocumentError extends Error {
	constructor(readonly code: Ole2DocumentErrorCode, message: string) {
		super(message);
		this.name = 'Ole2DocumentError';
	}
}
/**
 * A password-protected file that was not opened, or a password that cannot
 * protect one. `password-required`: no password was given. `wrong-password`:
 * the given one does not match. `invalid-password`: it cannot be used with the
 * file's scheme. `unsupported-encryption`: the scheme itself is not supported.
 * `damaged-package`: the password is right, but an encrypted Office Open XML
 * package fails its integrity check.
 */
export class Ole2PasswordError extends Ole2DocumentError {
	declare readonly code: Ole2PasswordErrorCode;
	constructor(code: Ole2PasswordErrorCode, message: string) {
		super(code, message);
		this.name = 'Ole2PasswordError';
	}
}
export class UnsupportedOle2EditError extends Error {
	constructor(readonly reason: string) {
		super(`Unsupported OLE2 edit: ${reason}`);
		this.name = 'UnsupportedOle2EditError';
	}
}
