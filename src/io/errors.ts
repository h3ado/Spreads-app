/** Thrown when an encrypted workbook is opened without a password. The app then asks for one. */
export class PasswordRequiredError extends Error {
  constructor() {
    super('This workbook is protected with a password.')
    this.name = 'PasswordRequiredError'
  }
}

/** Thrown when the password given for an encrypted workbook does not open it. */
export class WrongPasswordError extends Error {
  constructor() {
    super('The password is not correct.')
    this.name = 'WrongPasswordError'
  }
}
