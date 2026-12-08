export function isEncryptedPackage(_bytes: Uint8Array): boolean {
  return false
}

export async function decryptPackage(_bytes: Uint8Array, _password: string | undefined): Promise<Uint8Array> {
  throw new Error('Encrypted workbooks are not supported yet.')
}
