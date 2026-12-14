/** Kept apart from src/io/encrypt.ts so the export dialog does not load the crypto code. */

/** A rough password strength for the export dialog's hint (never stored, never sent). */
export function passwordStrength(password: string): { score: 0 | 1 | 2 | 3; label: string } {
  if (!password) return { score: 0, label: '' }
  const classes = [/[a-z]/, /[A-Z]/, /[0-9]/, /[^A-Za-z0-9]/].filter((re) => re.test(password)).length
  const length = [...password].length
  if (length < 8 || (length < 12 && classes < 2)) return { score: 1, label: 'Weak: use at least 12 characters, or mix letters, digits and symbols' }
  if (length < 12 && classes < 3) return { score: 2, label: 'Fair: longer, or more kinds of characters, is stronger' }
  if (length >= 16 || classes >= 3) return { score: 3, label: 'Strong' }
  return { score: 2, label: 'Fair: longer, or more kinds of characters, is stronger' }
}
