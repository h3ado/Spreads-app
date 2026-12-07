import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, describe, error, ErrorType, FunctionType, number, text, toText } from './helpers'

/**
 * INFO(type_text): information about the operating environment.
 *
 * Excel describes a desktop program; a browser tab has no current folder and no
 * scroll origin the formula engine can see, so those return #N/A (as Excel itself
 * now does for the three memory types). "release" answers "16.0", the release
 * every Excel since 2016 reports, because workbooks test it to decide whether
 * newer functions are available, and they are.
 */

export interface Environment {
  system: 'mac' | 'pcdos'
  osVersion: string
}

/** Reads the operating system out of a browser user-agent string. Exported for tests. */
export function describeEnvironment(userAgent: string, platform = ''): Environment {
  const mac = /Macintosh|Mac OS X|iPhone|iPad/.test(userAgent) || /^Mac|^iP/.test(platform)
  let osVersion = 'Unknown'
  let match: RegExpExecArray | null
  if ((match = /Windows NT (\d+(?:\.\d+)*)/.exec(userAgent))) osVersion = `Windows NT ${match[1]}`
  else if ((match = /(?:iPhone|CPU) OS (\d+(?:_\d+)*)/.exec(userAgent))) osVersion = `iOS ${match[1].replaceAll('_', '.')}`
  else if ((match = /Mac OS X (\d+(?:[._]\d+)*)/.exec(userAgent))) osVersion = `Macintosh Version ${match[1].replaceAll('_', '.')}`
  else if ((match = /Android (\d+(?:\.\d+)*)/.exec(userAgent))) osVersion = `Android ${match[1]}`
  else if (/CrOS/.test(userAgent)) osVersion = 'ChromeOS'
  else if (/Linux/.test(userAgent) || /^Linux/.test(platform)) osVersion = 'Linux'
  else if (mac) osVersion = 'Macintosh'
  return { system: mac ? 'mac' : 'pcdos', osVersion }
}

function currentEnvironment(): Environment {
  // Available on the UI thread, in the formula worker and in Node; absent only in exotic hosts.
  const nav = (globalThis as { navigator?: { userAgent?: string; platform?: string } }).navigator
  return describeEnvironment(nav?.userAgent ?? '', nav?.platform ?? '')
}

export class Info extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override needsSheetsInfo = true

  override calculate(typeText: BaseValueObject): BaseValueObject {
    return broadcast([typeText], (value) => {
      const type = toText(value)
      if (typeof type !== 'string') return type
      switch (type.trim().toLowerCase()) {
        case 'numfile':
          return number(this.getSheetsInfo().sheetOrder.length)
        case 'osversion':
          return text(currentEnvironment().osVersion)
        case 'recalc':
          return text('Automatic')
        case 'release':
          return text('16.0')
        case 'system':
          return text(currentEnvironment().system)
        case 'directory':
        case 'origin':
        case 'memavail':
        case 'memused':
        case 'totmem':
          return error(ErrorType.NA)
        default:
          return error(ErrorType.VALUE)
      }
    })
  }
}

export const infoDescription = describe(
  'INFO',
  FunctionType.Information,
  'Returns information about the current operating environment.',
  [['type_text', 'One of "numfile", "osversion", "recalc", "release", "system". "directory" and "origin" have no meaning in a browser and return #N/A.', '"system"']],
)
