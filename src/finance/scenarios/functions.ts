/**
 * SCENARIO() and SCENARIO.VALUE(input_name, [scenario]): the live scenario set's active
 * scenario, and an input's value in it (or in a named scenario). The engine never calls the
 * names users type: rewrite.ts turns them into the internal `__SCENARIO…` calls below, with
 * the scenario block's ranges as their first arguments, so dependencies are tracked. The
 * public names are registered too, so autocomplete, help and the formula linter know them
 * (a call that somehow reaches them answers #N/A).
 *
 * Loaded on both threads like every custom function: no DOM imports.
 */
import type { BaseValueObject, FunctionVariantType, IFunctionInfo, IFunctionNames } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import type { Ctor } from '@univerjs/presets'
import { blank, cells, describe, error, ErrorType, FunctionType, isError, omitted, scalar, toText } from '../../functions/helpers'

const sameText = (a: BaseValueObject, wanted: string) => {
  if (a.isNull() || a.isError()) return false
  return String(a.getValue()).trim().toLowerCase() === wanted.trim().toLowerCase()
}

/** `__SCENARIO(selector)`: the selected scenario's name. */
export class ScenarioActive extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override calculate(selector: FunctionVariantType): BaseValueObject {
    const value = scalar(selector)
    if (value.isError()) return error(ErrorType.NA)
    return value.isNull() ? error(ErrorType.NA) : value
  }
}

/** `__SCENARIO.VALUE(selector, names, inputs, values, input, [scenario])`. */
export class ScenarioValueOf extends BaseFunction {
  override minParams = 5
  override maxParams = 6

  override calculate(selector: FunctionVariantType, names: FunctionVariantType, inputs: FunctionVariantType, values: FunctionVariantType, input: FunctionVariantType, scenario?: FunctionVariantType): BaseValueObject {
    const inputName = toText(scalar(input))
    if (isError(inputName)) return inputName
    let wanted: string | BaseValueObject
    if (scenario === undefined || omitted(scenario)) {
      const active = scalar(selector)
      if (active.isError() || active.isNull()) return error(ErrorType.NA)
      wanted = String(active.getValue())
    } else {
      wanted = toText(scalar(scenario))
    }
    if (isError(wanted)) return wanted
    const header = cells(names)[0] ?? []
    const column = header.findIndex((cell) => sameText(cell, wanted as string))
    const labels = cells(inputs).map((row) => row[0])
    const row = labels.findIndex((cell) => cell && sameText(cell, inputName))
    if (column < 0 || row < 0) return error(ErrorType.NA)
    const found = cells(values)[row]?.[column]
    return found ?? blank()
  }
}

/** Typed names: never reached through the engine (rewrite.ts), kept for help and linting. */
class Unrewritten extends BaseFunction {
  override minParams = 0
  override maxParams = 2

  override calculate(): BaseValueObject {
    return error(ErrorType.NA)
  }
}
class ScenarioName extends Unrewritten {
  override maxParams = 0
}
class ScenarioValue extends Unrewritten {
  override minParams = 1
}

export const scenarioFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = ([
  [ScenarioActive, '__SCENARIO'],
  [ScenarioValueOf, '__SCENARIO.VALUE'],
  [ScenarioName, 'SCENARIO'],
  [ScenarioValue, 'SCENARIO.VALUE'],
] as Array<[unknown, string]>).map(([ctor, name]) => [ctor as Ctor<BaseFunction>, name as IFunctionNames])

export const scenarioDescriptions: IFunctionInfo[] = [
  describe('__SCENARIO', FunctionType.Financial, 'The active live scenario (what =SCENARIO() calculates through)', [
    ['selector', 'The Scenario_Active cell', 'Scenario_Active'],
  ]),
  describe('__SCENARIO.VALUE', FunctionType.Financial, 'A scenario input\'s value (what =SCENARIO.VALUE() calculates through)', [
    ['selector', 'The Scenario_Active cell', 'Scenario_Active'],
    ['names', 'Scenario names (header row of the block)', 'Scenario_Names'],
    ['inputs', 'Input names (first column of the block)', 'Scenario_Inputs'],
    ['values', 'The block\'s values', 'Scenario_Values'],
    ['input_name', 'The input', '"Growth"'],
    ['scenario', 'Scenario name', '"Bull"', 'optional'],
  ]),
  describe('SCENARIO', FunctionType.Financial, 'Name of the active live scenario (the Scenario_Active selector).', [],
    'The scenario chosen in the scenario set\'s selector cell (Finance › Scenarios). #N/A when the workbook has no scenario inputs block.'),
  describe('SCENARIO.VALUE', FunctionType.Financial, 'Value of a scenario input in the active scenario, or in a given one.', [
    ['input_name', 'The input\'s name as listed in the scenario inputs block.', '"Growth"'],
    ['scenario', 'Scenario name; leave out for the active scenario.', '"Bull"', 'optional'],
  ], 'Reads the scenario inputs block (Finance › Scenarios): the value of input_name under the active scenario, or under scenario. #N/A when the input or scenario is not in the block.'),
]
