/**
 * Saved actions: repeatable steps, our answer to recorded macros. A step is one call of the tool API
 * (core/api) with fixed arguments; nothing in an action is ever evaluated as code.
 */
export type InputType = 'range' | 'text' | 'number' | 'choice' | 'date'
export interface ActionInput {
  /** Written as {Name} in the arguments of steps. */
  name: string
  type: InputType
  prompt?: string
  /** choice: what can be chosen. */
  choices?: string[]
  /** Filled in when the action asks. For a range, "{selection}" is what is selected then. */
  default?: string | number
}

export interface ActionStep {
  tool: string
  /** Without `sheet`: the sheet that is active when the action starts. */
  args: Record<string, unknown>
  /** References stay where they are, also in an action with an anchor. */
  fixed?: true
  /** Later steps can write {as} for what this step made: the name of a sheet, the id of a chart. */
  as?: string
}

export interface SavedAction {
  id: string
  name: string
  description?: string
  /** "Mod+Shift+J": Ctrl on Windows, Cmd on macOS. */
  shortcut?: string
  inputs?: ActionInput[]
  /**
   * The active cell when it was recorded with relative references: references move by the distance
   * from there to the active cell when it runs. Absent: references are where they say.
   */
  anchor?: string
  steps: ActionStep[]
}

export type InputValue = string | number
export type InputValues = Record<string, InputValue>

/** What a step can always name: the selection when the action starts, and its active cell. */
export const SELECTION = '{selection}'
export const CELL = '{cell}'

export const ACTION_LIMITS = {
  steps: 500, inputs: 20, choices: 100, name: 60, text: 1000,
  /** Characters of one action as JSON, and of all actions of one place. */
  size: 1_000_000, total: 4_000_000,
  actions: 200,
  /** Runs of one step for the areas of a selection. */
  areas: 1000
} as const
