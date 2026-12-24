/**
 * Schemas of the tools that the window runs itself (renderer/src/claude/windowTools.ts), since they
 * need more than the document: the user's consent to read files and addresses, the actions kept in
 * the app, the versions of the file.
 */
import { z } from 'zod'

const record = z.record(z.string(), z.unknown())
export const WINDOW_TOOL_NAMES = ['data_source', 'action', 'version_history'] as const
export const isWindowTool = (name: string): boolean => (WINDOW_TOOL_NAMES as readonly string[]).includes(name)

export const windowRegistry = {
  data_source: {
    description: 'Data from outside: queries (Data > Get Data: a source, clean-up steps, a table that can be refreshed) and links to other workbooks. list; help (every kind of source and step; call it before create); create (name, source, steps, loadTo "new" or a top-left cell such as Sheet2!A1, omitted: connection only); update (name; newName, source, steps, refreshOnOpen, everyMinutes); preview (first rows; name, or source and steps); refresh (name, omitted: all); delete; update_links, break_links (link = path from list, omitted: all). Files and addresses are only read once the user has allowed them: the user is asked, and may say no.',
    schema: z.object({
      action: z.enum(['list', 'help', 'create', 'update', 'preview', 'refresh', 'delete', 'update_links', 'break_links']), name: z.string().max(80).optional(), newName: z.string().max(80).optional(),
      source: record.optional(), steps: z.array(record).max(200).optional(), loadTo: z.string().max(300).optional(), refreshOnOpen: z.boolean().optional(), everyMinutes: z.number().int().min(0).max(32767).optional(), link: z.string().max(4096).optional()
    })
  },
  action: {
    description: 'Saved actions (Automate tab): repeatable lists of tool calls with typed inputs that the user runs with a click, a shortcut or a button. list; get; help (the format; call it before save); save (definition; replaces the action with the same name in the same place); run (name, values for its inputs; one undo step, all or nothing); delete. place: workbook (travels with the file) or app (all workbooks on this computer).',
    schema: z.object({ action: z.enum(['list', 'get', 'help', 'save', 'run', 'delete']), name: z.string().max(60).optional(), place: z.enum(['workbook', 'app']).optional(), definition: record.optional(), values: z.record(z.string(), z.union([z.string(), z.number()])).optional() })
  },
  version_history: {
    description: 'Earlier versions of the saved workbook, kept on this computer (File > Version History). list; compare (id with the workbook as it is now: changed cells per sheet); save (name a version of the file as last saved); restore (id, or only sheet of it: opens the question for the user, who decides).',
    schema: z.object({ action: z.enum(['list', 'compare', 'save', 'restore']), id: z.string().max(100).optional(), name: z.string().max(100).optional(), sheet: z.string().max(31).optional() })
  }
}

export const DATA_SOURCE_HELP = {
  source: [
    '{kind:"file", path:"C:/data/sales.csv", content} · {kind:"web", url:"https://…", content} · {kind:"folder", path, pattern:"*.csv", deep, headers, content} (all files, one below the other)',
    '{kind:"sqlite", path, table} · {kind:"workbook", ref:"Table1" | "Sheet1!A1:C9" | a name} · {kind:"query", name:"another query"}',
    'content: {as:"csv", csv:{delimiter, encoding}} · {as:"excel", item:{kind:"sheet"|"table"|"name", name}, range} · {as:"json", path:["data","rows"], columns:[["id"],["owner","name"]]} · {as:"html", table:0}. Left out: found from the file'
  ],
  steps: [
    '{op:"headers"} first row becomes the headers (needed for csv and excel sheets) · {op:"demote"} · {op:"rows", how:skip|skipLast|keep|keepLast|keepRange, count, from} · {op:"removeBlank"} · {op:"distinct", columns, keepDuplicates} · {op:"errors", how:remove|keep, columns} · {op:"replaceErrors", columns, value}',
    '{op:"select"|"remove"|"reorder", columns} · {op:"rename", names:[[from,to]]} · {op:"duplicate", column, name} · {op:"types", types:[[column, any|text|number|integer|currency|percent|date|time|datetime|logical]], locale:"de-DE"}',
    '{op:"filter", conditions:[{column, test:equals|notEquals|greater|greaterOrEqual|less|lessOrEqual|contains|notContains|begins|notBegins|ends|notEnds|blank|notBlank, value}], or} · {op:"pick", column, values, not} · {op:"sort", keys:[{column, desc}]} · {op:"reverse"}',
    '{op:"replace", columns, find, with, whole} · {op:"text", columns, how:trim|clean|upper|lower|proper|length|prefix|suffix, text} · {op:"number", columns, how:add|subtract|multiply|divide|round|roundUp|roundDown|abs|remainder, by} · {op:"date", columns, how:date|time|year|quarter|month|monthName|week|day|weekday|weekdayName|hour|minute|startOfMonth|endOfMonth|startOfYear}',
    '{op:"extract", columns, how:first|last|range|before|after|between, count, start, before, after} · {op:"split", column, by:delimiter|positions|length, delimiter, at:each|first|last, positions, length, rows, into:[names]} · {op:"merge", columns, separator, name} · {op:"fill", columns, up} · {op:"index", name, from, step}',
    '{op:"custom", name, formula:"[Price]*[Quantity]", type} · {op:"conditional", name, rules:[{column,test,value,then,thenColumn}], otherwise} · {op:"group", by, values:[{name, how:sum|average|median|min|max|count|countValues|distinct|first|last|join, column}]} · {op:"pivot", column, values, how} · {op:"unpivot", columns, others, attribute, value} · {op:"transpose"}',
    '{op:"append", queries:[names]} · {op:"join", query:name, left:[columns], right:[columns], kind:left|right|full|inner|leftAnti|rightAnti, take, names, prefix}'
  ]
}

export const ACTION_HELP = {
  definition: '{name, description, shortcut:"Mod+Shift+J", inputs:[{name,type:range|text|number|choice|date,prompt,choices,default}], anchor, steps:[{tool,args,fixed,as}]}',
  steps: 'A step is a call of one of these tools with its usual args. Without sheet it is for the sheet that is active when the action starts. Reading, selection of files, passwords and undo cannot be steps.',
  placeholders: 'In args: "{Name}" is the value of an input (in a formula it is written as a literal of its type), "{selection}" the selected cells when the action starts (the step runs once per area), "{cell}" the active cell. as:"Report" on a step that makes a sheet, chart or object lets later steps write "{Report}" (e.g. sheet:"{Report}" or id:"{Report}").',
  relative: 'With anchor:"B2" all references move by the distance from B2 to the active cell when it runs; $A$1 and steps with fixed:true stay. Without anchor references are where they say.',
  example: { name: 'Monthly header', inputs: [{ name: 'Title', type: 'text' }], steps: [{ tool: 'write_range', args: { range: 'A1', values: [['{Title}']] } }, { tool: 'format_range', args: { range: 'A1:F1', style: { font: { bold: true } } } }] }
}
