/** The menu of Data > Get Data. */
import type { MenuItem } from '../state/ui'

const sep: MenuItem = { separator: true }
export const getDataMenu = (): MenuItem[] => [
  { label: 'From Text/CSV…', command: 'data.fromText' }, { label: 'From Workbook…', command: 'data.fromWorkbook' }, { label: 'From JSON…', command: 'data.fromJson' }, { label: 'From Folder…', command: 'data.fromFolder' }, { label: 'From SQLite Database…', command: 'data.fromSqlite' }, sep,
  { label: 'From Web…', command: 'data.fromWeb' }, { label: 'From Table/Range…', command: 'data.fromTable' }, sep,
  { label: 'Append Queries…', command: 'data.appendQueries' }, { label: 'Merge Queries…', command: 'data.mergeQueries' }, sep,
  { label: 'Clear Permissions of All Documents…', command: 'data.forgetTrust' }
]
