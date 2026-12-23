/** Excel's built-in themes, colour sets and font pairs, for Page Layout > Themes. */
import { DEFAULT_THEME, OFFICE_THEME, parseThemeRef, THEME_SLOTS, TINTS, type ThemeColors, type WorkbookTheme } from './theme'

const colorsOf = (list: string): ThemeColors => Object.fromEntries(list.split(' ').map((c, i) => [THEME_SLOTS[i], `#${c}`])) as Record<keyof ThemeColors, string>

export interface ColorSet { name: string; colors: ThemeColors }
export interface FontPair { name: string; major: string; minor: string }

const OFFICE_NEW = 'FFFFFF 000000 E8E8E8 0E2841 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D'
const OFFICE_2007 = 'FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080'

/** Slot order: light 1, dark 1, light 2, dark 2, accents 1-6, hyperlink, followed hyperlink. */
const THEMES: [name: string, colorScheme: string, colors: string, fontScheme: string, major: string, minor: string][] = [
  ['Office 2023 - Present', 'Office', OFFICE_NEW, 'Office', 'Aptos Display', 'Aptos Narrow'],
  ['Office 2007 - 2010', 'Office 2007 - 2010', OFFICE_2007, 'Office 2007 - 2010', 'Cambria', 'Calibri'],
  ['Facet', 'Facet', 'FFFFFF 000000 EBEBEB 2C3C43 90C226 54A021 E6B91E E76618 C42F1A 918655 99CA3C B9D181', 'Facet', 'Trebuchet MS', 'Trebuchet MS'],
  ['Gallery', 'Gallery', 'FFFFFF 000000 DFDBD5 454545 B71E42 DE478E BC72F0 795FAF 586EA6 6892A0 FA2B5C BC658E', 'Gallery', 'Gill Sans MT', 'Gill Sans MT'],
  ['Integral', 'Integral', 'FFFFFF 000000 DFE3E5 335B74 1CADE4 2683C6 27CED7 42BA97 3E8853 62A39F 6B9F25 B26B02', 'Integral', 'Tw Cen MT Condensed', 'Tw Cen MT'],
  ['Ion', 'Ion', 'FFFFFF 000000 EBEBEB 1E5155 B01513 EA6312 E6B729 6AAC90 54849A 9E5E9B 58C1BA 9DFFCB', 'Ion', 'Century Gothic', 'Century Gothic'],
  ['Ion Boardroom', 'Ion Boardroom', 'FFFFFF 000000 EBEBEB 3B3059 B31166 E33D6F E45F3C E9943A 9B6BF2 D53DD0 8F8F8F A5A5A5', 'Ion Boardroom', 'Century Gothic', 'Century Gothic'],
  ['Organic', 'Organic', 'FFFFFF 000000 DADADA 212121 83992A 3C9770 44709D A23C33 D97828 DEB340 A8BF4D B4CA80', 'Organic', 'Garamond', 'Garamond'],
  ['Retrospect', 'Retrospect', 'FFFFFF 000000 CCDDEA 637052 E48312 BD582C 865640 9B8357 C2BC80 94A088 2998E3 8C8C8C', 'Retrospect', 'Calibri Light', 'Calibri'],
  ['Slice', 'Slice', 'FFFFFF 000000 76DBF4 146194 052F61 A50E82 14967C 6A9E1F E87D37 C62324 0D2E46 356A95', 'Slice', 'Century Gothic', 'Century Gothic'],
  ['Wisp', 'Wisp', 'FFFFFF 000000 E3EACF 766F54 A53010 DE7E18 9F8351 728653 92AA4C 6AAC91 FB4A18 FB9318', 'Wisp', 'Century Gothic', 'Century Gothic'],
  ['Archway', 'Archway', 'FFFFFF 000000 EDE9E7 424C4E 9FA597 AEA67E 957D71 C88769 97A4AA 9FA4A5 8C9484 C17957', 'Archway', 'Felix Titling', 'Goudy Old Style'],
  ['Axis', 'Axis', 'FFFFFF 000000 E8E8E8 0E2841 A8BABF C16A38 7B441F DAC68B B6BAA5 716C34 467886 96607D', 'Axis', 'Neue Haas Grotesk Text Pro', 'Neue Haas Grotesk Text Pro'],
  ['Bjorn', 'Bjorn', 'FFFFFF 000000 EFE6EB 003474 28AE70 AC9E0C EF3475 8961F3 11ADD3 E78813 CD45C3 E34E4E', 'Bjorn', 'Neue Haas Grotesk Text Pro', 'Neue Haas Grotesk Text Pro'],
  ['Dark Gradient', 'Dark Gradient', 'FFFFFF 000000 ECF0FB 0B0C12 4970FF 712ED5 00C4B6 3633D1 4AB1FE 9E2FD5 4970FF 8E24FF', 'Dark Gradient', 'Arial Nova Light', 'Arial Nova Light'],
  ['Dune', 'Dune', 'FFFFFF 131313 F0EDE6 272D2B 647E6B 476262 9B8C69 BA988C A27C7C 79958B 476262 A27C7C', 'Dune', 'Neue Haas Grotesk Text Pro', 'Neue Haas Grotesk Text Pro'],
  ['Editorial', 'Editorial', 'FFFFFF 000000 F7F6F3 171717 C8350F B6A992 D59A6D C7793D DB8464 3F7699 C8350F DB8464', 'Editorial', 'Haettenschweiler', 'Trade Gothic Next Light'],
  ['Film Burn', 'Film Burn', 'FFFFFF 09090C F9EFEC 000000 CB49B2 7C3191 E95D48 F08E6B D93752 EE7345 CB49B2 E95D48', 'Film Burn', 'Neue Haas Grotesk Text Pro', 'Neue Haas Grotesk Text Pro'],
  ['Helena', 'Helena', 'FFFFFF 000000 FDF6EA 2C3932 169C9A FA9A42 E15C3D E78A67 A74B40 3D9072 169C9A E15C3D', 'Helena', 'Neue Haas Grotesk Text Pro', 'Neue Haas Grotesk Text Pro'],
  ['Lines', 'Lines', 'FFFFFF 0F0F0F F5F2ED 0A242A E45730 27717D 8CA8B5 607381 A39990 BA3106 E45730 24717F', 'Lines', 'Univers Condensed', 'Arial Nova Light'],
  ['Modulo', 'Modulo', 'FFFFFF 000000 E7E6E6 3B4546 B36041 6F8185 C78F8F 647961 B09C54 9AA749 75A073 BD9C5C', 'Modulo', 'Arial', 'Arial'],
  ['Orange Experience', 'Orange Experience', 'FFFFFF 131313 EDECE9 444742 ED6845 F48A56 9FA295 5B6E74 6E7868 A1AAAA F05814 E99401', 'Orange Experience', 'Oswald SemiBold', 'Univers Condensed Light'],
  ['School Days', 'School Days', 'FFFFFF 000000 F7F5F1 2C3431 D0805C CD972B 568A80 9FA757 78A080 93A3C5 CB6D48 568A80', 'School Days', 'JasmineUPC', 'Raleway'],
  ['Shoji', 'Shoji', 'FFFFFF 131313 F3F2ED 1D3433 7C5C3E B8A189 A1A696 566868 786F50 A9A375 B1785F 6C7F7F', 'Shoji', 'Walbaum Display', 'Aptos Light']
]

export const BUILTIN_THEMES: WorkbookTheme[] = [
  { ...DEFAULT_THEME, name: 'Office 2013 - 2022' },
  ...THEMES.map(([name, colorScheme, colors, fontScheme, major, minor]) => ({ name, colorScheme, colors: colorsOf(colors), fontScheme, major, minor }))
]

const COLORS: [name: string, colors: string][] = [
  ['Office 2023 - Present', OFFICE_NEW],
  ['Office 2007 - 2010', OFFICE_2007],
  ['Aspect', 'FFFFFF 000000 E3DED1 323232 F07F09 9F2936 1B587C 4E8542 604878 C19859 6B9F25 B26B02'],
  ['Blue', 'FFFFFF 000000 DBEFF9 17406D 0F6FC6 009DD9 0BD0D9 10CF9B 7CCA62 A5C249 F49100 85DFD0'],
  ['Blue Green', 'FFFFFF 000000 CEDBE6 373545 3494BA 58B6C0 75BDA7 7A8C8E 84ACB6 2683C6 6B9F25 9F6715'],
  ['Blue II', 'FFFFFF 000000 DFE3E5 335B74 1CADE4 2683C6 27CED7 42BA97 3E8853 62A39F 6EAC1C B26B02'],
  ['Blue Warm', 'FFFFFF 000000 ACCBF9 242852 4A66AC 629DD1 297FD5 7F8FA9 5AA2AE 9D90A0 9454C3 3EBBF0'],
  ['Grayscale', 'FFFFFF 000000 F8F8F8 000000 DDDDDD B2B2B2 969696 808080 5F5F5F 4D4D4D 5F5F5F 919191'],
  ['Green', 'FFFFFF 000000 E3DED1 455F51 549E39 8AB833 C0CF3A 029676 4AB5C4 0989B1 6B9F25 BA6906'],
  ['Green Yellow', 'FFFFFF 000000 E2DFCC 455F51 99CB38 63A537 37A76F 44C1A3 4EB3CF 51C3F9 EE7B08 977B2D'],
  ['Marquee', 'FFFFFF 000000 DDDDDD 5E5E5E 418AB3 A6B727 F69200 838383 FEC306 DF5327 F59E00 B2B2B2'],
  ['Median', 'FFFFFF 000000 EBDDC3 775F55 94B6D2 DD8047 A5AB81 D8B25C 7BA79D 968C8C F7B615 704404'],
  ['Orange', 'FFFFFF 000000 CCDDEA 637052 E48312 BD582C 865640 9B8357 C2BC80 94A088 2998E3 8C8C8C'],
  ['Orange Red', 'FFFFFF 000000 E9E5DC 696464 D34817 9B2D1F A28E6A 956251 918485 855D5D CC9900 96A9A9'],
  ['Paper', 'FFFFFF 000000 FEFAC9 444D26 A5B592 F3A447 E7BC29 D092A7 9C85C0 809EC2 8E58B6 7F6F6F'],
  ['Red', 'FFFFFF 000000 E5C243 323232 A5300F D55816 E19825 B19C7D 7F5F52 B27D49 6B9F25 B26B02'],
  ['Red Orange', 'FFFFFF 000000 EEECE1 505046 E84C22 FFBD47 B64926 FF8427 CC9900 B22600 CC9900 666699'],
  ['Red Violet', 'FFFFFF 000000 D8D9DC 454551 E32D91 C830CC 4EA6DC 4775E7 8971E1 D54773 6B9F25 8C8C8C'],
  ['Slipstream', 'FFFFFF 000000 B4DCFA 212745 4E67C8 5ECCF3 A7EA52 5DCEAF FF8021 F14124 56C7AA 59A8D1'],
  ['Violet', 'FFFFFF 000000 DCD8DC 373545 AD84C6 8784C7 5D739A 6997AF 84ACB6 6F8183 69A020 8C8C8C'],
  ['Violet II', 'FFFFFF 000000 EAE5EB 632E62 92278F 9B57D3 755DD9 665EB8 45A5ED 5982DB 0066FF 666699'],
  ['Yellow', 'FFFFFF 000000 E5DEDB 39302A FFCA08 F8931D CE8D3E EC7016 E64823 9C6A6A 2998E3 7F723D'],
  ['Yellow Orange', 'FFFFFF 000000 FBEEC9 4E3B30 F0A22E A5644E B58B80 C3986D A19574 C17529 AD1F1F FFC42F']
]
export const COLOR_SETS: ColorSet[] = [{ name: 'Office 2013 - 2022', colors: OFFICE_THEME }, ...COLORS.map(([name, c]) => ({ name, colors: colorsOf(c) }))]

const FONTS: [name: string, major: string, minor: string][] = [
  ['Office 2013 - 2022', 'Calibri Light', 'Calibri'],
  ['Office 2023 - Present', 'Aptos Display', 'Aptos Narrow'],
  ['Office 2007 - 2010', 'Cambria', 'Calibri'],
  ['Arial Black-Arial', 'Arial Black', 'Arial'],
  ['Arial-Times New Roman', 'Arial', 'Times New Roman'],
  ['Arial', 'Arial', 'Arial'],
  ['Calibri Light-Constantia', 'Calibri Light', 'Constantia'],
  ['Calibri-Cambria', 'Calibri', 'Cambria'],
  ['Calibri', 'Calibri', 'Calibri'],
  ['Cambria', 'Cambria', 'Cambria'],
  ['Candara', 'Candara', 'Candara'],
  ['Century Gothic-Palatino Linotype', 'Century Gothic', 'Palatino Linotype'],
  ['Century Gothic', 'Century Gothic', 'Century Gothic'],
  ['Century Schoolbook', 'Century Schoolbook', 'Century Schoolbook'],
  ['Consolas-Verdana', 'Consolas', 'Verdana'],
  ['Constantia-Franklin Gothic Book', 'Constantia', 'Franklin Gothic Book'],
  ['Corbel', 'Corbel', 'Corbel'],
  ['Franklin Gothic', 'Franklin Gothic Medium', 'Franklin Gothic Book'],
  ['Garamond-Trebuchet MS', 'Garamond', 'Trebuchet MS'],
  ['Garamond', 'Garamond', 'Garamond'],
  ['Georgia', 'Georgia', 'Georgia'],
  ['Gill Sans MT', 'Gill Sans MT', 'Gill Sans MT'],
  ['Times New Roman-Arial', 'Times New Roman', 'Arial'],
  ['Trebuchet MS', 'Trebuchet MS', 'Trebuchet MS'],
  ['Tw Cen MT-Rockwell', 'Tw Cen MT', 'Rockwell'],
  ['Tw Cen MT', 'Tw Cen MT', 'Tw Cen MT']
]
export const FONT_PAIRS: FontPair[] = FONTS.map(([name, major, minor]) => ({ name, major, minor }))

/** What the slots are called in the user interface. */
export const SLOT_LABELS: Record<keyof ThemeColors, string> = {
  lt1: 'Text/Background - Light 1', dk1: 'Text/Background - Dark 1', lt2: 'Text/Background - Light 2', dk2: 'Text/Background - Dark 2',
  accent1: 'Accent 1', accent2: 'Accent 2', accent3: 'Accent 3', accent4: 'Accent 4', accent5: 'Accent 5', accent6: 'Accent 6',
  hlink: 'Hyperlink', folHlink: 'Followed Hyperlink'
}

const T = { 5: 0.049989318521683403, 10: 0.099978637043366805, 15: 0.14999847407452621, 25: 0.249977111117893, 35: 0.34998626667073579, 50: 0.499984740745262, 75: 0.749992370372631, 90: 0.89999084444715716 }
/** The five tints a colour picker offers under a theme colour, top to bottom: they depend on how light the colour is. */
export function tintRow(hex: string): number[] {
  const n = parseInt(hex.slice(1), 16)
  const rgb = [(n >> 16) & 255, (n >> 8) & 255, n & 255]
  const l = (Math.max(...rgb) + Math.min(...rgb)) / 510
  if (l === 0) return [T[50], T[35], T[25], T[15], T[5]]
  if (l === 1) return [-T[5], -T[15], -T[25], -T[35], -T[50]]
  if (l < 0.2) return [T[90], T[75], T[50], T[25], T[10]]
  if (l > 0.8) return [-T[10], -T[25], -T[50], -T[75], -T[90]]
  return [TINTS['0.8'], TINTS['0.6'], TINTS['0.4'], TINTS['-0.25'], TINTS['-0.5']]
}

/** What to call a colour of the model: "Accent 1, Lighter 80%", or its code. */
export function colorLabel(color: string): string {
  const ref = parseThemeRef(color)
  if (!ref) return STANDARD_COLORS.find((c) => c[0] === color.toUpperCase())?.[1] ?? color
  return SLOT_LABELS[ref.slot] + (ref.tint ? `, ${ref.tint > 0 ? 'Lighter' : 'Darker'} ${Math.round(Math.abs(ref.tint) * 100)}%` : '')
}

export const STANDARD_COLORS: [hex: string, name: string][] = [
  ['#C00000', 'Dark Red'], ['#FF0000', 'Red'], ['#FFC000', 'Orange'], ['#FFFF00', 'Yellow'], ['#92D050', 'Light Green'],
  ['#00B050', 'Green'], ['#00B0F0', 'Light Blue'], ['#0070C0', 'Blue'], ['#002060', 'Dark Blue'], ['#7030A0', 'Purple']
]
