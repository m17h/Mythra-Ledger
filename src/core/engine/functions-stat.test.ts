/** Statistical — expected values from Microsoft's Excel documentation examples. */
import { describe, expect, it } from 'vitest'
import { book, err } from './testutil'

const t = book()
const ev = (f: string) => t.ev(f)
const near = (f: string, v: number, d = 6) => expect(ev(f) as number).toBeCloseTo(v, d)

describe('counting', () => {
  it('COUNT / COUNTA / COUNTBLANK', () => {
    const b = book({ A1: 1, A2: 'x', A3: true, A5: '=""', A6: '#N/A', A7: 3.5 })
    expect(b.ev('COUNT(A1:A7)')).toBe(2)
    expect(b.ev('COUNT(A1:A7,"2",TRUE,"x")')).toBe(4)
    expect(b.ev('COUNTA(A1:A7)')).toBe(6)
    expect(b.ev('COUNTBLANK(A1:A7)')).toBe(2)
    expect(b.ev('COUNTBLANK(A:A)')).toBe(1048576 - 5)
    expect(b.ev('COUNTA(1,,"")')).toBe(3)
  })

  it('COUNTIF / COUNTIFS criteria semantics', () => {
    const b = book()
    b.fill('A1', [['apples', 32], ['oranges', 54], ['peaches', 75], ['apples', 86], [null, null], ["'86", 'x']])
    expect(b.ev('COUNTIF(A1:A6,"apples")')).toBe(2)
    expect(b.ev('COUNTIF(A1:A6,"APPLES")')).toBe(2)
    expect(b.ev('COUNTIF(A1:A6,"*es")')).toBe(4)
    expect(b.ev('COUNTIF(A1:A6,"?????es")')).toBe(2)
    expect(b.ev('COUNTIF(A1:A6,"<>apples")')).toBe(4)
    expect(b.ev('COUNTIF(B1:B6,">55")')).toBe(2)
    expect(b.ev('COUNTIF(B1:B6,"<>"&B4)')).toBe(5)
    expect(b.ev('COUNTIF(B1:B6,">=32")-COUNTIF(B1:B6,">85")')).toBe(3)
    expect(b.ev('COUNTIF(A1:B6,86)')).toBe(2) // number and numeric text both match
    expect(b.ev('COUNTIF(A1:A6,"")')).toBe(1)
    expect(b.ev('COUNTIF(A1:A6,"<>")')).toBe(5)
    expect(b.ev('COUNTIF(A1:A6,"=")')).toBe(1)
    expect(b.ev('COUNTIF(A:A,"")')).toBe(1048576 - 5)
    expect(b.ev('COUNTIFS(A1:A6,"apples",B1:B6,">50")')).toBe(1)
    expect(b.ev('COUNTIFS(A1:A6,"*",B1:B6,"<80")')).toBe(3)
    expect(b.ev('COUNTIF(A1:A6,{"apples","peaches"})')).toEqual([[2, 1]])
  })
})

describe('central tendency and spread', () => {
  it('AVERAGE family', () => {
    expect(ev('AVERAGE(10,7,9,27,2)')).toBe(11)
    expect(ev('AVERAGE({10,7,9,27,2},5)')).toBe(10)
    expect(ev('AVERAGE({"a"})')).toEqual(err('#DIV/0!'))
    const b = book({ A1: 10, A2: 'text', A3: true, A4: 2 })
    expect(b.ev('AVERAGE(A1:A4)')).toBe(6)
    expect(b.ev('AVERAGEA(A1:A4)')).toBe(13 / 4)
    const c = book()
    c.fill('A1', [[100000, 7000], [200000, 14000], [300000, 21000], [400000, 28000]])
    expect(c.ev('AVERAGEIF(B1:B4,"<23000")')).toBe(14000)
    expect(c.ev('AVERAGEIF(A1:A4,"<250000")')).toBe(150000)
    expect(c.ev('AVERAGEIF(A1:A4,"<95000")')).toEqual(err('#DIV/0!'))
    expect(c.ev('AVERAGEIF(A1:A4,">250000",B1:B4)')).toBe(24500)
    expect(c.ev('AVERAGEIFS(B1:B4,A1:A4,">150000",A1:A4,"<350000")')).toBe(17500)
  })

  it('MIN / MAX / MINIFS / MAXIFS', () => {
    expect(ev('MAX(10,7,9,27,2)')).toBe(27)
    expect(ev('MIN(10,7,9,27,2,0)')).toBe(0)
    expect(ev('MAX({"a"})')).toBe(0)
    const b = book({ A1: true, A2: 0.2, A3: 0.5 })
    expect(b.ev('MAXA(A1:A3)')).toBe(1)
    expect(b.ev('MINA(A1:A3)')).toBe(0.2)
    const c = book()
    c.fill('A1', [[89, 1], [93, 2], [96, 2], [85, 3], [91, 1], [88, 1]])
    expect(c.ev('MAXIFS(A1:A6,B1:B6,1)')).toBe(91)
    expect(c.ev('MINIFS(A1:A6,B1:B6,1)')).toBe(88)
    expect(c.ev('MAXIFS(A1:A6,B1:B6,9)')).toBe(0)
  })

  it('MEDIAN / MODE', () => {
    expect(ev('MEDIAN(1,2,3,4,5)')).toBe(3)
    expect(ev('MEDIAN(1,2,3,4,5,6)')).toBe(3.5)
    expect(ev('MODE.SNGL(5.6,4,4,3,2,4)')).toBe(4)
    expect(ev('MODE(1,2,3)')).toEqual(err('#N/A'))
    expect(ev('MODE.MULT({1,2,3,4,3,2,1,2,3})')).toEqual([[2], [3]])
  })

  it('STDEV / VAR family', () => {
    const data = '{1345,1301,1368,1322,1310,1370,1318,1350,1303,1299}'
    near(`STDEV.S(${data})`, 27.46391572)
    near(`STDEV(${data})`, 27.46391572)
    near(`STDEV.P(${data})`, 26.05455814)
    near(`VAR.S(${data})`, 754.2666667, 5)
    near(`VAR.P(${data})`, 678.84, 6)
    near(`VARA(${data})`, 754.2666667, 5)
    expect(ev('STDEV.S(1)')).toEqual(err('#DIV/0!'))
  })

  it('shape statistics', () => {
    near('AVEDEV(4,5,6,7,5,4,3)', 1.020408163)
    expect(ev('DEVSQ(4,5,8,7,11,4,3)')).toBe(48)
    near('GEOMEAN(4,5,8,7,11,4,3)', 5.476986969)
    near('HARMEAN(4,5,8,7,11,4,3)', 5.028375962)
    near('KURT(3,4,5,2,3,4,5,6,4,7)', -0.151799637)
    near('SKEW(3,4,5,2,3,4,5,6,4,7)', 0.359543071)
    near('SKEW.P(3,4,5,2,3,4,5,6,4,7)', 0.303193339)
    near('TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3},0.2)', 3.777777778)
    near('STANDARDIZE(42,40,1.5)', 1.333333333)
  })
})

describe('ranking and percentiles', () => {
  it('LARGE / SMALL / RANK', () => {
    expect(ev('LARGE({3,5,3,5,4;4,2,4,6,7},3)')).toBe(5)
    expect(ev('LARGE({3,5,3,5,4;4,2,4,6,7},7)')).toBe(4)
    expect(ev('SMALL({3,4,5,2,3,4,6,4,7},4)')).toBe(4)
    expect(ev('SMALL({1,2},3)')).toEqual(err('#NUM!'))
    expect(ev('LARGE({1,2,3},{1,2})')).toEqual([[3, 2]])
    expect(ev('RANK.EQ(7,{7,3.5,3.5,1,2},1)')).toBe(5)
    expect(ev('RANK.EQ(2,{7,3.5,3.5,1,2})')).toBe(4)
    expect(ev('RANK.EQ(3.5,{7,3.5,3.5,1,2},1)')).toBe(3)
    expect(ev('RANK.AVG(94,{89,88,92,101,94,97,95})')).toBe(4)
    expect(ev('RANK.AVG(3.5,{7,3.5,3.5,1,2})')).toBe(2.5)
    expect(ev('RANK(9,{1,2})')).toEqual(err('#N/A'))
  })

  it('PERCENTILE / QUARTILE / PERCENTRANK', () => {
    near('PERCENTILE.INC({1,3,2,4},0.3)', 1.9)
    near('PERCENTILE({1,3,2,4},0.3)', 1.9)
    near('PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0.25)', 2.5)
    expect(ev('PERCENTILE.EXC({1,2,3,6,6,6,7,8,9},0)')).toEqual(err('#NUM!'))
    expect(ev('QUARTILE.INC({1,2,4,7,8,9,10,12},1)')).toBe(3.5)
    expect(ev('QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},1)')).toBe(15)
    expect(ev('QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},3)')).toBe(43)
    const d = '{13,12,11,8,4,3,2,1,1,1}'
    expect(ev(`PERCENTRANK.INC(${d},2)`)).toBe(0.333)
    expect(ev(`PERCENTRANK.INC(${d},4)`)).toBe(0.555)
    expect(ev(`PERCENTRANK.INC(${d},8)`)).toBe(0.666)
    expect(ev(`PERCENTRANK.INC(${d},5)`)).toBe(0.583)
    const e = '{1,2,3,6,6,6,7,8,9}'
    expect(ev(`PERCENTRANK.EXC(${e},7)`)).toBe(0.7)
    expect(ev(`PERCENTRANK.EXC(${e},5.43)`)).toBe(0.381)
    expect(ev(`PERCENTRANK.EXC(${e},5.43,1)`)).toBe(0.3)
  })

  it('FREQUENCY', () => {
    expect(ev('FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})')).toEqual([[1], [2], [4], [2]])
  })
})

describe('correlation and regression', () => {
  it('CORREL / COVARIANCE / SLOPE / INTERCEPT / RSQ / STEYX / FORECAST', () => {
    near('CORREL({3,2,4,5,6},{9,7,12,15,17})', 0.997054486)
    near('PEARSON({9,7,5,3,1},{10,6,1,5,3})', 0.699379)
    expect(ev('COVARIANCE.P({3,2,4,5,6},{9,7,12,15,17})')).toBeCloseTo(5.2, 9)
    near('COVARIANCE.S({2,4,8},{5,11,12})', 9.666666667)
    const y = '{2,3,9,1,8,7,5}'
    const x = '{6,5,11,7,5,4,4}'
    near(`SLOPE(${y},${x})`, 0.305555556)
    near('INTERCEPT({2,3,9,1,8},{6,5,11,7,5})', 0.048387097)
    near(`RSQ(${y},${x})`, 0.057950192)
    near(`STEYX(${y},${x})`, 3.305718950)
    near('FORECAST(30,{6,7,9,15,21},{20,28,31,38,40})', 10.607253)
    near('FORECAST.LINEAR(30,{6,7,9,15,21},{20,28,31,38,40})', 10.607253)
  })

  it('LINEST / LOGEST / TREND / GROWTH', () => {
    const r = ev('LINEST({1,9,5,7},{0,4,2,3})') as number[][]
    expect(r[0][0]).toBeCloseTo(2, 9)
    expect(r[0][1]).toBeCloseTo(1, 9)
    const st = ev('LINEST({1,9,5,7},{0,4,2,3},TRUE,TRUE)') as number[][]
    expect(st.length).toBe(5)
    expect(st[2][0]).toBeCloseTo(1, 9) // r^2 for an exact fit
    const sales = '{133890;135000;135790;137300;138130;139100;139900;141120;141890;143230;144000;145290}'
    const months = '{1;2;3;4;5;6;7;8;9;10;11;12}'
    const tr = ev(`TREND(${sales},${months},{13;14;15;16;17})`) as number[][]
    expect(tr.map((x) => x[0])).toEqual([146171.5152, 147189.697, 148207.8788, 149226.0606, 150244.2424].map((v) => expect.closeTo(v, 3)))
    const units = '{33100;47300;69000;102000;150000;220000}'
    const m = '{11;12;13;14;15;16}'
    const g = ev(`GROWTH(${units},${m},{17;18})`) as number[][]
    expect(g[0][0]).toBeCloseTo(320196.7184, 3)
    expect(g[1][0]).toBeCloseTo(468536.0539, 3)
    const lg = ev(`LOGEST(${units},${m})`) as number[][]
    expect(lg[0][0]).toBeCloseTo(1.463275628, 8)
    expect(lg[0][1]).toBeCloseTo(495.3047702, 5)
  })
})

describe('distributions', () => {
  it('normal and lognormal', () => {
    near('NORM.DIST(42,40,1.5,TRUE)', 0.908788726)
    near('NORM.DIST(42,40,1.5,FALSE)', 0.10934005)
    near('NORMDIST(42,40,1.5,TRUE)', 0.908788726)
    near('NORM.INV(0.908789,40,1.5)', 42.000002, 5)
    near('NORM.S.DIST(1.333333,TRUE)', 0.908788726)
    near('NORM.S.DIST(1.333333,FALSE)', 0.164010148)
    near('NORMSDIST(1.333333)', 0.908788726)
    near('NORM.S.INV(0.908789)', 1.3333347, 6)
    near('NORMSINV(0.908789)', 1.3333347, 6)
    near('LOGNORM.DIST(4,3.5,1.2,TRUE)', 0.039083556)
    near('LOGNORM.DIST(4,3.5,1.2,FALSE)', 0.017617597)
    near('LOGNORM.INV(0.039084,3.5,1.2)', 4.0000252, 5)
    near('LOGNORMDIST(4,3.5,1.2)', 0.039083556)
    near('PHI(0.75)', 0.301137432)
    near('GAUSS(2)', 0.477249868)
    expect(ev('NORM.DIST(1,0,0,TRUE)')).toEqual(err('#NUM!'))
  })

  it('discrete distributions', () => {
    near('BINOM.DIST(6,10,0.5,FALSE)', 0.205078125)
    near('BINOM.DIST(6,10,0.5,TRUE)', 0.828125)
    near('BINOM.DIST.RANGE(60,0.75,48)', 0.083974967)
    near('BINOM.DIST.RANGE(60,0.75,45,50)', 0.523629793)
    expect(ev('BINOM.INV(6,0.5,0.75)')).toBe(4)
    expect(ev('CRITBINOM(6,0.5,0.75)')).toBe(4)
    near('NEGBINOM.DIST(10,5,0.25,TRUE)', 0.3135141)
    near('NEGBINOM.DIST(10,5,0.25,FALSE)', 0.0550487)
    near('NEGBINOMDIST(10,5,0.25)', 0.0550487)
    near('POISSON.DIST(2,5,TRUE)', 0.124652019)
    near('POISSON.DIST(2,5,FALSE)', 0.084224337)
    near('HYPGEOM.DIST(1,4,8,20,TRUE)', 0.465428277)
    near('HYPGEOM.DIST(1,4,8,20,FALSE)', 0.363261094)
    near('PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)', 0.1)
    near('PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)', 0.8)
  })

  it('continuous distributions', () => {
    near('EXPON.DIST(0.2,10,TRUE)', 0.864664717)
    near('EXPON.DIST(0.2,10,FALSE)', 1.353352832)
    near('GAMMA.DIST(10.00001131,9,2,FALSE)', 0.032639)
    near('GAMMA.DIST(10.00001131,9,2,TRUE)', 0.068094)
    near('GAMMA.INV(0.068094,9,2)', 10.0000112, 4)
    near('BETA.DIST(2,8,10,TRUE,1,3)', 0.6854706)
    near('BETA.DIST(2,8,10,FALSE,1,3)', 1.4837646)
    near('BETA.INV(0.685470581,8,10,1,3)', 2, 6)
    near('BETADIST(2,8,10,1,3)', 0.6854706)
    near('WEIBULL.DIST(105,20,100,TRUE)', 0.929581)
    near('WEIBULL.DIST(105,20,100,FALSE)', 0.035589)
    near('GAMMA(2.5)', 1.329340388)
    near('GAMMALN(4)', 1.791759469)
    near('GAMMALN.PRECISE(4)', 1.791759469)
    near('FISHER(0.75)', 0.972955075)
    near('FISHERINV(0.972955)', 0.75)
    expect(ev('GAMMA(0)')).toEqual(err('#NUM!'))
  })

  it('chi-squared, t and F', () => {
    near('CHISQ.DIST(0.5,1,TRUE)', 0.52049988)
    near('CHISQ.DIST(2,3,FALSE)', 0.20755375)
    near('CHISQ.DIST.RT(18.307,10)', 0.0500006)
    near('CHIDIST(18.307,10)', 0.0500006)
    near('CHISQ.INV(0.93,1)', 3.283020287)
    near('CHISQ.INV.RT(0.050001,10)', 18.306973, 5)
    near('T.DIST(60,1,TRUE)', 0.99469533)
    near('T.DIST(8,3,FALSE)', 0.00073691)
    near('T.DIST.2T(1.959999998,60)', 0.054644930)
    near('T.DIST.RT(1.959999998,60)', 0.027322465)
    near('TDIST(1.959999998,60,2)', 0.054644930)
    near('T.INV(0.75,2)', 0.8164966)
    near('T.INV.2T(0.546449,60)', 0.606533, 5)
    near('TINV(0.546449,60)', 0.606533, 5)
    near('F.DIST(15.2069,6,4,TRUE)', 0.99)
    near('F.DIST(15.2069,6,4,FALSE)', 0.0012238)
    near('F.DIST.RT(15.2069,6,4)', 0.01)
    near('FDIST(15.2069,6,4)', 0.01)
    near('F.INV(0.01,6,4)', 0.10930991)
    near('F.INV.RT(0.01,6,4)', 15.20686, 4)
  })

  it('statistical tests and confidence intervals', () => {
    near('T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)', 0.196016)
    near('F.TEST({6,7,9,15,21},{20,28,31,38,40})', 0.648317847)
    near('CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})', 0.000308192, 8)
    near('Z.TEST({3,6,7,8,6,5,4,2,1,9},4)', 0.090574)
    near('CONFIDENCE.NORM(0.05,2.5,50)', 0.692951912)
    near('CONFIDENCE(0.05,2.5,50)', 0.692951912)
    near('CONFIDENCE.T(0.05,1,50)', 0.284196855)
  })
})
