/**
 * Quadratic program, the inner problem of the nonlinear method:
 *   minimise ½ x'Gx + g'x  subject to  a_i x + b_i (= | >=) 0,  G positive definite.
 * The dual active set method of Goldfarb and Idnani (1983): it starts at the free minimum and adds
 * violated constraints one at a time.
 */
export interface QpRow {
  a: Float64Array
  b: number
}
export interface QpResult {
  x: Float64Array
  /** Multipliers, for the equalities and then the inequalities (>= 0). */
  u: Float64Array
}

export function solveQp(G: Float64Array[], g: Float64Array, eq: QpRow[], ineq: QpRow[]): QpResult | null {
  const n = g.length, p = eq.length, m = ineq.length
  const L = cholesky(G)
  if (!L) return null
  // J = L^-T; its columns are G-orthonormal.
  const J: Float64Array[] = Array.from({ length: n }, () => new Float64Array(n))
  let trace = 0, jtrace = 0
  for (let i = 0; i < n; i++) {
    trace += G[i][i]
    const e = new Float64Array(n)
    e[i] = 1
    for (let r = 0; r < n; r++) { for (let k = 0; k < r; k++) e[r] -= L[r][k] * e[k]; e[r] /= L[r][r] }
    for (let j = 0; j < n; j++) J[i][j] = e[j] // (L^-1)[j][i]
    jtrace += J[i][i]
  }
  const x = new Float64Array(n)
  for (let i = 0; i < n; i++) x[i] = -g[i]
  for (let r = 0; r < n; r++) { for (let k = 0; k < r; k++) x[r] -= L[r][k] * x[k]; x[r] /= L[r][r] }
  for (let r = n - 1; r >= 0; r--) { for (let k = r + 1; k < n; k++) x[r] -= L[k][r] * x[k]; x[r] /= L[r][r] }

  const R: Float64Array[] = Array.from({ length: n }, () => new Float64Array(n))
  const d = new Float64Array(n), z = new Float64Array(n), r = new Float64Array(n)
  const u = new Float64Array(n + 1), A = new Int32Array(n + 1)
  const active = new Uint8Array(m), excluded = new Uint8Array(m)
  let q = 0, rnorm = 1
  const EPS = 2.2e-16
  const dot = (a: Float64Array, b: Float64Array) => { let s = 0; for (let i = 0; i < n; i++) s += a[i] * b[i]; return s }
  const direction = (a: Float64Array) => {
    for (let j = 0; j < n; j++) { let s = 0; for (let i = 0; i < n; i++) s += J[i][j] * a[i]; d[j] = s }
    for (let i = 0; i < n; i++) { let s = 0; for (let j = q; j < n; j++) s += J[i][j] * d[j]; z[i] = s }
    for (let i = q - 1; i >= 0; i--) { let s = d[i]; for (let j = i + 1; j < q; j++) s -= R[i][j] * r[j]; r[i] = s / R[i][i] }
  }
  const add = (): boolean => {
    for (let j = n - 1; j > q; j--) {
      let cc = d[j - 1], ss = d[j]
      const h = Math.hypot(cc, ss)
      if (h < EPS) continue
      d[j] = 0
      ss /= h
      cc /= h
      if (cc < 0) { cc = -cc; ss = -ss; d[j - 1] = -h } else d[j - 1] = h
      const xny = ss / (1 + cc)
      for (let k = 0; k < n; k++) {
        const t1 = J[k][j - 1], t2 = J[k][j]
        J[k][j - 1] = t1 * cc + t2 * ss
        J[k][j] = xny * (t1 + J[k][j - 1]) - t2
      }
    }
    q++
    for (let i = 0; i < q; i++) R[i][q - 1] = d[i]
    if (Math.abs(d[q - 1]) <= EPS * rnorm) return false
    rnorm = Math.max(rnorm, Math.abs(d[q - 1]))
    return true
  }
  const drop = (l: number) => {
    let qq = -1
    for (let i = 0; i < q; i++) if (A[i] === l) { qq = i; break }
    if (qq < 0) return
    for (let i = qq; i < q - 1; i++) { A[i] = A[i + 1]; u[i] = u[i + 1]; for (let j = 0; j < n; j++) R[j][i] = R[j][i + 1] }
    A[q - 1] = A[q]
    u[q - 1] = u[q]
    A[q] = 0
    u[q] = 0
    for (let j = 0; j < q; j++) R[j][q - 1] = 0
    q--
    if (!q) return
    for (let j = qq; j < q; j++) {
      let cc = R[j][j], ss = R[j + 1][j]
      const h = Math.hypot(cc, ss)
      if (h < EPS) continue
      cc /= h
      ss /= h
      R[j + 1][j] = 0
      if (cc < 0) { R[j][j] = -h; cc = -cc; ss = -ss } else R[j][j] = h
      const xny = ss / (1 + cc)
      for (let k = j + 1; k < q; k++) {
        const t1 = R[j][k], t2 = R[j + 1][k]
        R[j][k] = t1 * cc + t2 * ss
        R[j + 1][k] = xny * (t1 + R[j][k]) - t2
      }
      for (let k = 0; k < n; k++) {
        const t1 = J[k][j], t2 = J[k][j + 1]
        J[k][j] = t1 * cc + t2 * ss
        J[k][j + 1] = xny * (J[k][j] + t1) - t2
      }
    }
  }

  const eqAt = new Int32Array(p).fill(-1)
  for (let i = 0; i < p; i++) {
    const { a, b } = eq[i]
    direction(a)
    const zz = dot(z, z), size = Math.sqrt(dot(a, a)) || 1, off = dot(a, x) + b
    if (zz <= EPS * 100 * size * size * (jtrace / n) ** 2 || q >= n) {
      // Depends on the equations before it: nothing to do when it agrees with them.
      if (Math.abs(off) > 1e-9 * Math.max(1, Math.abs(b), size)) return null
      continue
    }
    const t = -off / dot(z, a)
    for (let k = 0; k < n; k++) x[k] += t * z[k]
    u[q] = t
    for (let k = 0; k < q; k++) u[k] -= t * r[k]
    A[q] = -i - 1
    eqAt[i] = q
    if (!add()) return null
  }
  const fixed = q
  const out = (): QpResult => {
    const all = new Float64Array(p + m)
    for (let i = 0; i < p; i++) if (eqAt[i] >= 0) all[i] = u[eqAt[i]]
    for (let k = fixed; k < q; k++) all[p + A[k]] = u[k]
    return { x, u: all }
  }
  // (equalities keep their places: only the entries after them are dropped)
  const s = new Float64Array(m)
  for (let iter = 0; iter < 50 * (n + m) + 200; iter++) {
    let ip = -1, ss = 0
    for (let i = 0; i < m; i++) {
      s[i] = dot(ineq[i].a, x) + ineq[i].b
      const tol = 1e-12 * Math.max(1, Math.abs(ineq[i].b), trace * jtrace > 1e12 ? 100 : 1)
      if (s[i] < ss - tol && !active[i] && !excluded[i]) { ss = s[i]; ip = i }
    }
    if (ip < 0) return out()
    const a = ineq[ip].a
    u[q] = 0
    A[q] = ip
    const keepU = u.slice(), keepA = A.slice(), keepX = x.slice(), keepQ = q
    for (;;) {
      direction(a)
      let t1 = Infinity, l = -1
      for (let k = fixed; k < q; k++) if (r[k] > 0 && u[k] / r[k] < t1) { t1 = u[k] / r[k]; l = A[k] }
      const zz = dot(z, z), za = dot(z, a)
      const t2 = zz > EPS * 100 && za > 0 ? -s[ip] / za : Infinity
      const t = Math.min(t1, t2)
      if (t === Infinity) return null
      if (t2 === Infinity) {
        for (let k = 0; k < q; k++) u[k] -= t * r[k]
        u[q] += t
        active[l] = 0
        drop(l)
        continue
      }
      for (let k = 0; k < n; k++) x[k] += t * z[k]
      for (let k = 0; k < q; k++) u[k] -= t * r[k]
      u[q] += t
      if (t === t2) {
        if (add()) { active[ip] = 1; excluded.fill(0) } else {
          excluded[ip] = 1
          drop(ip)
          active.fill(0)
          for (let k = fixed; k < keepQ; k++) active[keepA[k]] = 1
          if (q === keepQ) { u.set(keepU); A.set(keepA); x.set(keepX) } else for (let k = fixed; k < q; k++) active[A[k]] = 1
        }
        break
      }
      active[l] = 0
      drop(l)
      s[ip] = dot(a, x) + ineq[ip].b
    }
  }
  return null
}

function cholesky(G: Float64Array[]): Float64Array[] | null {
  const n = G.length, L = G.map((r) => Float64Array.from(r))
  for (let i = 0; i < n; i++) for (let j = 0; j <= i; j++) {
    let s = L[i][j]
    for (let k = 0; k < j; k++) s -= L[i][k] * L[j][k]
    if (i === j) { if (!(s > 0)) return null; L[i][i] = Math.sqrt(s) } else L[i][j] = s / L[j][j]
  }
  return L
}
