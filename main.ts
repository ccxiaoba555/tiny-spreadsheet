// tiny-spreadsheet: an evaluator for make.fun's tiny formula subset (SPEC v1).
// Reads every workbook under the input dir, evaluates each formula cell and
// writes values.txt per instance. Node 22, no dependencies.
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const INPUT = process.env.MAKEFUN_INPUT_DIR ?? '/input';
const OUTPUT = process.env.MAKEFUN_OUTPUT_DIR ?? '/output';

// ---------- values ----------
// A value is one of:
//   { k: 'n', v: number }  number
//   { k: 's', v: string }  text
//   { k: 'b', v: boolean } boolean
//   { k: 'e', v: string }  error code
//   BLANK                  blank cell
type Val =
  | { k: 'n'; v: number }
  | { k: 's'; v: string }
  | { k: 'b'; v: boolean }
  | { k: 'e'; v: string };
const BLANK: Val | null = null;
const num = (v: number): Val => ({ k: 'n', v });
const txt = (v: string): Val => ({ k: 's', v });
const bool = (v: boolean): Val => ({ k: 'b', v });
const err = (v: string): Val => ({ k: 'e', v });
const ERR_DIV = err('#DIV/0!');
const ERR_VAL = err('#VALUE!');
const ERR_REF = err('#REF!');
const ERR_NAME = err('#NAME?');
const ERR_NA = err('#N/A');
const ERR_NUM = err('#NUM!');
const ERR_CIRC = err('#CIRC!');
const isErr = (v: Val | null): v is Val => v !== null && v.k === 'e';

// ---------- coercions ----------
const NUMTEXT = /^[+-]?(\d+(\.\d+)?|\.\d+)([eE][+-]?\d+)?%?$/;
function toNumber(v: Val | null): Val {
  if (isErr(v)) return v;
  if (v === null) return num(0);
  if (v.k === 'n') return v;
  if (v.k === 'b') return num(v.v ? 1 : 0);
  const s = v.v.trim();
  if (!NUMTEXT.test(s)) return ERR_VAL;
  let x = Number(s.replace(/%$/, ''));
  if (s.endsWith('%')) x /= 100;
  return num(x);
}
function numText(x: number): string {
  // fifteen significant digits, the way the spec formats a number as text
  return String(Number(x.toPrecision(15)));
}
function toText(v: Val | null): Val {
  if (isErr(v)) return v;
  if (v === null) return txt('');
  if (v.k === 's') return v;
  if (v.k === 'b') return txt(v.v ? 'TRUE' : 'FALSE');
  return txt(numText(v.v));
}
function toBool(v: Val | null): Val {
  if (isErr(v)) return v;
  if (v === null) return bool(false);
  if (v.k === 'b') return v;
  if (v.k === 'n') return bool(v.v !== 0);
  const s = v.v.toLowerCase();
  if (s === 'true') return bool(true);
  if (s === 'false') return bool(false);
  return ERR_VAL;
}
function toInt(v: Val | null): Val {
  const n = toNumber(v);
  if (isErr(n)) return n;
  return num(Math.trunc((n as { v: number }).v));
}

// comparison of two non-error values, Excel-style type order number < text < boolean
function typeRank(v: Val): number {
  return v.k === 'n' ? 0 : v.k === 's' ? 1 : 2;
}
function compareVals(a: Val, b: Val): number {
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (a.k === 'n' && b.k === 'n') return a.v < b.v ? -1 : a.v > b.v ? 1 : 0;
  if (a.k === 's' && b.k === 's') {
    const x = a.v.toLowerCase();
    const y = b.v.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  const x = (a as { v: boolean }).v ? 1 : 0;
  const y = (b as { v: boolean }).v ? 1 : 0;
  return x - y;
}
// a blank in a comparison takes the other side's type
function blankAs(other: Val): Val {
  if (other.k === 'n') return num(0);
  if (other.k === 's') return txt('');
  return bool(false);
}

// ---------- dates ----------
// serial = days since 1899-12-30; unix day = serial - 25569
function daysFromCivil(y: number, m: number, d: number): number {
  const yy = m <= 2 ? y - 1 : y;
  const era = Math.floor(yy / 400);
  const yoe = yy - era * 400;
  const mp = (m + 9) % 12;
  const doy = Math.floor((153 * mp + 2) / 5) + d - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}
function civilFromDays(z: number): [number, number, number] {
  const zz = z + 719468;
  const era = Math.floor(zz / 146097);
  const doe = zz - era * 146097;
  const yoe = Math.floor(
    (doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365,
  );
  const y = yoe + era * 400;
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const d = doy - Math.floor((153 * mp + 2) / 5) + 1;
  const m = mp < 10 ? mp + 3 : mp - 9;
  return [m <= 2 ? y + 1 : y, m, d];
}

// ---------- tokenizer / parser ----------
type Node =
  | { t: 'num'; v: number }
  | { t: 'str'; v: string }
  | { t: 'bool'; v: boolean }
  | { t: 'ref'; ref: string }
  | { t: 'range'; a: string; b: string }
  | { t: 'name' } // bare word: #NAME?
  | { t: 'call'; name: string; args: Node[] }
  | { t: 'un'; op: string; x: Node }
  | { t: 'pct'; x: Node }
  | { t: 'bin'; op: string; l: Node; r: Node };

interface Tok {
  kind: 'num' | 'str' | 'word' | 'ref' | 'op' | 'end';
  v: string;
}
function tokenize(src: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  const isDigit = (c: string) => c >= '0' && c <= '9';
  const isAlpha = (c: string) => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
  while (i < src.length) {
    const c = src[i];
    if (c === ' ' || c === '\t') { i++; continue; }
    if (isDigit(c)) {
      let j = i;
      while (j < src.length && isDigit(src[j])) j++;
      if (src[j] === '.' && j + 1 < src.length && isDigit(src[j + 1])) {
        j++;
        while (j < src.length && isDigit(src[j])) j++;
      }
      toks.push({ kind: 'num', v: src.slice(i, j) });
      i = j;
      continue;
    }
    if (c === '"') {
      let j = i + 1;
      let out = '';
      while (j < src.length) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') { out += '"'; j += 2; continue; }
          j++;
          break;
        }
        out += src[j];
        j++;
      }
      toks.push({ kind: 'str', v: out });
      i = j;
      continue;
    }
    if (c === '$' || isAlpha(c)) {
      // a word: letters, digits, $, _ and . (function names, refs, TRUE/FALSE)
      let j = i;
      while (j < src.length && (isAlpha(src[j]) || isDigit(src[j]) || src[j] === '$' || src[j] === '_' || src[j] === '.')) j++;
      const w = src.slice(i, j);
      const m = /^\$?([A-Za-z])\$?(\d+)$/.exec(w);
      if (m) toks.push({ kind: 'ref', v: m[1].toUpperCase() + m[2] });
      else toks.push({ kind: 'word', v: w });
      i = j;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      toks.push({ kind: 'op', v: two });
      i += 2;
      continue;
    }
    if ('+-*/^%&=<>(),:'.includes(c)) {
      toks.push({ kind: 'op', v: c });
      i++;
      continue;
    }
    i++; // instances always parse; skip anything unexpected
  }
  toks.push({ kind: 'end', v: '' });
  return toks;
}

const FUNCTIONS = new Set([
  'SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'IF', 'VLOOKUP', 'INDEX', 'MATCH',
  'CONCAT', 'LEFT', 'RIGHT', 'LEN', 'DATE', 'YEAR', 'MONTH', 'DAY',
]);

class Parser {
  private pos = 0;
  private toks: Tok[];
  constructor(toks: Tok[]) { this.toks = toks; }
  private peek(): Tok { return this.toks[this.pos]; }
  private next(): Tok { return this.toks[this.pos++]; }
  private atOp(v: string): boolean {
    const t = this.peek();
    return t.kind === 'op' && t.v === v;
  }
  parse(): Node { return this.comparison(); }
  private comparison(): Node {
    let l = this.concat();
    for (;;) {
      const t = this.peek();
      if (t.kind === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t.v)) {
        this.next();
        l = { t: 'bin', op: t.v, l, r: this.concat() };
      } else return l;
    }
  }
  private concat(): Node {
    let l = this.additive();
    while (this.atOp('&')) {
      this.next();
      l = { t: 'bin', op: '&', l, r: this.additive() };
    }
    return l;
  }
  private additive(): Node {
    let l = this.multiplicative();
    for (;;) {
      if (this.atOp('+')) { this.next(); l = { t: 'bin', op: '+', l, r: this.multiplicative() }; }
      else if (this.atOp('-')) { this.next(); l = { t: 'bin', op: '-', l, r: this.multiplicative() }; }
      else return l;
    }
  }
  private multiplicative(): Node {
    let l = this.power();
    for (;;) {
      if (this.atOp('*')) { this.next(); l = { t: 'bin', op: '*', l, r: this.power() }; }
      else if (this.atOp('/')) { this.next(); l = { t: 'bin', op: '/', l, r: this.power() }; }
      else return l;
    }
  }
  private power(): Node {
    let l = this.signed();
    while (this.atOp('^')) {
      this.next();
      l = { t: 'bin', op: '^', l, r: this.signed() };
    }
    return l;
  }
  private signed(): Node {
    if (this.atOp('-')) { this.next(); return { t: 'un', op: '-', x: this.signed() }; }
    if (this.atOp('+')) { this.next(); return { t: 'un', op: '+', x: this.signed() }; }
    return this.postfix();
  }
  private postfix(): Node {
    let x = this.primary();
    while (this.atOp('%')) {
      this.next();
      x = { t: 'pct', x };
    }
    return x;
  }
  private primary(): Node {
    const t = this.next();
    if (t.kind === 'num') return { t: 'num', v: Number(t.v) };
    if (t.kind === 'str') return { t: 'str', v: t.v };
    if (t.kind === 'ref') {
      if (this.atOp(':')) {
        this.next();
        const t2 = this.next();
        if (t2.kind === 'ref') return { t: 'range', a: t.v, b: t2.v };
        return { t: 'name' };
      }
      return { t: 'ref', ref: t.v };
    }
    if (t.kind === 'word') {
      const up = t.v.toUpperCase();
      if (this.atOp('(')) {
        this.next();
        const args: Node[] = [];
        if (!this.atOp(')')) {
          args.push(this.comparison());
          while (this.atOp(',')) { this.next(); args.push(this.comparison()); }
        }
        if (this.atOp(')')) this.next();
        if (!FUNCTIONS.has(up)) return { t: 'name' }; // unknown call: #NAME?, args never evaluated
        return { t: 'call', name: up, args };
      }
      if (up === 'TRUE') return { t: 'bool', v: true };
      if (up === 'FALSE') return { t: 'bool', v: false };
      return { t: 'name' };
    }
    if (t.kind === 'op' && t.v === '(') {
      const x = this.comparison();
      if (this.atOp(')')) this.next();
      return x;
    }
    return { t: 'name' };
  }
}

// ---------- workbook ----------
interface Sheet {
  cells: Map<string, Val | null>; // literal values for non-formula cells
  formulas: Map<string, Node>; // parsed formula cells
  circ: Set<string>; // formula cells on a reference cycle
  cache: Map<string, Val | null>;
}

function colOf(ref: string): number { return ref.charCodeAt(0) - 64; }
function rowOf(ref: string): number { return Number(ref.slice(1)); }
function refOf(col: number, row: number): string {
  return String.fromCharCode(64 + col) + String(row);
}
function rangeCells(a: string, b: string): string[] {
  const c1 = Math.min(colOf(a), colOf(b));
  const c2 = Math.max(colOf(a), colOf(b));
  const r1 = Math.min(rowOf(a), rowOf(b));
  const r2 = Math.max(rowOf(a), rowOf(b));
  const out: string[] = [];
  for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(refOf(c, r));
  return out;
}

function collectRefs(n: Node, into: Set<string>): void {
  switch (n.t) {
    case 'ref': into.add(n.ref); break;
    case 'range': for (const r of rangeCells(n.a, n.b)) into.add(r); break;
    case 'call': for (const a of n.args) collectRefs(a, into); break;
    case 'un': case 'pct': collectRefs(n.x, into); break;
    case 'bin': collectRefs(n.l, into); collectRefs(n.r, into); break;
    default: break;
  }
}

function loadSheet(text: string): Sheet {
  const cells = new Map<string, Val | null>();
  const formulas = new Map<string, Node>();
  for (const line of text.split('\n')) {
    if (!line) continue;
    const tab = line.indexOf('\t');
    if (tab < 0) continue;
    const ref = line.slice(0, tab);
    const content = line.slice(tab + 1);
    if (content.startsWith('=')) {
      formulas.set(ref, new Parser(tokenize(content.slice(1))).parse());
    } else if (content.startsWith("'")) {
      cells.set(ref, txt(content.slice(1)));
    } else if (content === 'TRUE') {
      cells.set(ref, bool(true));
    } else if (content === 'FALSE') {
      cells.set(ref, bool(false));
    } else if (/^-?\d+(\.\d+)?$/.test(content)) {
      cells.set(ref, num(Number(content)));
    } else {
      cells.set(ref, txt(content));
    }
  }
  // reference graph cycles: a formula cell is #CIRC! when it can reach itself
  const edges = new Map<string, string[]>();
  for (const [ref, ast] of formulas) {
    const refs = new Set<string>();
    collectRefs(ast, refs);
    edges.set(ref, [...refs].filter((r) => formulas.has(r)));
  }
  const circ = new Set<string>();
  for (const ref of formulas.keys()) {
    const seen = new Set<string>();
    const stack = [...(edges.get(ref) ?? [])];
    while (stack.length) {
      const x = stack.pop()!;
      if (x === ref) { circ.add(ref); break; }
      if (seen.has(x)) continue;
      seen.add(x);
      for (const y of edges.get(x) ?? []) stack.push(y);
    }
  }
  return { cells, formulas, circ, cache: new Map() };
}

function cellValue(sh: Sheet, ref: string): Val | null {
  if (sh.formulas.has(ref)) {
    if (sh.circ.has(ref)) return ERR_CIRC;
    const hit = sh.cache.get(ref);
    if (hit !== undefined) return hit;
    const v = evaluate(sh, sh.formulas.get(ref)!);
    sh.cache.set(ref, v);
    return v;
  }
  return sh.cells.get(ref) ?? BLANK;
}

// a node read as cells: only a bare reference or range qualifies
function asCells(n: Node): string[] | null {
  if (n.t === 'ref') return [n.ref];
  if (n.t === 'range') return rangeCells(n.a, n.b);
  return null;
}

// ---------- evaluation ----------
function evaluate(sh: Sheet, n: Node): Val | null {
  switch (n.t) {
    case 'num': return num(n.v);
    case 'str': return txt(n.v);
    case 'bool': return bool(n.v);
    case 'name': return ERR_NAME;
    case 'ref': return cellValue(sh, n.ref);
    case 'range': return ERR_VAL; // a range where a single value is wanted
    case 'pct': {
      const x = toNumber(evaluate(sh, n.x));
      if (isErr(x)) return x;
      return num((x as { v: number }).v / 100);
    }
    case 'un': {
      if (n.op === '+') return evaluate(sh, n.x); // prefix + leaves its operand unchanged
      const x = toNumber(evaluate(sh, n.x));
      if (isErr(x)) return x;
      const v = -(x as { v: number }).v;
      return num(v === 0 ? 0 : v);
    }
    case 'bin': return evalBin(sh, n);
    case 'call': return evalCall(sh, n);
  }
}

function arith(op: string, a: number, b: number): Val {
  let r: number;
  if (op === '+') r = a + b;
  else if (op === '-') r = a - b;
  else if (op === '*') r = a * b;
  else if (op === '/') {
    if (b === 0) return ERR_DIV;
    r = a / b;
  } else {
    // ^
    if (a === 0 && b === 0) return ERR_NUM;
    if (a === 0 && b < 0) return ERR_DIV;
    r = Math.pow(a, b);
    if (Number.isNaN(r)) return ERR_NUM;
  }
  if (!Number.isFinite(r)) return ERR_NUM;
  return num(r);
}

function evalBin(sh: Sheet, n: { op: string; l: Node; r: Node }): Val | null {
  const op = n.op;
  if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
    let l = evaluate(sh, n.l);
    if (isErr(l)) return l;
    let r = evaluate(sh, n.r);
    if (isErr(r)) return r;
    if (l === null && r === null) return bool(op === '=' || op === '<=' || op === '>=');
    if (l === null) l = blankAs(r as Val);
    if (r === null) r = blankAs(l as Val);
    const c = compareVals(l as Val, r as Val);
    switch (op) {
      case '=': return bool(c === 0);
      case '<>': return bool(c !== 0);
      case '<': return bool(c < 0);
      case '>': return bool(c > 0);
      case '<=': return bool(c <= 0);
      default: return bool(c >= 0);
    }
  }
  const lv = evaluate(sh, n.l);
  if (isErr(lv)) return lv;
  const rv = evaluate(sh, n.r);
  if (isErr(rv)) return rv;
  if (op === '&') {
    const a = toText(lv);
    if (isErr(a)) return a;
    const b = toText(rv);
    if (isErr(b)) return b;
    return txt((a as { v: string }).v + (b as { v: string }).v);
  }
  const a = toNumber(lv);
  if (isErr(a)) return a;
  const b = toNumber(rv);
  if (isErr(b)) return b;
  return arith(op, (a as { v: number }).v, (b as { v: number }).v);
}

// the shared lookup of VLOOKUP and MATCH over a list of cell values
function lookup(vals: (Val | null)[], target: Val, type: number): number {
  const sameType = (v: Val | null): v is Val =>
    v !== null && !isErr(v) && typeRank(v) === typeRank(target);
  if (type === 0) {
    for (let i = 0; i < vals.length; i++) {
      if (sameType(vals[i]) && compareVals(vals[i] as Val, target) === 0) return i;
    }
    return -1;
  }
  if (type === 1) {
    let found = -1;
    for (let i = 0; i < vals.length; i++) {
      if (!sameType(vals[i])) continue;
      const c = compareVals(vals[i] as Val, target);
      if (c > 0) break;
      found = i;
    }
    return found;
  }
  // type -1
  let found = -1;
  for (let i = 0; i < vals.length; i++) {
    if (!sameType(vals[i])) continue;
    const c = compareVals(vals[i] as Val, target);
    if (c < 0) break;
    found = i;
  }
  return found;
}

function evalCall(sh: Sheet, n: { name: string; args: Node[] }): Val | null {
  const { name, args } = n;
  const badCount = (min: number, max: number) => args.length < min || args.length > max;

  if (name === 'SUM' || name === 'AVERAGE' || name === 'MIN' || name === 'MAX' || name === 'COUNT') {
    if (args.length < 1) return ERR_VAL;
    const nums: number[] = [];
    for (const a of args) {
      const cells = asCells(a);
      if (cells) {
        for (const ref of cells) {
          const v = cellValue(sh, ref);
          if (name === 'COUNT') {
            if (v !== null && v.k === 'n') nums.push(v.v);
            continue;
          }
          if (isErr(v)) return v;
          if (v !== null && v.k === 'n') nums.push(v.v);
        }
      } else {
        const v = evaluate(sh, a);
        if (name === 'COUNT') {
          if (v !== null && (v.k === 'n' || v.k === 'b')) nums.push(1);
          else if (v !== null && v.k === 's') {
            const c = toNumber(v);
            if (!isErr(c)) nums.push(1);
          }
          continue;
        }
        const c = toNumber(v);
        if (isErr(c)) return c;
        nums.push((c as { v: number }).v);
      }
    }
    if (name === 'COUNT') return num(nums.length);
    if (name === 'MIN') return num(nums.length ? Math.min(...nums) : 0);
    if (name === 'MAX') return num(nums.length ? Math.max(...nums) : 0);
    let s = 0;
    for (const x of nums) s += x;
    if (!Number.isFinite(s)) return ERR_NUM;
    if (name === 'SUM') return num(s);
    if (nums.length === 0) return ERR_DIV;
    return num(s / nums.length);
  }

  if (name === 'IF') {
    if (badCount(2, 3)) return ERR_VAL;
    const c = toBool(evaluate(sh, args[0]));
    if (isErr(c)) return c;
    if ((c as { v: boolean }).v) return evaluate(sh, args[1]);
    return args.length === 3 ? evaluate(sh, args[2]) : bool(false);
  }

  if (name === 'CONCAT') {
    if (args.length < 1) return ERR_VAL;
    let out = '';
    for (const a of args) {
      const cells = asCells(a);
      if (cells) {
        for (const ref of cells) {
          const v = toText(cellValue(sh, ref));
          if (isErr(v)) return v;
          out += (v as { v: string }).v;
        }
      } else {
        const v = toText(evaluate(sh, a));
        if (isErr(v)) return v;
        out += (v as { v: string }).v;
      }
    }
    return txt(out);
  }

  if (name === 'VLOOKUP') {
    if (badCount(3, 4)) return ERR_VAL;
    const target = evaluate(sh, args[0]);
    if (isErr(target)) return target;
    if (target === null) return ERR_NA;
    const cells = asCells(args[1]);
    if (!cells) return ERR_VAL;
    const colArg = toInt(evaluate(sh, args[2]));
    if (isErr(colArg)) return colArg;
    let approx = true;
    if (args.length === 4) {
      const ap = toBool(evaluate(sh, args[3]));
      if (isErr(ap)) return ap;
      approx = (ap as { v: boolean }).v;
    }
    const a = (args[1] as { a?: string }).a ?? (args[1] as { ref: string }).ref;
    const b = (args[1] as { b?: string }).b ?? (args[1] as { ref: string }).ref;
    const width = Math.abs(colOf(a) - colOf(b)) + 1;
    const col = (colArg as { v: number }).v;
    if (col < 1) return ERR_VAL;
    if (col > width) return ERR_REF;
    const firstCol: (Val | null)[] = [];
    const rows = Math.abs(rowOf(a) - rowOf(b)) + 1;
    const topRow = Math.min(rowOf(a), rowOf(b));
    const leftCol = Math.min(colOf(a), colOf(b));
    for (let r = 0; r < rows; r++) firstCol.push(cellValue(sh, refOf(leftCol, topRow + r)));
    const hit = lookup(firstCol, target as Val, approx ? 1 : 0);
    if (hit < 0) return ERR_NA;
    return cellValue(sh, refOf(leftCol + col - 1, topRow + hit));
  }

  if (name === 'INDEX') {
    if (badCount(2, 3)) return ERR_VAL;
    const cells = asCells(args[0]);
    if (!cells) return ERR_VAL;
    const a = (args[0] as { a?: string }).a ?? (args[0] as { ref: string }).ref;
    const b = (args[0] as { b?: string }).b ?? (args[0] as { ref: string }).ref;
    const rows = Math.abs(rowOf(a) - rowOf(b)) + 1;
    const cols = Math.abs(colOf(a) - colOf(b)) + 1;
    const first = toInt(evaluate(sh, args[1]));
    if (isErr(first)) return first;
    let row = (first as { v: number }).v;
    let col = 1;
    if (args.length === 3) {
      const second = toInt(evaluate(sh, args[2]));
      if (isErr(second)) return second;
      col = (second as { v: number }).v;
    } else if (rows === 1 && cols > 1) {
      col = row;
      row = 1;
    }
    if (row < 1 || col < 1) return ERR_VAL;
    if (row > rows || col > cols) return ERR_REF;
    const topRow = Math.min(rowOf(a), rowOf(b));
    const leftCol = Math.min(colOf(a), colOf(b));
    return cellValue(sh, refOf(leftCol + col - 1, topRow + row - 1));
  }

  if (name === 'MATCH') {
    if (badCount(2, 3)) return ERR_VAL;
    const target = evaluate(sh, args[0]);
    if (isErr(target)) return target;
    if (target === null) return ERR_NA;
    const cells = asCells(args[1]);
    if (!cells) return ERR_VAL;
    let type = 1;
    if (args.length === 3) {
      const t = toInt(evaluate(sh, args[2]));
      if (isErr(t)) return t;
      type = Math.sign((t as { v: number }).v);
    }
    const a = (args[1] as { a?: string }).a ?? (args[1] as { ref: string }).ref;
    const b = (args[1] as { b?: string }).b ?? (args[1] as { ref: string }).ref;
    const rows = Math.abs(rowOf(a) - rowOf(b)) + 1;
    const cols = Math.abs(colOf(a) - colOf(b)) + 1;
    if (rows > 1 && cols > 1) return ERR_NA;
    const vals = cells.map((ref) => cellValue(sh, ref));
    const hit = lookup(vals, target as Val, type);
    if (hit < 0) return ERR_NA;
    return num(hit + 1);
  }

  if (name === 'LEFT' || name === 'RIGHT') {
    if (badCount(1, 2)) return ERR_VAL;
    const s = toText(evaluate(sh, args[0]));
    if (isErr(s)) return s;
    let count = 1;
    if (args.length === 2) {
      const c = toInt(evaluate(sh, args[1]));
      if (isErr(c)) return c;
      count = (c as { v: number }).v;
    }
    if (count < 0) return ERR_VAL;
    const str = (s as { v: string }).v;
    return txt(name === 'LEFT' ? str.slice(0, count) : str.slice(Math.max(0, str.length - count)));
  }

  if (name === 'LEN') {
    if (badCount(1, 1)) return ERR_VAL;
    const s = toText(evaluate(sh, args[0]));
    if (isErr(s)) return s;
    return num((s as { v: string }).v.length);
  }

  if (name === 'DATE') {
    if (badCount(3, 3)) return ERR_VAL;
    const parts: number[] = [];
    for (const a of args) {
      const v = toInt(evaluate(sh, a));
      if (isErr(v)) return v;
      parts.push((v as { v: number }).v);
    }
    const [y, m, d] = parts;
    if (y < 1900 || y > 9999) return ERR_NUM;
    const totalMonths = y * 12 + (m - 1);
    const y2 = Math.floor(totalMonths / 12);
    const m2 = totalMonths - y2 * 12 + 1;
    const serial = daysFromCivil(y2, m2, 1) + 25569 + (d - 1);
    if (serial < 61 || serial > 2958465) return ERR_NUM;
    return num(serial);
  }

  if (name === 'YEAR' || name === 'MONTH' || name === 'DAY') {
    if (badCount(1, 1)) return ERR_VAL;
    const v = toNumber(evaluate(sh, args[0]));
    if (isErr(v)) return v;
    const serial = Math.floor((v as { v: number }).v);
    if (serial < 61 || serial > 2958465) return ERR_NUM;
    const [y, m, d] = civilFromDays(serial - 25569);
    return num(name === 'YEAR' ? y : name === 'MONTH' ? m : d);
  }

  return ERR_NAME;
}

// ---------- output ----------
function format(v: Val | null): string {
  if (v === null) return '0'; // a formula whose value is blank answers 0
  if (v.k === 'n') return v.v === 0 ? '0' : String(v.v);
  if (v.k === 's') return JSON.stringify(v.v);
  if (v.k === 'b') return v.v ? 'TRUE' : 'FALSE';
  return v.v;
}

for (const id of readdirSync(INPUT).sort()) {
  const sh = loadSheet(readFileSync(join(INPUT, id, 'workbook.txt'), 'utf8'));
  const lines: string[] = [];
  for (const ref of sh.formulas.keys()) lines.push(`${ref}\t${format(cellValue(sh, ref))}`);
  mkdirSync(join(OUTPUT, id), { recursive: true });
  writeFileSync(join(OUTPUT, id, 'values.txt'), lines.map((l) => l + '\n').join(''));
}
