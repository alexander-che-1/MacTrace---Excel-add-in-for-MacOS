/*
 * MacTrace evaluator
 * ------------------
 * Computes the value of every part of a formula (each function call and each
 * operator expression) from the live values of the cells it references, so the
 * pane can show intermediate results in its Value column, as Arixcel does.
 *
 * It covers the common modelling functions. Anything it can't compute exactly
 * (an unsupported function, a defined name, OFFSET/INDIRECT, another workbook)
 * yields `undefined`, and everything built on it stays blank: the pane never
 * shows a guess. As a safety net the pane also compares the evaluator's result
 * for the whole formula with Excel's own value and hides all intermediate
 * values if they disagree.
 *
 * Values: number | string | boolean | null (blank cell) | {error:"#N/A"} |
 *         Matrix | undefined (unknown).
 *
 * Exposed as a global: window.MacTraceEval
 */
(function (global) {
  "use strict";

  var MAX_CELLS = 2000000; // don't build element-wise arrays bigger than this

  // ---- Values ---------------------------------------------------------------

  function Err(code) { return { error: code }; }
  function isErr(v) { return v != null && typeof v === "object" && typeof v.error === "string"; }

  // A rectangular block of values. `get(i, j)` returns a scalar (null = blank).
  function Matrix(rows, cols, get) { this.rows = rows; this.cols = cols; this.get = get; }
  function isM(v) { return v instanceof Matrix; }
  function fromArray(a) {
    var rows = a.length, cols = rows ? a[0].length : 0;
    return new Matrix(rows, cols, function (i, j) { return a[i] && a[i][j] !== undefined ? a[i][j] : null; });
  }
  function eachCell(m, fn) {
    for (var i = 0; i < m.rows; i++) for (var j = 0; j < m.cols; j++) fn(m.get(i, j), i, j);
  }
  // A whole-column/row range: only the used part was read; the rest is blank.
  function fromRange(r) {
    if (!r || !r.values) return undefined;
    var v = r.values, oR = r.offRow || 0, oC = r.offCol || 0;
    var rows = r.rows || v.length, cols = r.cols || (v.length ? v[0].length : 0);
    if (rows * cols === 1 && v.length) return cellValue(v[0][0], r.errors && r.errors[0][0]);
    return new Matrix(rows, cols, function (i, j) {
      var ii = i - oR, jj = j - oC;
      if (ii < 0 || jj < 0 || ii >= v.length || jj >= (v[ii] || []).length) return null;
      return cellValue(v[ii][jj], r.errors && r.errors[ii] && r.errors[ii][jj]);
    });
  }
  // Excel's values come back as numbers, strings ("" = blank), booleans, and
  // error text ("#N/A") flagged through valueTypes.
  function cellValue(x, isError) {
    if (isError) return Err(String(x));
    if (x === "" || x == null) return null;
    if (typeof x === "string" && /^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA)$/.test(x)) return Err(x);
    return x;
  }
  function scalarOf(v) {
    if (isM(v)) return v.rows >= 1 && v.cols >= 1 ? v.get(0, 0) : Err("#VALUE!");
    return v;
  }

  // ---- Coercion -------------------------------------------------------------

  function toNum(v) {
    v = scalarOf(v);
    if (v === undefined) return undefined;
    if (isErr(v)) return v;
    if (v === null) return 0;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    var s = String(v).trim();
    if (s === "") return 0;
    var pct = /%$/.test(s);
    var n = Number(s.replace(/%$/, "").replace(/\s/g, ""));
    if (!isFinite(n)) return Err("#VALUE!");
    return pct ? n / 100 : n;
  }
  function toBool(v) {
    v = scalarOf(v);
    if (v === undefined || isErr(v)) return v;
    if (v === null) return false;
    if (typeof v === "boolean") return v;
    if (typeof v === "number") return v !== 0;
    var s = String(v).toUpperCase();
    if (s === "TRUE") return true;
    if (s === "FALSE") return false;
    return Err("#VALUE!");
  }
  function toStr(v) {
    v = scalarOf(v);
    if (v === undefined || isErr(v)) return v;
    if (v === null) return "";
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (typeof v === "number") return String(Math.round(v * 1e12) / 1e12);
    return String(v);
  }

  // Apply a scalar function element-wise over matrices (Excel broadcasting:
  // a single row/column stretches across the other operand).
  function lift(args, fn) {
    var dims = null;
    for (var k = 0; k < args.length; k++) {
      if (args[k] === undefined) return undefined;
      if (isM(args[k])) {
        var a = args[k];
        if (!dims) dims = { r: a.rows, c: a.cols };
        else { dims.r = Math.max(dims.r, a.rows); dims.c = Math.max(dims.c, a.cols); }
      }
    }
    if (!dims) return fn.apply(null, args);
    if (dims.r * dims.c > MAX_CELLS) return undefined;
    var out = [];
    for (var i = 0; i < dims.r; i++) {
      var row = [];
      for (var j = 0; j < dims.c; j++) {
        var vals = args.map(function (x) {
          if (!isM(x)) return x;
          var ii = x.rows === 1 ? 0 : i, jj = x.cols === 1 ? 0 : j;
          return ii < x.rows && jj < x.cols ? x.get(ii, jj) : Err("#N/A");
        });
        row.push(fn.apply(null, vals));
      }
      out.push(row);
    }
    return fromArray(out);
  }

  // ---- Operators ------------------------------------------------------------

  function arith(op) {
    return function (a, b) {
      var x = toNum(a), y = toNum(b);
      if (x === undefined || y === undefined) return undefined;
      if (isErr(x)) return x;
      if (isErr(y)) return y;
      switch (op) {
        case "+": return x + y;
        case "-": return x - y;
        case "*": return x * y;
        case "/": return y === 0 ? Err("#DIV/0!") : x / y;
        case "^": var p = Math.pow(x, y); return isFinite(p) ? p : Err("#NUM!");
      }
    };
  }
  // Excel ordering: numbers < text < logicals; text compares case-insensitively.
  function typeRank(v) { return typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2; }
  function cmp(a, b) {
    if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
    if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
    var ra = typeRank(a), rb = typeRank(b);
    if (ra !== rb) return ra - rb;
    if (ra === 1) { a = a.toLowerCase(); b = b.toLowerCase(); }
    if (ra === 2) { a = a ? 1 : 0; b = b ? 1 : 0; }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  function compare(op) {
    return function (a, b) {
      a = scalarOf(a); b = scalarOf(b);
      if (a === undefined || b === undefined) return undefined;
      if (isErr(a)) return a;
      if (isErr(b)) return b;
      var c = cmp(a, b);
      switch (op) {
        case "=": return c === 0;
        case "<>": return c !== 0;
        case "<": return c < 0;
        case ">": return c > 0;
        case "<=": return c <= 0;
        case ">=": return c >= 0;
      }
    };
  }
  function concat(a, b) {
    var x = toStr(a), y = toStr(b);
    if (x === undefined || y === undefined) return undefined;
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    return x + y;
  }

  // ---- Helpers for functions ------------------------------------------------

  // Every value an aggregate sees. Cells of a range/array give only numbers
  // (text, logicals and blanks are skipped); a value typed directly into the
  // argument list is coerced. Returns {nums, err} or undefined.
  function collectNums(args, opts) {
    var nums = [], err = null, unknown = false;
    args.forEach(function (a) {
      if (a === undefined) { unknown = true; return; }
      if (isM(a)) {
        eachCell(a, function (v) {
          if (err) return;
          if (isErr(v)) err = v;
          else if (typeof v === "number") nums.push(v);
          else if (opts && opts.countAll && v !== null) nums.push(v);
        });
      } else if (isErr(a)) {
        err = err || a;
      } else if (a === null) {
        // a single blank cell reference: skipped like a blank in a range
      } else if (opts && opts.countAll) {
        nums.push(a);
      } else if (typeof a === "number" || typeof a === "boolean") {
        nums.push(typeof a === "boolean" ? (a ? 1 : 0) : a);
      } else {
        var n = toNum(a);
        if (isErr(n)) err = err || n; else nums.push(n);
      }
    });
    if (unknown) return undefined;
    return { nums: nums, err: err };
  }

  // SUMIF-style criteria: ">0", "<>x", "=5", "app*", 12, TRUE.
  function criterion(c) {
    c = scalarOf(c);
    if (c === undefined) return undefined;
    if (isErr(c)) return function () { return false; };
    var op = "=", val = c;
    if (typeof c === "string") {
      var m = /^(<>|>=|<=|=|<|>)?([\s\S]*)$/.exec(c);
      op = m[1] || "=";
      val = m[2];
      var n = Number(val);
      if (val !== "" && isFinite(n)) val = n;
      else if (/^(TRUE|FALSE)$/i.test(val)) val = val.toUpperCase() === "TRUE";
    }
    var wild = typeof val === "string" && /[*?]/.test(val) && (op === "=" || op === "<>");
    var re = wild ? new RegExp("^" + val.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~\*/g, "\u0001").replace(/~\?/g, "\u0002")
      .replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]").replace(/\u0001/g, "\\*").replace(/\u0002/g, "\\?") + "$", "i") : null;
    return function (v) {
      if (isErr(v)) return false;
      if (op === "=" && val === "") return v === null || v === "";
      if (op === "<>" && val === "") return !(v === null || v === "");
      if (re) {
        var hit = typeof v === "string" && re.test(v);
        return op === "=" ? hit : !hit;
      }
      if (v === null) return op === "<>";
      if (typeof val === "number" && typeof v !== "number") return op === "<>";
      if (typeof val === "string" && typeof v !== "string") return op === "<>";
      if (typeof val === "boolean" && typeof v !== "boolean") return op === "<>";
      var c2 = cmp(v, val);
      switch (op) {
        case "=": return c2 === 0;
        case "<>": return c2 !== 0;
        case "<": return c2 < 0;
        case ">": return c2 > 0;
        case "<=": return c2 <= 0;
        case ">=": return c2 >= 0;
      }
    };
  }
  function asMatrix(v) {
    if (v === undefined) return undefined;
    if (isM(v)) return v;
    return new Matrix(1, 1, function () { return v; });
  }
  // The cells of `target` whose criteria ranges all match (…IFS functions).
  var lastPositions = null; // positions of the last ifsMatches hits (see callFunc)
  function ifsMatches(target, pairs) {
    lastPositions = null;
    if (target === undefined) return undefined;
    var t = asMatrix(target);
    var tests = [];
    for (var k = 0; k < pairs.length; k += 2) {
      var r = asMatrix(pairs[k]), f = criterion(pairs[k + 1]);
      if (r === undefined || f === undefined) return undefined;
      if (r.rows !== t.rows || r.cols !== t.cols) return Err("#VALUE!");
      tests.push({ r: r, f: f });
    }
    if (t.rows * t.cols > MAX_CELLS) return undefined;
    var hits = [], pos = [];
    for (var i = 0; i < t.rows; i++) for (var j = 0; j < t.cols; j++) {
      var ok = true;
      for (var q = 0; q < tests.length && ok; q++) ok = tests[q].f(tests[q].r.get(i, j));
      if (ok) { hits.push(t.get(i, j)); pos.push([i, j]); }
    }
    lastPositions = pos;
    return hits;
  }

  // Excel serial dates (1900 system, with Excel's phantom 29.02.1900).
  function serialToDate(s) {
    s = Math.floor(s);
    if (s >= 60) s -= 1;
    return new Date(Date.UTC(1899, 11, 31) + s * 86400000);
  }
  function dateToSerial(y, m, d) {
    var t = Date.UTC(y, m, d) - Date.UTC(1899, 11, 31);
    var s = Math.round(t / 86400000);
    return s >= 60 ? s + 1 : s;
  }

  function roundTo(x, d, mode) {
    var f = Math.pow(10, d);
    var y = Math.abs(x) * f;
    y = Math.round(y * 1e9) / 1e9; // tame binary noise before rounding
    var r = mode === "up" ? Math.ceil(y) : mode === "down" ? Math.floor(y) : Math.round(y);
    return (x < 0 ? -r : r) / f;
  }

  // ---- Functions ------------------------------------------------------------
  //
  // Each takes the evaluated arguments (array) and returns a value. Lazy
  // functions (IF, IFERROR, CHOOSE…) are handled in evalNode instead.

  function num1(fn) {
    return function (a) {
      return lift([a[0]], function (x) {
        var n = toNum(x);
        if (n === undefined || isErr(n)) return n;
        return fn(n);
      });
    };
  }
  function num2(fn, def) {
    return function (a) {
      var b = a.length > 1 ? a[1] : def;
      return lift([a[0], b], function (x, y) {
        var n = toNum(x), m = toNum(y === null && def !== undefined ? def : y);
        if (n === undefined || m === undefined) return undefined;
        if (isErr(n)) return n;
        if (isErr(m)) return m;
        return fn(n, m);
      });
    };
  }
  function agg(fn, opts) {
    return function (a) {
      var c = collectNums(a, opts);
      if (c === undefined) return undefined;
      if (c.err) return c.err;
      return fn(c.nums);
    };
  }
  var sum = function (n) { return n.reduce(function (s, x) { return s + x; }, 0); };

  var FUNCS = {
    SUM: agg(sum),
    AVERAGE: agg(function (n) { return n.length ? sum(n) / n.length : Err("#DIV/0!"); }),
    MIN: agg(function (n) { return n.length ? Math.min.apply(null, n) : 0; }),
    MAX: agg(function (n) { return n.length ? Math.max.apply(null, n) : 0; }),
    PRODUCT: agg(function (n) { return n.reduce(function (p, x) { return p * x; }, 1); }),
    COUNT: agg(function (n) { return n.length; }),
    COUNTA: agg(function (n) { return n.length; }, { countAll: true }),
    MEDIAN: agg(function (n) {
      if (!n.length) return Err("#NUM!");
      var s = n.slice().sort(function (x, y) { return x - y; }), h = s.length >> 1;
      return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2;
    }),
    ABS: num1(Math.abs),
    INT: num1(Math.floor),
    TRUNC: num2(function (x, d) { return roundTo(x, d, "down"); }, 0),
    SIGN: num1(function (x) { return x > 0 ? 1 : x < 0 ? -1 : 0; }),
    SQRT: num1(function (x) { return x < 0 ? Err("#NUM!") : Math.sqrt(x); }),
    EXP: num1(Math.exp),
    LN: num1(function (x) { return x <= 0 ? Err("#NUM!") : Math.log(x); }),
    LOG10: num1(function (x) { return x <= 0 ? Err("#NUM!") : Math.log(x) / Math.LN10; }),
    LOG: num2(function (x, b) { return x <= 0 || b <= 0 || b === 1 ? Err("#NUM!") : Math.log(x) / Math.log(b); }, 10),
    POWER: num2(function (x, y) { var p = Math.pow(x, y); return isFinite(p) ? p : Err("#NUM!"); }),
    MOD: num2(function (x, y) { return y === 0 ? Err("#DIV/0!") : x - y * Math.floor(x / y); }),
    ROUND: num2(function (x, d) { return roundTo(x, d); }, 0),
    ROUNDUP: num2(function (x, d) { return roundTo(x, d, "up"); }, 0),
    ROUNDDOWN: num2(function (x, d) { return roundTo(x, d, "down"); }, 0),
    AND: function (a) { return logical(a, true); },
    OR: function (a) { return logical(a, false); },
    NOT: function (a) { return lift([a[0]], function (x) { var b = toBool(x); return b === undefined || isErr(b) ? b : !b; }); },
    ISBLANK: function (a) { return lift([a[0]], function (x) { return x === null; }); },
    ISNUMBER: function (a) { return lift([a[0]], function (x) { return typeof x === "number"; }); },
    ISTEXT: function (a) { return lift([a[0]], function (x) { return typeof x === "string"; }); },
    ISERROR: function (a) { return lift([a[0]], function (x) { return isErr(x); }); },
    ISNA: function (a) { return lift([a[0]], function (x) { return isErr(x) && x.error === "#N/A"; }); },
    SUMPRODUCT: function (a) {
      if (a.some(function (x) { return x === undefined; })) return undefined;
      var ms = a.map(asMatrix);
      var r = ms[0].rows, c = ms[0].cols;
      if (ms.some(function (m) { return m.rows !== r || m.cols !== c; })) return Err("#VALUE!");
      if (r * c > MAX_CELLS) return undefined;
      var s = 0;
      for (var i = 0; i < r; i++) for (var j = 0; j < c; j++) {
        var p = 1;
        for (var k = 0; k < ms.length; k++) {
          var v = ms[k].get(i, j);
          if (isErr(v)) return v;
          p *= typeof v === "number" ? v : 0; // text/blank/logicals count as 0
        }
        s += p;
      }
      return s;
    },
    SUMIF: function (a) {
      var hits = ifsMatches(a.length > 2 ? a[2] : a[0], [a[0], a[1]]);
      return hits === undefined || isErr(hits) ? hits : sumNums(hits);
    },
    SUMIFS: function (a) {
      var hits = ifsMatches(a[0], a.slice(1));
      return hits === undefined || isErr(hits) ? hits : sumNums(hits);
    },
    COUNTIF: function (a) {
      var hits = ifsMatches(a[0], [a[0], a[1]]);
      return hits === undefined || isErr(hits) ? hits : hits.length;
    },
    COUNTIFS: function (a) {
      var hits = ifsMatches(a[0], a);
      return hits === undefined || isErr(hits) ? hits : hits.length;
    },
    AVERAGEIF: function (a) {
      var hits = ifsMatches(a.length > 2 ? a[2] : a[0], [a[0], a[1]]);
      return hits === undefined || isErr(hits) ? hits : avgNums(hits);
    },
    AVERAGEIFS: function (a) {
      var hits = ifsMatches(a[0], a.slice(1));
      return hits === undefined || isErr(hits) ? hits : avgNums(hits);
    },
    MAXIFS: function (a) {
      var hits = ifsMatches(a[0], a.slice(1));
      if (hits === undefined || isErr(hits)) return hits;
      var n = hits.filter(function (x) { return typeof x === "number"; });
      return n.length ? Math.max.apply(null, n) : 0;
    },
    MINIFS: function (a) {
      var hits = ifsMatches(a[0], a.slice(1));
      if (hits === undefined || isErr(hits)) return hits;
      var n = hits.filter(function (x) { return typeof x === "number"; });
      return n.length ? Math.min.apply(null, n) : 0;
    },
    INDEX: function (a) {
      var m = asMatrix(a[0]);
      if (m === undefined) return undefined;
      var r = a.length > 1 ? toNum(a[1]) : 0, c = a.length > 2 ? toNum(a[2]) : 0;
      if (r === undefined || c === undefined) return undefined;
      if (isErr(r)) return r;
      if (isErr(c)) return c;
      if (m.rows === 1 && a.length === 2) { c = r; r = 1; } // INDEX(row, n)
      if (r < 0 || c < 0 || r > m.rows || c > m.cols) return Err("#REF!");
      if (r === 0 || c === 0) return undefined; // a whole row/column: not shown
      return m.get(Math.floor(r) - 1, Math.floor(c) - 1);
    },
    MATCH: function (a) {
      var look = scalarOf(a[0]), m = asMatrix(a[1]);
      var type = a.length > 2 ? toNum(a[2]) : 1;
      if (look === undefined || m === undefined || type === undefined) return undefined;
      if (isErr(look)) return look;
      var list = [];
      eachCell(m, function (v) { list.push(v); });
      if (m.rows > 1 && m.cols > 1) return Err("#N/A");
      if (type === 0) {
        var f = criterion(typeof look === "string" ? look : look);
        for (var i = 0; i < list.length; i++) {
          if (typeof look === "string" ? f(list[i]) : (list[i] !== null && !isErr(list[i]) && cmp(list[i], look) === 0)) return i + 1;
        }
        return Err("#N/A");
      }
      var best = -1;
      for (var k = 0; k < list.length; k++) {
        var v = list[k];
        if (v === null || isErr(v) || typeRank(v) !== typeRank(look)) continue;
        var c = cmp(v, look);
        if (type > 0 ? c <= 0 : c >= 0) best = k; else break;
      }
      return best === -1 ? Err("#N/A") : best + 1;
    },
    VLOOKUP: function (a) { return lookup(a, true); },
    HLOOKUP: function (a) { return lookup(a, false); },
    ROWS: function (a) { var m = asMatrix(a[0]); return m === undefined ? undefined : m.rows; },
    COLUMNS: function (a) { var m = asMatrix(a[0]); return m === undefined ? undefined : m.cols; },
    DATE: function (a) {
      return lift([a[0], a[1], a[2]], function (y, m, d) {
        y = toNum(y); m = toNum(m); d = toNum(d);
        if ([y, m, d].some(function (x) { return x === undefined; })) return undefined;
        var e = [y, m, d].filter(isErr)[0];
        if (e) return e;
        if (y < 1900) y += 1900;
        return dateToSerial(Math.floor(y), Math.floor(m) - 1, Math.floor(d));
      });
    },
    YEAR: num1(function (s) { return serialToDate(s).getUTCFullYear(); }),
    MONTH: num1(function (s) { return serialToDate(s).getUTCMonth() + 1; }),
    DAY: num1(function (s) { return serialToDate(s).getUTCDate(); }),
    EOMONTH: num2(function (s, n) {
      var d = serialToDate(s);
      return dateToSerial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(n) + 1, 0);
    }),
    EDATE: num2(function (s, n) {
      var d = serialToDate(s), y = d.getUTCFullYear(), m = d.getUTCMonth() + Math.trunc(n);
      var last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
      return dateToSerial(y, m, Math.min(d.getUTCDate(), last));
    }),
    CONCATENATE: function (a) { return a.reduce(function (s, x) { return s === undefined || isErr(s) ? s : concat(s, x); }, ""); },
    CONCAT: function (a) {
      var out = "";
      for (var k = 0; k < a.length; k++) {
        if (a[k] === undefined) return undefined;
        if (isM(a[k])) { var e = null; eachCell(a[k], function (v) { if (isErr(v)) e = e || v; else out += toStr(v); }); if (e) return e; }
        else { var s = toStr(a[k]); if (isErr(s)) return s; out += s; }
      }
      return out;
    },
    LEN: function (a) { return lift([a[0]], function (x) { var s = toStr(x); return s === undefined || isErr(s) ? s : s.length; }); },
    LEFT: function (a) { return lift([a[0], a.length > 1 ? a[1] : 1], function (x, n) { var s = toStr(x); n = toNum(n); return s === undefined || n === undefined ? undefined : isErr(s) ? s : isErr(n) ? n : s.slice(0, n); }); },
    RIGHT: function (a) { return lift([a[0], a.length > 1 ? a[1] : 1], function (x, n) { var s = toStr(x); n = toNum(n); return s === undefined || n === undefined ? undefined : isErr(s) ? s : isErr(n) ? n : n ? s.slice(-n) : ""; }); },
    MID: function (a) { return lift([a[0], a[1], a[2]], function (x, st, n) { var s = toStr(x); st = toNum(st); n = toNum(n); if ([s, st, n].some(function (v) { return v === undefined; })) return undefined; var e = [s, st, n].filter(isErr)[0]; return e || s.substr(st - 1, n); }); },
    VALUE: function (a) { return lift([a[0]], function (x) { return toNum(x); }); },
    N: function (a) { return lift([a[0]], function (x) { return typeof x === "number" ? x : isErr(x) ? x : 0; }); }
  };

  function sumNums(list) {
    var s = 0;
    for (var i = 0; i < list.length; i++) if (typeof list[i] === "number") s += list[i];
    return s;
  }
  function avgNums(list) {
    var n = list.filter(function (x) { return typeof x === "number"; });
    return n.length ? sum(n) / n.length : Err("#DIV/0!");
  }
  function logical(a, isAnd) {
    var seen = false, acc = isAnd;
    for (var k = 0; k < a.length; k++) {
      var x = a[k];
      if (x === undefined) return undefined;
      var vals = [];
      if (isM(x)) eachCell(x, function (v) { if (typeof v === "boolean" || typeof v === "number" || isErr(v)) vals.push(v); });
      else if (x !== null) vals.push(x);
      for (var q = 0; q < vals.length; q++) {
        var b = toBool(vals[q]);
        if (isErr(b)) return b;
        seen = true;
        acc = isAnd ? acc && b : acc || b;
      }
    }
    return seen ? acc : Err("#VALUE!");
  }
  function lookup(a, vertical) {
    var look = scalarOf(a[0]), t = asMatrix(a[1]), idx = toNum(a[2]);
    var approx = a.length > 3 ? toBool(a[3]) : true;
    if (look === undefined || t === undefined || idx === undefined || approx === undefined) return undefined;
    if (isErr(look)) return look;
    if (isErr(idx)) return idx;
    var n = vertical ? t.rows : t.cols, width = vertical ? t.cols : t.rows;
    if (idx < 1 || idx > width) return Err("#REF!");
    var key = function (k) { return vertical ? t.get(k, 0) : t.get(0, k); };
    var hit = -1;
    if (!approx) {
      var f = typeof look === "string" ? criterion(look) : null;
      for (var k = 0; k < n; k++) {
        var v = key(k);
        if (f ? f(v) : (v !== null && !isErr(v) && cmp(v, look) === 0)) { hit = k; break; }
      }
    } else {
      for (var q = 0; q < n; q++) {
        var w = key(q);
        if (w === null || isErr(w) || typeRank(w) !== typeRank(look)) continue;
        if (cmp(w, look) <= 0) hit = q; else break;
      }
    }
    if (hit === -1) return Err("#N/A");
    return vertical ? t.get(hit, Math.floor(idx) - 1) : t.get(Math.floor(idx) - 1, hit);
  }

  // ---- Tree walk --------------------------------------------------------------

  // evaluate(ast, refMap) → { value(node), chosen(node) }.
  //   value(node):  the node's computed value (memoised; undefined = unknown)
  //   chosen(node): for IF/IFS/IFERROR/CHOOSE, the index of the argument whose
  //                 value was returned (so the pane can show it in bold)
  function evaluate(ast, refMap) {
    var memo = new Map(), chosen = new Map(), matched = new Map();
    // Which argument is the range whose matching cells a conditional
    // aggregate uses (sum_range etc.); COUNTIF(S) count the criteria range.
    var TARGET_ARG = { SUMIF: function (n) { return n > 2 ? 2 : 0; }, AVERAGEIF: function (n) { return n > 2 ? 2 : 0; },
      COUNTIF: function () { return 0; }, COUNTIFS: function () { return 0; },
      SUMIFS: function () { return 0; }, AVERAGEIFS: function () { return 0; },
      MAXIFS: function () { return 0; }, MINIFS: function () { return 0; } };

    function ev(node) {
      if (!node) return undefined;
      if (memo.has(node)) return memo.get(node);
      var v;
      try { v = compute(node); } catch (e) { v = undefined; }
      memo.set(node, v);
      return v;
    }

    function compute(node) {
      switch (node.kind) {
        case "number": return Number(node.text);
        case "string": return String(node.text).replace(/^"|"$/g, "").replace(/""/g, '"');
        case "bool": return String(node.text).toUpperCase() === "TRUE";
        case "error": return Err(String(node.text).toUpperCase());
        case "missing": return null;
        case "group": return ev(node.expr);
        case "ref": {
          var r = refMap && refMap[node.text];
          if (!r || !r.values) return undefined;
          return fromRange(r);
        }
        case "array": {
          var rows = node.rows.map(function (row) { return row.map(ev); });
          if (rows.some(function (row) { return row.some(function (x) { return x === undefined; }); })) return undefined;
          return rows.length === 1 && rows[0].length === 1 ? rows[0][0] : fromArray(rows);
        }
        case "unary": {
          var x = ev(node.operand);
          if (node.postfix) return lift([x], function (a) { var n = toNum(a); return n === undefined || isErr(n) ? n : n / 100; });
          if (node.op === "-") return lift([x], function (a) { var n = toNum(a); return n === undefined || isErr(n) ? n : -n; });
          return x; // unary plus leaves the value as it is
        }
        case "binary": {
          var op = node.op;
          var a = ev(node.left), b = ev(node.right);
          if ("+-*/^".indexOf(op) !== -1) return lift([a, b], arith(op));
          if (op === "&") return lift([a, b], concat);
          if (op === "=" || op === "<>" || op === "<" || op === ">" || op === "<=" || op === ">=") return lift([a, b], compare(op));
          return undefined; // range operators (":", " ", ",") are not evaluated
        }
        case "func": return callFunc(node);
        default: return undefined; // defined names and anything unknown
      }
    }

    function callFunc(node) {
      var name = String(node.name).toUpperCase().replace(/^_XLFN\.|^_XLWS\./, "");
      var args = node.args;
      switch (name) {
        case "IF": {
          var c = toBool(ev(args[0]));
          if (c === undefined || isErr(c)) { evAll(args); return c; }
          evAll(args); // every argument still gets a value in the tree
          var pick = c ? 1 : 2;
          chosen.set(node, pick);
          if (pick >= args.length) return c ? true : false;
          var r = ev(args[pick]);
          return r === null ? 0 : r;
        }
        case "IFERROR":
        case "IFNA": {
          var v = ev(args[0]);
          evAll(args);
          if (v === undefined) return undefined;
          var s = scalarOf(v);
          var bad = isErr(s) && (name === "IFERROR" || s.error === "#N/A");
          chosen.set(node, bad ? 1 : 0);
          return bad ? nz(ev(args[1])) : v;
        }
        case "IFS": {
          evAll(args);
          for (var k = 0; k + 1 < args.length; k += 2) {
            var t = toBool(ev(args[k]));
            if (t === undefined || isErr(t)) return t;
            if (t) { chosen.set(node, k + 1); return nz(ev(args[k + 1])); }
          }
          return Err("#N/A");
        }
        case "CHOOSE": {
          evAll(args);
          var i = toNum(ev(args[0]));
          if (i === undefined || isErr(i)) return i;
          i = Math.floor(i);
          if (i < 1 || i >= args.length) return Err("#VALUE!");
          chosen.set(node, i);
          return nz(ev(args[i]));
        }
      }
      var fn = FUNCS[name];
      var vals = args.map(ev);
      if (!fn) return undefined;
      var out = fn(vals);
      if (TARGET_ARG[name] && lastPositions) {
        matched.set(node, { target: args[TARGET_ARG[name](args.length)], positions: lastPositions });
      }
      lastPositions = null;
      return out;
    }

    // The cells a node really uses, as [{ ref: refNode, positions: [[i,j]…] | null }]
    // (null = the whole reference). A conditional aggregate contributes only
    // the matching cells of its target range (plus nothing from its criteria
    // ranges); IF/IFS/IFERROR/CHOOSE only their conditions and the branch used.
    function contributions(node) {
      if (!node || typeof node !== "object") return [];
      if (node.kind === "ref") return [{ ref: node, positions: null }];
      if (node.kind === "func") {
        ev(node);
        var m = matched.get(node);
        if (m && m.target && m.target.kind === "ref") return [{ ref: m.target, positions: m.positions }];
        var pick = chosen.get(node);
        var name = String(node.name).toUpperCase().replace(/^_XLFN\./, "");
        if (pick != null) {
          var keep = [];
          if (name === "IF" || name === "CHOOSE") keep = [node.args[0], node.args[pick]];
          else if (name === "IFERROR" || name === "IFNA") keep = [node.args[pick]];
          else if (name === "IFS") { for (var k = 0; k < pick; k += 2) keep.push(node.args[k]); keep.push(node.args[pick]); }
          return keep.reduce(function (acc, a) { return acc.concat(contributions(a)); }, []);
        }
      }
      var kids = global.MacTraceParser ? global.MacTraceParser.childrenOf(node) : [];
      return kids.reduce(function (acc, a) { return acc.concat(contributions(a)); }, []);
    }
    function evAll(args) { args.forEach(ev); }
    function nz(v) { return v === null ? 0 : v; }

    ev(ast);
    return {
      value: function (node) { return memo.has(node) ? memo.get(node) : ev(node); },
      chosen: function (node) { return chosen.get(node); },
      contributions: contributions
    };
  }

  // Does a computed value match the value Excel holds for the cell?
  function sameAs(computed, excelValue, excelIsError) {
    var v = scalarOf(computed);
    if (v === undefined || isM(computed)) return null; // can't tell
    if (excelIsError) return isErr(v) && v.error === String(excelValue);
    if (isErr(v)) return false;
    if (v === null) v = 0;
    if (typeof excelValue === "number") {
      if (typeof v === "boolean") v = v ? 1 : 0;
      return typeof v === "number" && Math.abs(v - excelValue) <= 1e-7 * Math.max(1, Math.abs(excelValue));
    }
    if (typeof excelValue === "boolean") return v === excelValue;
    return String(v) === String(excelValue);
  }

  global.MacTraceEval = {
    evaluate: evaluate,
    sameAs: sameAs,
    isError: isErr,
    isMatrix: isM
  };
})(window);
