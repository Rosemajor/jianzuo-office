function values(args) {
  return args.flat(Infinity);
}

function aggregateValues(args) {
  return args.map((arg) => Array.isArray(arg)
    ? values(arg).filter((value) => !value?.formulaError)
    : assertValue(arg)
  ).flat(Infinity);
}

function numbers(args) {
  return aggregateValues(args)
    .filter((value) => value !== '' && value !== null && value !== undefined && Number.isFinite(Number(value)))
    .map(Number);
}

function grid(value) {
  if (!Array.isArray(value)) return [[value]];
  return value.map((row) => Array.isArray(row) ? row : [row]);
}

function assertValue(value) {
  if (value?.formulaError) throw new Error(value.message);
  return value;
}

function numeric(value) {
  const resolved = assertValue(value);
  if (resolved === '' || resolved === null || resolved === undefined) return 0;
  const number = Number(resolved);
  if (!Number.isFinite(number)) throw new Error('文本不能参与数值运算');
  return number;
}

function scalarText(value) {
  const resolved = assertValue(value);
  return resolved === '' || resolved === null || resolved === undefined ? '' : String(resolved);
}

function compareValues(left, right, operator) {
  const a = assertValue(left);
  const b = assertValue(right);
  let result;
  if (typeof a === 'number' && typeof b === 'number') result = Math.sign(a - b);
  else if (typeof a === 'string' && typeof b === 'string') result = a.toLowerCase().localeCompare(b.toLowerCase());
  else result = typeof a === typeof b ? 0 : (typeof a === 'number' ? -1 : 1);
  if (operator === '=') return result === 0 ? 1 : 0;
  if (operator === '<>') return result === 0 ? 0 : 1;
  if (operator === '<') return result < 0 ? 1 : 0;
  if (operator === '>') return result > 0 ? 1 : 0;
  if (operator === '<=') return result <= 0 ? 1 : 0;
  return result >= 0 ? 1 : 0;
}

function lookupRow(lookup, range, approximate = false) {
  const rows = grid(range);
  const normalized = String(lookup).toLowerCase();
  let matched = -1;
  for (let index = 0; index < rows.length; index += 1) {
    const candidate = rows[index][0];
    if (approximate) {
      if (Number(candidate) <= Number(lookup)) matched = index;
      else break;
    } else if (String(candidate).toLowerCase() === normalized) {
      matched = index;
      break;
    }
  }
  if (matched < 0) throw new Error('找不到匹配值');
  return rows[matched];
}

function matchesCriteria(value, criteria) {
  if (typeof criteria === 'string' && /^(>=|<=|<>|>|<|=)/.test(criteria)) {
    const match = criteria.match(/^(>=|<=|<>|>|<|=)\s*(.*)$/);
    const target = Number(match[2]);
    if (match[1] === '>=') return Number(value) >= target;
    if (match[1] === '<=') return Number(value) <= target;
    if (match[1] === '<>') return Number(value) !== target;
    if (match[1] === '>') return Number(value) > target;
    if (match[1] === '<') return Number(value) < target;
    return Number(value) === target;
  }
  return String(value ?? '').toLowerCase() === String(criteria ?? '').toLowerCase();
}

const functions = {
  SUM: (args) => numbers(args).reduce((sum, value) => sum + value, 0),
  AVERAGE: (args) => {
    const items = numbers(args);
    if (!items.length) throw new Error('平均值范围为空');
    return items.reduce((sum, value) => sum + value, 0) / items.length;
  },
  MIN: (args) => {
    const items = numbers(args);
    return items.length ? Math.min(...items) : 0;
  },
  MAX: (args) => {
    const items = numbers(args);
    return items.length ? Math.max(...items) : 0;
  },
  COUNT: (args) => values(args).filter((value) => typeof value === 'number' && Number.isFinite(value)).length,
  COUNTA: (args) => values(args).filter((value) => value !== '' && value !== null && value !== undefined).length,
  ROUND: (args) => {
    const factor = 10 ** numeric(args[1]);
    return Math.round(numeric(args[0]) * factor) / factor;
  },
  ROUNDUP: (args) => Math.ceil(numeric(args[0]) * 10 ** numeric(args[1])) / 10 ** numeric(args[1]),
  ROUNDDOWN: (args) => Math.floor(numeric(args[0]) * 10 ** numeric(args[1])) / 10 ** numeric(args[1]),
  ABS: (args) => Math.abs(numeric(args[0])),
  IF: (args) => numeric(assertValue(args[0])) !== 0 ? assertValue(args[1]) : assertValue(args[2] ?? 0),
  IFERROR: (args) => args[0]?.formulaError ? assertValue(args[1]) : assertValue(args[0]),
  AND: (args) => values(args).every((value) => numeric(value) !== 0) ? 1 : 0,
  OR: (args) => values(args).some((value) => numeric(value) !== 0) ? 1 : 0,
  NOT: (args) => numeric(args[0]) === 0 ? 1 : 0,
  CONCAT: (args) => values(args).map(scalarText).join(''),
  CONCATENATE: (args) => values(args).map(scalarText).join(''),
  TEXTJOIN: (args) => values(args.slice(1)).map(scalarText).join(String(args[0] ?? '')),
  LEN: (args) => String(assertValue(args[0]) ?? '').length,
  LEFT: (args) => String(assertValue(args[0]) ?? '').slice(0, Number(args[1] || 1)),
  RIGHT: (args) => String(assertValue(args[0]) ?? '').slice(-Number(args[1] || 1)),
  MID: (args) => String(assertValue(args[0]) ?? '').substr(Number(assertValue(args[1]) || 1) - 1, Number(args[2] || 0)),
  TRIM: (args) => String(assertValue(args[0]) ?? '').trim().replace(/\s+/g, ' '),
  UPPER: (args) => String(assertValue(args[0]) ?? '').toUpperCase(),
  LOWER: (args) => String(assertValue(args[0]) ?? '').toLowerCase(),
  VLOOKUP: (args) => {
    const row = lookupRow(assertValue(args[0]), args[1], Boolean(args[3]));
    const column = Number(args[2]) - 1;
    if (column < 0 || column >= row.length) throw new Error('VLOOKUP 列序超出范围');
    return assertValue(row[column]);
  },
  HLOOKUP: (args) => {
    const table = grid(args[1]);
    const lookup = assertValue(args[0]);
    let sourceColumn = -1;
    for (let column = 0; column < table[0].length; column += 1) {
      const candidate = table[0][column];
      if (Boolean(args[3]) ? Number(candidate) <= Number(lookup) : String(candidate).toLowerCase() === String(lookup).toLowerCase()) sourceColumn = column;
      if (!args[3] && sourceColumn >= 0) break;
      if (args[3] && Number(candidate) > Number(lookup)) break;
    }
    const row = Number(args[2]) - 1;
    if (sourceColumn < 0 || row < 0 || row >= table.length) throw new Error('HLOOKUP 位置超出范围');
    return assertValue(table[row][sourceColumn]);
  },
  INDEX: (args) => {
    const table = grid(args[0]);
    const row = Number(args[1] ?? 1) - 1;
    const column = Number(args[2] ?? 1) - 1;
    if (row < 0 || row >= table.length || column < 0 || column >= table[0].length) throw new Error('INDEX 位置超出范围');
    return assertValue(table[row][column]);
  },
  MATCH: (args) => {
    const items = values([args[1]]);
    const index = items.findIndex((value) => String(value).toLowerCase() === String(assertValue(args[0])).toLowerCase());
    if (index < 0) throw new Error('MATCH 找不到匹配值');
    return index + 1;
  },
  XLOOKUP: (args) => {
    const items = values([args[1]]);
    const returns = values([args[2]]);
    const index = items.findIndex((value) => String(value).toLowerCase() === String(assertValue(args[0])).toLowerCase());
    return index < 0 ? assertValue(args[3] ?? '#N/A') : assertValue(returns[index] ?? '#N/A');
  },
  COUNTIF: (args) => values([args[0]]).filter((value) => matchesCriteria(value, assertValue(args[1]))).length,
  SUMIF: (args) => {
    const criteria = assertValue(args[1]);
    const range = values([args[0]]);
    const sums = args[2] === undefined ? range : values([args[2]]);
    return range.reduce((sum, value, index) => sum + (matchesCriteria(value, criteria) ? Number(sums[index]) || 0 : 0), 0);
  },
  AVERAGEIF: (args) => {
    const criteria = assertValue(args[1]);
    const range = values([args[0]]);
    const matches = range.map((value, index) => ({ value, index })).filter((item) => matchesCriteria(item.value, criteria));
    const source = args[2] === undefined ? range : values([args[2]]);
    const items = matches.map((item) => Number(source[item.index])).filter(Number.isFinite);
    return items.length ? items.reduce((sum, value) => sum + value, 0) / items.length : 0;
  },
  ISERROR: (args) => args[0]?.formulaError ? 1 : 0,
  ISNUMBER: (args) => typeof assertValue(args[0]) === 'number' && Number.isFinite(args[0]) ? 1 : 0,
  ISTEXT: (args) => typeof assertValue(args[0]) === 'string' ? 1 : 0,
  ISBLANK: (args) => assertValue(args[0]) === '' ? 1 : 0,
  DATE: (args) => {
    const date = new Date(Number(args[0]), Number(args[1]) - 1, Number(args[2]));
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
  },
  TODAY: () => {
    const date = new Date();
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
  },
  TEXT: (args) => {
    const value = assertValue(args[0]);
    const format = String(args[1] || 'General');
    if (format.includes('%')) return `${(Number(value) * 100).toFixed((format.split('.')[1] || '').replace('%', '').length)}%`;
    if (/^0\.0+$/.test(format)) return Number(value).toFixed(format.length - 2);
    if (/^yyyy/i.test(format)) {
      const date = value instanceof Date ? value : new Date(value);
      if (Number.isNaN(date.getTime())) return String(value);
      return format.toLowerCase().replace(/yyyy/g, date.getFullYear()).replace(/mm/g, String(date.getMonth() + 1).padStart(2, '0')).replace(/dd/g, String(date.getDate()).padStart(2, '0'));
    }
    return String(value);
  }
};

function columnToIndex(column) {
  let index = 0;
  for (const character of column.toUpperCase()) index = index * 26 + character.charCodeAt(0) - 64;
  return index - 1;
}

function indexToColumn(index) {
  let value = index + 1;
  let column = '';
  while (value > 0) {
    value -= 1;
    column = String.fromCharCode(65 + (value % 26)) + column;
    value = Math.floor(value / 26);
  }
  return column;
}

export function cellName(row, column) {
  return `${indexToColumn(column)}${row + 1}`;
}

export function rewriteFormulaReferences(formula, rewrite) {
  const pattern = /(?:(?:'(?<quotedSheet>(?:[^']|'')+)'|(?<sheet>[A-Za-z_][A-Za-z0-9_.]*))!)?(?<columnAbsoluteA>\$?)(?<columnA>[A-Z]{1,3})(?<rowAbsoluteA>\$?)(?<rowA>\d+)(?::(?<columnAbsoluteB>\$?)(?<columnB>[A-Z]{1,3})(?<rowAbsoluteB>\$?)(?<rowB>\d+))?/gi;
  return String(formula).split(/("(?:[^"]|"")*")/g).map((part, index) => {
    if (index % 2) return part;
    return part.replace(pattern, (match, ...args) => {
      const groups = args.at(-1);
      const sheetName = groups.quotedSheet?.replace(/''/g, "'") || groups.sheet || '';
      const reference = {
        sheetName,
        sheetPrefix: sheetName ? match.slice(0, match.indexOf('!') + 1) : '',
        column: columnToIndex(groups.columnA),
        row: Number(groups.rowA) - 1,
        columnAbsolute: groups.columnAbsoluteA === '$',
        rowAbsolute: groups.rowAbsoluteA === '$',
        end: groups.columnB ? {
          column: columnToIndex(groups.columnB),
          row: Number(groups.rowB) - 1,
          columnAbsolute: groups.columnAbsoluteB === '$',
          rowAbsolute: groups.rowAbsoluteB === '$'
        } : null
      };
      const replacement = rewrite(reference);
      if (typeof replacement === 'string') return replacement;
      if (!replacement) return match;
      const format = (point) => `${point.columnAbsolute ? '$' : ''}${indexToColumn(point.column)}${point.rowAbsolute ? '$' : ''}${point.row + 1}`;
      return `${replacement.sheetPrefix ?? reference.sheetPrefix}${format(replacement)}${replacement.end ? `:${format(replacement.end)}` : ''}`;
    });
  }).join('');
}

function normalizeReference(reference) {
  const separator = reference.lastIndexOf('!');
  const sheet = separator >= 0 ? reference.slice(0, separator + 1) : '';
  const cells = separator >= 0 ? reference.slice(separator + 1) : reference;
  return sheet + cells.replace(/\$/g, '');
}

function rangeValues(range, getCell) {
  const match = range.match(/^(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i);
  if (!match) return [[getCell(range)]];
  const prefix = match[1] || match[2] ? `${match[1] || match[2]}!` : '';
  const startColumn = columnToIndex(match[3]);
  const startRow = Number(match[4]) - 1;
  const endColumn = columnToIndex(match[5]);
  const endRow = Number(match[6]) - 1;
  const values = [];
  for (let row = startRow; row <= endRow; row += 1) {
    const line = [];
    for (let column = startColumn; column <= endColumn; column += 1) line.push(getCell(`${prefix}${cellName(row, column)}`));
    values.push(line);
  }
  return values;
}

function tokenize(expression) {
  const tokens = [];
  let index = 0;
  while (index < expression.length) {
    const rest = expression.slice(index);
    if (/^\s/.test(rest)) {
      index += 1;
      continue;
    }
    const number = rest.match(/^(?:\d+\.?\d*|\.\d+)/);
    if (number) {
      tokens.push({ type: 'number', value: Number(number[0]) });
      index += number[0].length;
      continue;
    }
    if (rest[0] === '"') {
      const quote = rest[0];
      let value = '';
      index += 1;
      let closed = false;
      while (index < expression.length) {
        const character = expression[index];
        if (character === quote) {
          if (expression[index + 1] === quote) {
            value += quote;
            index += 2;
            continue;
          }
          index += 1;
          closed = true;
          break;
        }
        value += character;
        index += 1;
      }
      if (!closed) throw new Error('文本引号未闭合');
      tokens.push({ type: 'string', value });
      continue;
    }
    const boolean = rest.match(/^(TRUE|FALSE)\b/i);
    if (boolean) {
      tokens.push({ type: 'number', value: boolean[1].toUpperCase() === 'TRUE' ? 1 : 0 });
      index += boolean[0].length;
      continue;
    }
    const reference = rest.match(/^(?:(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?/);
    if (reference) {
      tokens.push({ type: 'reference', value: reference[0].toUpperCase() });
      index += reference[0].length;
      continue;
    }
    const functionName = rest.match(/^[A-Za-z]+(?=\()/);
    if (functionName) {
      tokens.push({ type: 'function', value: functionName[0].toUpperCase() });
      index += functionName[0].length;
      continue;
    }
    const comparator = rest.match(/^(?:<=|>=|<>|[=<>])/);
    if (comparator) {
      tokens.push({ type: comparator[0], value: comparator[0] });
      index += comparator[0].length;
      continue;
    }
    if ('+-*/^(),:%&'.includes(rest[0])) {
      tokens.push({ type: rest[0], value: rest[0] });
      index += 1;
      continue;
    }
    throw new Error('无法识别公式内容');
  }
  return tokens;
}

export function evaluateFormula(formula, getCell, stack = new Set()) {
  const expression = formula.slice(1).trim();
  const tokens = tokenize(expression);
  let position = 0;

  function primary() {
    const token = tokens[position++];
    if (!token) throw new Error('公式不完整');
    if (token.type === 'number' || token.type === 'string') return token.value;
    if (token.type === 'reference') {
      const reference = normalizeReference(token.value);
      if (stack.has(reference)) throw new Error('循环引用');
      const raw = getCell(reference);
      if (typeof raw === 'string' && raw.startsWith('=')) {
        const nextStack = new Set(stack);
        nextStack.add(reference);
        return evaluateFormula(raw, getCell, nextStack);
      }
      if (reference.includes(':')) return rangeValues(reference, getCell);
      return raw === '' || raw === undefined || raw === null ? 0 : raw;
    }
    if (token.type === 'function') {
      if (tokens[position++]?.type !== '(') throw new Error('函数缺少括号');
      const args = [];
      if (tokens[position]?.type !== ')') {
        while (true) {
          try {
            args.push(comparison());
          } catch (error) {
            args.push({ formulaError: true, message: error.message });
            while (tokens[position] && ![',', ')'].includes(tokens[position].type)) position += 1;
          }
          if (tokens[position]?.type === ',') {
            position += 1;
            continue;
          }
          break;
        }
      }
      if (tokens[position++]?.type !== ')') throw new Error('函数括号未闭合');
      if (!functions[token.value]) throw new Error(`不支持函数 ${token.value}`);
      const value = functions[token.value](args);
      if (value?.formulaError) throw new Error(value.message);
      return value;
    }
    if (token.type === '(') {
      const value = comparison();
      if (tokens[position++]?.type !== ')') throw new Error('括号未闭合');
      return value;
    }
    if (token.type === '-') return -numeric(primary());
    if (token.type === '+') return numeric(primary());
    if (token.type === '!') return numeric(primary()) === 0 ? 1 : 0;
    throw new Error('公式格式错误');
  }

  function power() {
    let value = primary();
    while (tokens[position]?.type === '^') {
      position += 1;
      value = numeric(value) ** numeric(power());
    }
    return value;
  }

  function term() {
    let value = power();
    while (['*', '/'].includes(tokens[position]?.type)) {
      const operator = tokens[position++].type;
      const right = numeric(power());
      if (operator === '/' && right === 0) throw new Error('除数不能为 0');
      value = operator === '*' ? numeric(value) * right : numeric(value) / right;
    }
    return value;
  }

  function additive() {
    let value = term();
    while (['+', '-', '&'].includes(tokens[position]?.type)) {
      const operator = tokens[position++].type;
      const right = term();
      if (operator === '+') value = numeric(value) + numeric(right);
      else if (operator === '-') value = numeric(value) - numeric(right);
      else value = scalarText(value) + scalarText(right);
    }
    return value;
  }

  function comparison() {
    let value = additive();
    while (['=', '<>', '<', '>', '<=', '>='].includes(tokens[position]?.type)) {
      const operator = tokens[position++].type;
      value = compareValues(value, additive(), operator);
    }
    return value;
  }

  const result = comparison();
  if (position !== tokens.length) throw new Error('公式存在多余内容');
  if (typeof result === 'number' && !Number.isFinite(result)) throw new Error('计算结果超出范围');
  return result;
}
