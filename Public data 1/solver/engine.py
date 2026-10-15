import ast
import math
import re
from decimal import Decimal, ROUND_HALF_UP, localcontext


def flatten(values):
    for value in values:
        if isinstance(value, (list, tuple)):
            yield from flatten(value)
        else:
            yield value


def numbers(values):
    result = list(flatten(values))
    if not result or any(isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v) for v in result):
        raise ValueError('Expected nonempty finite numeric values')
    return result


class Executor:
    def __init__(self, workbook, sheet):
        if sheet not in workbook.sheets:
            raise ValueError('Unknown sheet')
        self.book, self.sheet, self.sources = workbook, sheet, []

    def cell(self, address, sheet=None):
        sheet = sheet or self.sheet
        value = self.book.value(sheet, address)
        self.sources.append(f'{sheet}!{address}')
        return value

    def execute(self, expression):
        def cell_range(address, sheet=None):
            from .workbook import coordinates
            parts = address.split(':')
            if len(parts) != 2: raise ValueError('Range must be A1:B2')
            (r1, c1), (r2, c2) = [coordinates(p) for p in parts]
            if r2 < r1 or c2 < c1 or (r2-r1+1)*(c2-c1+1) > 100000:
                raise ValueError('Invalid or oversized range')
            def column(n):
                name = ''
                while n:
                    n, remainder = divmod(n-1, 26)
                    name = chr(65+remainder) + name
                return name
            return [self.cell(f'{column(c)}{r}', sheet) for r in range(r1,r2+1) for c in range(c1,c2+1)]
        def total(*args): return sum(numbers(args))
        def argmax_range(label_range, value_range, absolute=False):
            from .workbook import coordinates
            def addresses(spec):
                start, end = spec.split(':')
                (r1,c1),(r2,c2) = coordinates(start),coordinates(end)
                if c1 != c2 or r2 < r1 or r2-r1 > 100000:
                    raise ValueError('ARGMAX_RANGE requires vertical ranges')
                column = re.match(r'[A-Z]+', start.upper())[0]
                return [f'{column}{r}' for r in range(r1,r2+1)]
            left, right = addresses(label_range), addresses(value_range)
            if len(left) != len(right): raise ValueError('Range length mismatch')
            labels, vals = [], []
            for label_cell, value_cell in zip(left,right):
                label = self.book.sheets[self.sheet].get(label_cell)
                value = self.book.sheets[self.sheet].get(value_cell)
                if label is None and value is None: continue
                labels.append(self.cell(label_cell)); vals.append(self.cell(value_cell))
            return argmax(labels, [abs(v) for v in numbers(vals)] if absolute else vals)
        def mean(*args):
            vals = numbers(args)
            return sum(vals) / len(vals)
        def argmax(labels, vals):
            vals = numbers(vals)
            if len(labels) != len(vals): raise ValueError('Length mismatch')
            return labels[max(range(len(vals)), key=lambda i: vals[i])]
        def rank(labels, vals, descending=True):
            vals = numbers(vals)
            if len(labels) != len(vals): raise ValueError('Length mismatch')
            return [labels[i] for i in sorted(range(len(vals)), key=lambda i: vals[i], reverse=descending)]
        def age_rank(labels, births, admissions, descending=False):
            if not len(labels) == len(births) == len(admissions): raise ValueError('Length mismatch')
            return rank(labels, [a-b for a,b in zip(numbers(admissions), numbers(births))], descending)
        funcs = {
            'V': self.cell, 'R': cell_range, 'SUM': total, 'MEAN': mean, 'ABS': abs,
            'ABS_VALUES': lambda values: [abs(v) for v in numbers(values)],
            'MAX': lambda *v: max(numbers(v)), 'MIN': lambda *v: min(numbers(v)),
            'ARGMAX': argmax, 'RANK': rank, 'AGE_RANK': age_rank,
            'ARGMAX_RANGE': argmax_range,
            'TAKE': lambda values, n: values[:n], 'ITEM': lambda values, i: values[i],
            'JOIN': lambda values, separator=', ': separator.join(str(v) for v in values),
        }
        tree = ast.parse(expression, mode='eval')
        if sum(1 for _ in ast.walk(tree)) > 6000:
            raise ValueError('Expression too large')
        def visit(node):
            if isinstance(node, ast.Expression): return visit(node.body)
            if isinstance(node, ast.Constant) and isinstance(node.value, (str, int, float, bool)): return node.value
            if isinstance(node, (ast.List, ast.Tuple)): return [visit(v) for v in node.elts]
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs:
                permitted = {'RANK': {'descending'}, 'AGE_RANK': {'descending'}, 'ARGMAX_RANGE': {'absolute'}}
                if any(k.arg not in permitted.get(node.func.id, set()) for k in node.keywords):
                    raise ValueError('Unsupported keyword argument')
                return funcs[node.func.id](*[visit(a) for a in node.args], **{k.arg: visit(k.value) for k in node.keywords})
            if isinstance(node, ast.Subscript):
                values, index = visit(node.value), visit(node.slice)
                if not isinstance(values, list) or isinstance(index, bool) or not isinstance(index, int):
                    raise ValueError('Only integer indexing of lists is supported')
                return values[index]
            if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
                value = numbers([visit(node.operand)])[0]
                return -value if isinstance(node.op, ast.USub) else value
            if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
                left, right = numbers([visit(node.left), visit(node.right)])
                if isinstance(node.op, ast.Add): return left + right
                if isinstance(node.op, ast.Sub): return left - right
                if isinstance(node.op, ast.Mult): return left * right
                return left / right
            if isinstance(node, ast.Compare) and len(node.ops) == 1:
                a, b = visit(node.left), visit(node.comparators[0])
                op = node.ops[0]
                if isinstance(op, ast.Gt): return a > b
                if isinstance(op, ast.Lt): return a < b
                if isinstance(op, ast.GtE): return a >= b
                if isinstance(op, ast.LtE): return a <= b
                if isinstance(op, ast.Eq): return a == b
            raise ValueError('Unsupported expression syntax')
        result = visit(tree)
        if not self.sources:
            raise ValueError('Answer must reference workbook cells')
        return result


def format_answer(value, kind):
    if kind == 'yes_no':
        if not isinstance(value, bool): raise ValueError('Expected boolean')
        return 'Yes' if value else 'No'
    if kind in ('list_integer', 'list_decimal2'):
        if isinstance(value, str): value = [v.strip() for v in value.split(',')]
        if not isinstance(value, (list, tuple)) or not value: raise ValueError('Expected a nonempty list')
    if kind == 'list_integer':
        return ', '.join(format_answer(v, 'integer') for v in value)
    if kind == 'list_decimal2':
        return ', '.join(format_answer(v, 'decimal2') for v in value)
    if kind in ('integer', 'decimal2', 'number'):
        if isinstance(value, (list, tuple)):
            if len(value) != 1: raise ValueError('Scalar format received multiple values; use list_integer or list_decimal2')
            value = value[0]
        if isinstance(value, str) and re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)', value.strip()):
            value = float(value.strip())
        numbers([value])
        number = Decimal(str(value))
        if kind == 'integer':
            if abs(number - number.to_integral_value()) > Decimal('0.00000001'):
                raise ValueError('Nonintegral integer answer')
            return str(int(number.to_integral_value()))
        if kind == 'decimal2':
            with localcontext() as ctx:
                ctx.prec=max(28,len(number.as_tuple().digits)+abs(number.as_tuple().exponent)+5)
                rounded=number.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
            return '0.00' if rounded==0 else str(rounded)
        return format(number.normalize(), 'f')
    if kind == 'text':
        if isinstance(value, list): return ', '.join(' '.join(str(v).split()) for v in value)
        if not isinstance(value, str) or not value.strip(): raise ValueError('Expected text')
        return ' '.join(value.split())
    raise ValueError('Unknown answer format')
