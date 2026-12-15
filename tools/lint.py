#!/usr/bin/env python3
"""
Static checks for OfficeRescue.ps1 (PowerShell 5.1 classes) built on the tree-sitter parse.
It exists because the script could not be executed in the build sandbox.

Errors (exit code 1):
  ASCII      non-ASCII or control characters in the source
  RETURN     non-void method that can fall off its end / void method returning a value
  STATIC-THIS  $this used inside a static method
  STRING     "$var:" inside an expandable string (parse error in PowerShell)
  RESERVED   assignment to / parameter named like an automatic variable
  PS7        PowerShell 7 only operators (?. ?? && ||)
  TYPE       type literal that needs an assembly which is not loaded at parse time
  CALL       call to a method of one of our classes with the wrong number of arguments / unknown method
  MEMBER     access to a property or enum member that does not exist on one of our classes
  UNDEF      variable read that is never assigned in its scope (typo)
  DUP        duplicate method signature in a class
  ORDER      base class or enum used before it is defined

Review items (printed, not failing): unresolved calls whose name matches one of our methods.
"""
import re
import sys
from collections import defaultdict

import tree_sitter_powershell as tsp
from tree_sitter import Language, Parser

LANG = Language(tsp.language())
try:
    PARSER = Parser(LANG)
except TypeError:
    PARSER = Parser()
    PARSER.set_language(LANG)

ERRORS = []
REVIEW = []
STATS = defaultdict(int)


def err(kind, line, msg):
    ERRORS.append((kind, line, msg))


def review(kind, line, msg):
    REVIEW.append((kind, line, msg))


SRC = b''


def T(n):
    return SRC[n.start_byte:n.end_byte].decode('utf-8', 'replace')


def line_of(n):
    return n.start_point[0] + 1


def named_children(n):
    return [c for c in n.children if c.is_named]


def walk(n):
    yield n
    for c in n.children:
        yield from walk(c)


# model
class Method:
    def __init__(self, cls, node):
        self.cls = cls
        self.node = node
        self.static = False
        self.hidden = False
        self.ret = None  # type text such as 'void', 'string[]', None for ctor
        self.name = ''
        self.params = []  # (typeText, '$name')
        self.body = None
        for c in node.children:
            if c.type == 'class_attribute':
                a = T(c).strip().lower()
                if a == 'static':
                    self.static = True
                if a == 'hidden':
                    self.hidden = True
            elif c.type == 'type_literal':
                self.ret = T(c)[1:-1]
            elif c.type == 'simple_name':
                self.name = T(c)
            elif c.type == 'class_method_parameter_list':
                for p in c.children:
                    if p.type == 'class_method_parameter':
                        tl = [x for x in p.children if x.type == 'type_literal']
                        vv = [x for x in p.children if x.type == 'variable']
                        self.params.append((T(tl[0])[1:-1] if tl else 'object', T(vv[0]) if vv else '$?'))
            elif c.type == 'script_block':
                self.body = c
        self.is_ctor = self.ret is None


class Cls:
    def __init__(self, node):
        self.node = node
        self.name = ''
        self.base = None
        self.props = {}  # lower name -> (typeText, static)
        self.methods = []
        names = [c for c in node.children if c.type == 'simple_name']
        self.name = T(names[0])
        if len(names) > 1:
            self.base = T(names[1])
        for c in node.children:
            if c.type == 'class_property_definition':
                static = any(x.type == 'class_attribute' and T(x).strip().lower() == 'static' for x in c.children)
                tl = [x for x in c.children if x.type == 'type_literal']
                vv = [x for x in c.children if x.type == 'variable']
                if vv:
                    self.props[T(vv[0]).lstrip('$').lower()] = (T(tl[0])[1:-1] if tl else 'object', static)
            elif c.type == 'class_method_definition':
                self.methods.append(Method(self, c))


CLASSES = {}
ENUMS = {}
FRAMEWORK_METHODS = {'add', 'remove', 'contains', 'tostring', 'split', 'join', 'replace', 'trim', 'trimend', 'trimstart',
                     'startswith', 'endswith', 'substring', 'indexof', 'lastindexof', 'insert', 'clear', 'append', 'appendline',
                     'tolower', 'toupper', 'format', 'parse', 'tryparse', 'open', 'close', 'dispose', 'read', 'write', 'start',
                     'stop', 'kill', 'create', 'get', 'set', 'run', 'max', 'min', 'round', 'floor', 'ceiling', 'abs', 'match',
                     'matches', 'ismatch', 'getstring', 'getbytes', 'toarray', 'tolist', 'sort', 'reverse', 'copy', 'copyto',
                     'exists', 'delete', 'move', 'equals', 'compare', 'getenumerator', 'getvalue', 'setvalue', 'getsubkeynames',
                     'getvaluenames', 'opensubkey', 'deletesubkeytree', 'deletevalue', 'save', 'load', 'selectnodes',
                     'selectsinglenode', 'createelement', 'setattribute', 'getattribute', 'appendchild', 'flush', 'waitforexit',
                     'getfiles', 'getdirectories', 'enumeratefiles', 'combine', 'getfilename', 'getdirectoryname', 'getextension',
                     'isnullorempty', 'isnullorwhitespace', 'concat', 'containskey', 'tryget', 'trygetvalue', 'where', 'foreach',
                     'new', 'invoke', 'getnewclosure', 'padleft', 'padright', 'normalize', 'checkaccess', 'tostring'}
OBJECT_MEMBERS = {'gettype', 'tostring', 'equals', 'gethashcode', 'psobject'}


def collect(root):
    order = {}
    for n in walk(root):
        if n.type == 'class_statement':
            c = Cls(n)
            CLASSES[c.name.lower()] = c
            order[c.name.lower()] = n.start_byte
        elif n.type == 'enum_statement':
            nm = T([x for x in n.children if x.type == 'simple_name'][0])
            ENUMS[nm.lower()] = {T([y for y in m.children if y.type == 'simple_name'][0]).lower() for m in n.children if m.type == 'enum_member'}
            order[nm.lower()] = n.start_byte
    for c in CLASSES.values():
        if c.base and c.base.lower() in CLASSES:
            if order[c.base.lower()] > order[c.name.lower()]:
                err('ORDER', line_of(c.node), 'class %s derives from %s which is defined later' % (c.name, c.base))


def norm_type(text):
    """Class/enum name when text names one of ours (and is not an array), else None."""
    if text is None:
        return None
    t = text.strip()
    if t.endswith(']') and '[' in t:
        return None  # arrays and generics: unknown element type
    k = t.lower()
    if k in CLASSES or k in ENUMS:
        return k
    return None


def find_prop(cls, name):
    c = cls
    seen = 0
    while c is not None and seen < 10:
        if name in c.props:
            return c.props[name]
        c = CLASSES.get(c.base.lower()) if c.base else None
        seen += 1
    return None


def find_methods(cls, name):
    out = []
    c = cls
    seen = 0
    while c is not None and seen < 10:
        for m in c.methods:
            if m.name.lower() == name and not m.is_ctor:
                out.append(m)
        c = CLASSES.get(c.base.lower()) if c.base else None
        seen += 1
    return out


def ctors(cls):
    return [m for m in cls.methods if m.is_ctor]


# expression typing
WRAPPERS = {'pipeline', 'pipeline_chain', 'logical_expression', 'bitwise_expression', 'comparison_expression',
            'additive_expression', 'multiplicative_expression', 'format_expression', 'range_expression',
            'array_literal_expression', 'unary_expression', 'expression_with_unary_operator',
            'argument_expression', 'logical_argument_expression', 'bitwise_argument_expression',
            'comparison_argument_expression', 'additive_argument_expression', 'multiplicative_argument_expression',
            'format_argument_expression', 'range_argument_expression', 'statement_list', 'script_block_body'}


def descend(n):
    while n is not None and n.type in WRAPPERS:
        kids = [c for c in n.children if c.is_named and c.type != 'comment']
        if len(kids) != 1:
            break
        n = kids[0]
    return n


def count_args(arglist):
    for c in arglist.children:
        if c.type == 'argument_expression_list':
            return len([x for x in c.children if x.type == 'argument_expression'])
    return 0


class Env:
    def __init__(self, cls, method):
        self.cls = cls
        self.method = method
        self.types = {}  # var(lower) -> class key or None(conflict)

    def get(self, var):
        return self.types.get(var.lower().lstrip('$'))


def static_type_of_target(t, env):
    """Type of the left side of '.' or '::'. Returns (classKey or None, isStaticAccess)."""
    t = descend(t)
    if t is None:
        return None, False
    if t.type == 'type_literal':
        return norm_type(T(t)[1:-1]), True
    if t.type == 'variable':
        v = T(t).lower()
        if v == '$this':
            return (env.cls.name.lower() if env.cls else None), False
        return env.get(v), False
    if t.type == 'member_access':
        return type_of_member_access(t, env), False
    if t.type == 'invokation_expression':
        return type_of_invocation(t, env), False
    if t.type == 'parenthesized_expression':
        inner = [c for c in t.children if c.is_named]
        if len(inner) == 1:
            return type_of_expr(inner[0], env), False
        return None, False
    if t.type == 'cast_expression':
        tl = [c for c in t.children if c.type == 'type_literal']
        if tl:
            return norm_type(T(tl[0])[1:-1]), False
    return None, False


def type_of_expr(n, env):
    n = descend(n)
    if n is None:
        return None
    if n.type in ('member_access', 'invokation_expression', 'variable', 'cast_expression', 'parenthesized_expression', 'type_literal'):
        if n.type == 'type_literal':
            return None
        ty, static = static_type_of_target(n, env)
        return ty
    return None


def type_of_member_access(n, env):
    kids = n.children
    if len(kids) < 3:
        return None
    target, sep, name = kids[0], kids[1].type, T(kids[2])
    tcls, static = static_type_of_target(target, env)
    if tcls is None:
        return None
    if tcls in ENUMS:
        return None
    cls = CLASSES.get(tcls)
    if cls is None:
        return None
    p = find_prop(cls, name.lower())
    if p is None:
        return None
    return norm_type(p[0])


def type_of_invocation(n, env):
    kids = n.children
    if len(kids) < 4:
        return None
    target, name, args = kids[0], T(kids[2]), kids[3]
    tcls, static = static_type_of_target(target, env)
    if tcls is None:
        return None
    cls = CLASSES.get(tcls)
    if cls is None:
        return None
    if name.lower() == 'new':
        return tcls
    ms = [m for m in find_methods(cls, name.lower()) if len(m.params) == count_args(args)]
    types = {norm_type(m.ret) for m in ms}
    if len(types) == 1:
        return types.pop()
    return None


# checks per node
def check_member_access(n, env):
    kids = n.children
    if len(kids) < 3 or kids[2].type != 'member_name':
        return
    target, sep, name = kids[0], kids[1].type, T(kids[2])
    tcls, static = static_type_of_target(target, env)
    if tcls is None:
        STATS['members_unresolved'] += 1
        return
    STATS['members_checked'] += 1
    if tcls in ENUMS:
        if sep == '::' and name.lower() not in ENUMS[tcls] and name.lower() not in ('tostring', 'gettype', 'hasflag'):
            err('MEMBER', line_of(n), 'enum %s has no member %s' % (tcls, name))
        return
    cls = CLASSES.get(tcls)
    if cls is None:
        return
    lname = name.lower()
    if lname in OBJECT_MEMBERS:
        return
    p = find_prop(cls, lname)
    if p is not None:
        if sep == '::' and not p[1]:
            err('MEMBER', line_of(n), '%s.%s is an instance property accessed statically' % (cls.name, name))
        return
    if find_methods(cls, lname):
        return
    err('MEMBER', line_of(n), 'class %s has no property %s' % (cls.name, name))


def check_invocation(n, env):
    kids = n.children
    if len(kids) < 4 or kids[2].type != 'member_name' or kids[3].type != 'argument_list':
        return
    target, sep, name, args = kids[0], kids[1].type, T(kids[2]), kids[3]
    if name.startswith('$'):
        return  # the method name is a variable: nothing to resolve statically
    argc = count_args(args)
    tcls, static = static_type_of_target(target, env)
    lname = name.lower()
    if tcls is None:
        STATS['calls_unresolved'] += 1
        same_name = [m for cls in CLASSES.values() for m in find_methods(cls, lname)]
        if any(len(m.params) == argc for m in same_name):
            review('CALL?', line_of(n), 'unresolved target for .%s(%d args): %s' % (name, argc, T(target)[:40]))
        elif same_name and lname not in FRAMEWORK_METHODS:
            review('CALL??', line_of(n), '.%s(%d args) on %s; our methods of that name take %s' % (
                name, argc, T(target)[:40], sorted({len(m.params) for m in same_name})))
        return
    if tcls in ENUMS:
        return
    STATS['calls_checked'] += 1
    cls = CLASSES[tcls]
    if lname == 'new' and sep == '::':
        cs = ctors(cls)
        ok = (len(cs) == 0 and argc == 0) or any(len(c.params) == argc for c in cs)
        if not ok:
            err('CALL', line_of(n), '%s::new called with %d args; constructors take %s' % (cls.name, argc, sorted({len(c.params) for c in cs}) or [0]))
        return
    if lname in OBJECT_MEMBERS:
        return
    ms = find_methods(cls, lname)
    if not ms:
        err('CALL', line_of(n), '%s has no method %s' % (cls.name, name))
        return
    if not any(len(m.params) == argc for m in ms):
        err('CALL', line_of(n), '%s.%s called with %d args; defined with %s' % (cls.name, name, argc, sorted({len(m.params) for m in ms})))
        return
    cand = [m for m in ms if len(m.params) == argc]
    if sep == '::' and not any(m.static for m in cand):
        err('CALL', line_of(n), '%s.%s is an instance method called statically' % (cls.name, name))
    if sep == '.' and static and target.type != 'type_literal' and all(m.static for m in cand):
        pass  # static method through instance: allowed by PowerShell


# scopes and variables
AUTO_VARS = {'_', 'this', 'true', 'false', 'null', 'psitem', 'psversiontable', 'host', 'pscommandpath', 'psscriptroot',
             'lasterrorcode', 'lastexitcode', 'erroractionpreference', 'progresspreference', 'pwd', 'env', 'args',
             'matches', 'error', 'foreach', 'switch', 'input', 'pid', 'home', 'profile', 'myinvocation', 'psboundparameters',
             'verbosepreference', 'warningpreference', 'psedition', 'ispresent', 'executioncontext', 'psculture', 'psuiculture',
             'pscmdlet', 'nestedpromptlevel', 'consolefilename', 'shellid', 'stacktrace', 'event', 'eventargs', 'sender'}
RESERVED = {'pid', 'host', 'input', 'args', 'matches', 'error', 'home', 'profile', 'true', 'false', 'foreach',
            'switch', 'psitem', 'this', 'pwd', 'myinvocation', 'psboundparameters', 'psversiontable', 'lastexitcode'}


def var_name(text):
    t = text
    if t.startswith('${') and t.endswith('}'):
        t = t[2:-1]
    else:
        t = t.lstrip('$@')
    return t


def scope_defs_and_reads(scope_node, param_vars, skip_types):
    """Defined and read variables inside scope_node, not descending into nested scopes in skip_types."""
    defs = set(v.lower() for v in param_vars)
    reads = []
    lhs_defs = set()

    def visit(n, in_lhs):
        if n.type in skip_types and n is not scope_node:
            return
        if n.type == 'assignment_expression':
            kids = n.children
            lhs = kids[0] if kids else None
            if lhs is not None:
                ltxt = T(lhs).strip()
                if re.match(r'^(\[[^\]]+\])*\$\{?[A-Za-z_]\w*\}?$', ltxt):
                    m = re.search(r'\$\{?([A-Za-z_]\w*)\}?$', ltxt)
                    defs.add(m.group(1).lower())
                    lhs_defs.add(id(lhs))
                    # a typed LHS like [string]$x has a type_literal inside: nothing else to read
                else:
                    visit(lhs, True)
            for c in kids[1:]:
                visit(c, False)
            return
        if n.type == 'foreach_statement':
            for c in n.children:
                if c.type == 'variable':
                    defs.add(var_name(T(c)).lower())
                else:
                    visit(c, False)
            return
        if n.type == 'script_parameter':
            for c in n.children:
                if c.type == 'variable':
                    defs.add(var_name(T(c)).lower())
                else:
                    visit(c, False)
            return
        if n.type == 'catch_clause':
            pass
        if n.type == 'variable':
            nm = var_name(T(n))
            if ':' in nm:
                return
            reads.append((nm.lower(), line_of(n)))
            return
        if n.type in ('splatted_variable',):
            nm = T(n).lstrip('@')
            reads.append((nm.lower(), line_of(n)))
            return
        for c in n.children:
            visit(c, in_lhs)

    visit(scope_node, False)
    return defs, reads


def check_scope_vars(scope_node, param_vars, skip_types, label, extra_defs=()):
    defs, reads = scope_defs_and_reads(scope_node, param_vars, skip_types)
    defs |= set(x.lower() for x in extra_defs)
    reported = set()
    for nm, ln in reads:
        if nm in defs or nm in AUTO_VARS or nm.startswith('script:') or nm.startswith('env:'):
            continue
        if (nm, ln) in reported:
            continue
        reported.add((nm, ln))
        err('UNDEF', ln, 'variable $%s is read but never assigned in %s' % (nm, label))


# strings, comments, misc
def blank_source(root):
    """Source with strings and comments replaced by spaces (line structure kept)."""
    buf = bytearray(SRC)
    for n in walk(root):
        if n.type in ('string_literal', 'expandable_string_literal', 'verbatim_string_characters',
                      'verbatim_here_string_characters', 'expandable_here_string_literal', 'comment'):
            for i in range(n.start_byte, n.end_byte):
                if buf[i] not in (10, 13):
                    buf[i] = 32
    return buf.decode('utf-8', 'replace')


LATE_BOUND = ['system.io.compression', 'system.net.http', 'system.windows', 'system.web', 'system.serviceprocess',
              'system.data', 'system.drawing', 'system.directoryservices', 'system.xml.linq', 'microsoft.management.infrastructure']
SAFE_TYPES = {'string', 'int', 'long', 'double', 'bool', 'char', 'byte', 'object', 'void', 'array', 'hashtable', 'regex',
              'xml', 'datetime', 'timespan', 'guid', 'uint32', 'uint64', 'int64', 'int32', 'decimal', 'type', 'scriptblock',
              'switch', 'ordered', 'pscustomobject', 'version', 'math', 'convert', 'environment', 'console', 'platformid',
              'ref', 'single', 'float', 'short', 'ushort', 'uint16', 'sbyte', 'string[]', 'bigint', 'cmdletbinding',
              'validateset', 'validaterange', 'parameter', 'allownull', 'psobject', 'collections.generic.list',
              'securestring', 'void', 'bitconverter', 'array', 'iconvertible', 'uri', 'ipaddress', 'datetimeoffset', 'wmi', 'cimsession'}


def check_types(root):
    for n in walk(root):
        if n.type != 'type_literal':
            continue
        txt = T(n)[1:-1].strip()
        base = re.split(r'[\[,]', txt)[0].strip().lower()
        if not base:
            continue
        for pre in LATE_BOUND:
            if base == pre or base.startswith(pre + '.'):
                err('TYPE', line_of(n), 'type [%s] lives in an assembly that is not loaded at parse time; use late binding' % txt)
        if base in CLASSES or base in ENUMS or base in SAFE_TYPES:
            continue
        if base.startswith('system.') or base.startswith('microsoft.win32') or base.startswith('security.') or \
                base.startswith('io.') or base.startswith('collections.') or base.startswith('diagnostics.') or \
                base.startswith('globalization.') or base.startswith('text.') or base.startswith('net.') or \
                base.startswith('management.'):
            continue
        review('TYPE?', line_of(n), 'type [%s] is neither ours nor a well-known framework type' % txt)


def check_forward_refs(root):
    order = {}
    for n in root.children:
        if n.type == 'class_statement':
            order[T([x for x in n.children if x.type == 'simple_name'][0]).lower()] = n.start_byte
        elif n.type == 'enum_statement':
            order[T([x for x in n.children if x.type == 'simple_name'][0]).lower()] = n.start_byte
    for n in root.children:
        if n.type != 'class_statement':
            continue
        me = T([x for x in n.children if x.type == 'simple_name'][0]).lower()
        for d in walk(n):
            if d.type != 'type_literal':
                continue
            base = re.split(r'[\[,]', T(d)[1:-1])[0].strip().lower()
            inner = re.findall(r'[A-Za-z_]\w*', T(d)[1:-1])
            for nm in set([base] + [x.lower() for x in inner]):
                if nm in order and order[nm] > order[me]:
                    review('FWDREF', line_of(d), 'class %s refers to %s which is defined later in the file' % (me, nm))


def check_reserved(root):
    for n in walk(root):
        names = []
        if n.type == 'assignment_expression' and n.children:
            ltxt = T(n.children[0]).strip()
            mm = re.match(r'^(?:\[[^\]]+\])?\$\{?([A-Za-z_]\w*)\}?$', ltxt)
            if mm:
                names.append(mm.group(1))
        elif n.type == 'class_method_parameter':
            names += [var_name(T(v)) for v in n.children if v.type == 'variable']
        elif n.type in ('script_parameter', 'parameter'):
            names += [var_name(T(v)) for v in walk(n) if v.type == 'variable' and re.match(r'^\$[A-Za-z_]\w*$', T(v))][:1]
        elif n.type == 'foreach_statement':
            names += [var_name(T(v)) for v in n.children if v.type == 'variable']
        for nm in names:
            if nm.lower() in RESERVED:
                err('RESERVED', line_of(n), 'variable or parameter named like automatic variable $%s' % nm)


def main(path):
    global SRC
    SRC = open(path, 'rb').read()
    text = SRC.decode('utf-8', 'replace')
    for i, ln in enumerate(text.split('\n')):
        for ch in ln.rstrip('\r'):
            if ord(ch) > 126 or (ord(ch) < 32 and ch != '\t'):
                err('ASCII', i + 1, 'non-ASCII or control character U+%04X' % ord(ch))
                break
    tree = PARSER.parse(SRC)
    root = tree.root_node
    for n in walk(root):
        if n.type == 'ERROR' or n.is_missing:
            if re.match(r'^\s*:\s*base\s*\(', T(n)):
                review('NOTE', line_of(n), 'constructor chaining ": base(...)" is valid PowerShell but this parser cannot read it')
                continue
            err('PARSE', line_of(n), 'syntax error near: ' + T(n)[:60].replace('\n', ' '))
    collect(root)

    # duplicate signatures
    for c in CLASSES.values():
        seen = {}
        for m in c.methods:
            key = (m.name.lower(), len(m.params), m.static)
            sig = (m.name.lower(), tuple(norm_t.lower() for norm_t, _ in m.params))
            if sig in seen:
                err('DUP', line_of(m.node), '%s.%s has a duplicate signature' % (c.name, m.name))
            seen[sig] = True

    # a property and a method with the same name (also through inheritance) confuse PowerShell's binder
    for c in CLASSES.values():
        chain = []
        k = c
        guard = 0
        while k is not None and guard < 10:
            chain.append(k)
            k = CLASSES.get(k.base.lower()) if k.base else None
            guard += 1
        props = {}
        for k in chain:
            for pn in k.props:
                props[pn] = k.name
        for k in chain:
            for m in k.methods:
                if not m.is_ctor and m.name.lower() in props:
                    err('DUPNAME', line_of(m.node), 'method %s.%s has the same name as property %s.%s' % (k.name, m.name, props[m.name.lower()], m.name))

    # method names that are class keywords; locals that shadow a property of their own class
    KW = {'base', 'class', 'enum', 'hidden', 'static', 'using', 'function', 'param', 'return', 'switch', 'if', 'foreach', 'try', 'catch', 'finally', 'throw', 'trap', 'data', 'dynamicparam', 'begin', 'process', 'end', 'filter', 'workflow', 'in'}
    for c in CLASSES.values():
        for m in c.methods:
            if not m.is_ctor and m.name.lower() in KW:
                err('KEYWORD', line_of(m.node), 'method name %s.%s is a PowerShell keyword' % (c.name, m.name))
        chain = []
        k = c
        g = 0
        while k is not None and g < 10:
            chain.append(k)
            k = CLASSES.get(k.base.lower()) if k.base else None
            g += 1
        pnames = {}
        for k in chain:
            for pn, (pt, st) in k.props.items():
                if st:
                    pnames[pn] = (k.name, st)
        for m in c.methods:
            if m.body is None:
                continue
            for n in walk(m.body):
                if n.type == 'assignment_expression' and n.children:
                    mm = re.match(r'^(?:\[[^\]]+\])?\$([A-Za-z_]\w*)$', T(n.children[0]).strip())
                    if mm and mm.group(1).lower() in pnames:
                        err('SHADOW', line_of(n), 'local $%s in %s.%s has the same name as property %s.%s' % (mm.group(1), c.name, m.name, pnames[mm.group(1).lower()][0], mm.group(1)))
            for pt, pn in m.params:
                if pn.lstrip('$').lower() in pnames:
                    err('SHADOW', line_of(m.node), 'parameter %s of %s.%s has the same name as a property' % (pn, c.name, m.name))

    # return-path rules
    for c in CLASSES.values():
        for m in c.methods:
            if m.body is None:
                continue
            stmts = []
            for n in walk(m.body):
                if n.type == 'statement_list' and n.parent is not None and n.parent.type == 'script_block_body':
                    stmts = [x for x in n.children if x.is_named and x.type != 'comment']
                    break
            last = stmts[-1] if stmts else None
            returns_value = False
            for n in walk(m.body):
                if n.type == 'flow_control_statement' and T(n).strip().lower().startswith('return'):
                    rest = T(n).strip()[6:].strip()
                    if rest:
                        returns_value = True
                        if m.ret is not None and m.ret.lower() == 'void' and n.parent is not None:
                            err('RETURN', line_of(n), '%s.%s is void but returns a value' % (c.name, m.name))
            if m.ret is not None and m.ret.lower() != 'void':
                ok = last is not None and last.type == 'flow_control_statement' and T(last).strip().lower().startswith(('return', 'throw'))
                if not ok:
                    err('RETURN', line_of(m.node), '%s.%s must end with return/throw (last statement: %s)' % (c.name, m.name, (last.type if last is not None else 'none')))
            if m.static:
                for n in walk(m.body):
                    if n.type == 'variable' and T(n).lower() == '$this':
                        err('STATIC-THIS', line_of(n), '$this inside static method %s.%s' % (c.name, m.name))
                        break

    # $this inside pipeline script blocks, $script:/$global: inside classes
    for c in CLASSES.values():
        for m in c.methods:
            if m.body is None:
                continue
            for n in walk(m.body):
                if n.type == 'script_block_expression':
                    if any(x.type == 'variable' and T(x).lower() == '$this' for x in walk(n)):
                        review('THIS-IN-BLOCK', line_of(n), '$this inside a script block in %s.%s' % (c.name, m.name))
                if n.type == 'variable':
                    tv = T(n).lower()
                    if tv.startswith('$script:') or tv.startswith('$global:'):
                        err('SCOPE', line_of(n), '%s inside class method %s.%s' % (T(n), c.name, m.name))

    # per-method typing, calls, members, variables
    for c in CLASSES.values():
        for m in c.methods:
            if m.body is None:
                continue
            env = Env(c, m)
            for ptype, pname in m.params:
                env.types[pname.lstrip('$').lower()] = norm_type(ptype)
            # local variable types (flow-insensitive; conflicts become unknown)
            seen = defaultdict(set)
            for n in walk(m.body):
                if n.type == 'assignment_expression':
                    kids = n.children
                    ltxt = T(kids[0]).strip()
                    mm = re.match(r'^(?:\[([^\]]+)\])?\$([A-Za-z_]\w*)$', ltxt)
                    if mm and len(kids) >= 3:
                        declared = norm_type(mm.group(1)) if mm.group(1) else None
                        right = kids[2]
                        ty = declared or type_of_expr(right, env)
                        seen[mm.group(2).lower()].add(ty)
                elif n.type == 'foreach_statement':
                    for x in n.children:
                        if x.type == 'variable':
                            seen[var_name(T(x)).lower()].add(None)
            for v, tys in seen.items():
                if v in env.types and env.types[v] is not None:
                    continue
                env.types[v] = tys.pop() if len(tys) == 1 else None
            # second pass so that chained locals resolve (a = [X]::new(); b = a.Prop)
            for _ in range(2):
                seen = defaultdict(set)
                for n in walk(m.body):
                    if n.type == 'assignment_expression':
                        kids = n.children
                        ltxt = T(kids[0]).strip()
                        mm = re.match(r'^(?:\[([^\]]+)\])?\$([A-Za-z_]\w*)$', ltxt)
                        if mm and len(kids) >= 3:
                            declared = norm_type(mm.group(1)) if mm.group(1) else None
                            seen[mm.group(2).lower()].add(declared or type_of_expr(kids[2], env))
                    elif n.type == 'foreach_statement':
                        for x in n.children:
                            if x.type == 'variable':
                                seen[var_name(T(x)).lower()].add(None)
                for v, tys in seen.items():
                    if any(pn.lstrip('$').lower() == v for _, pn in m.params):
                        continue
                    env.types[v] = next(iter(tys)) if len(tys) == 1 else None
            for n in walk(m.body):
                if n.type == 'invokation_expression':
                    check_invocation(n, env)
                elif n.type == 'member_access':
                    # skip the member_access that is only the target of an invocation (its last name is a property: still checked)
                    check_member_access(n, env)
            check_scope_vars(m.body, [p[1].lstrip('$') for p in m.params], {'class_statement', 'function_statement'}, '%s.%s' % (c.name, m.name))

    # script level + functions
    top_env = Env(None, None)
    seen = defaultdict(set)
    for n in walk(root):
        if n.type == 'assignment_expression':
            # only statements outside classes
            p = n
            inside_class = False
            while p is not None:
                if p.type == 'class_statement':
                    inside_class = True
                    break
                p = p.parent
            if inside_class:
                continue
            kids = n.children
            ltxt = T(kids[0]).strip()
            mm = re.match(r'^(?:\[([^\]]+)\])?\$([A-Za-z_]\w*)$', ltxt)
            if mm and len(kids) >= 3:
                declared = norm_type(mm.group(1)) if mm.group(1) else None
                seen[mm.group(2).lower()].add(declared or type_of_expr(kids[2], top_env))
    for v, tys in seen.items():
        top_env.types[v] = next(iter(tys)) if len(tys) == 1 else None
    for n in walk(root):
        p = n
        inside_class = False
        while p is not None:
            if p.type == 'class_statement':
                inside_class = True
                break
            p = p.parent
        if inside_class:
            continue
        if n.type == 'invokation_expression':
            check_invocation(n, top_env)
        elif n.type == 'member_access':
            check_member_access(n, top_env)
    # script scope variables: param block + script level
    params = []
    for n in walk(root):
        if n.type == 'param_block':
            params = [var_name(T(v)) for v in walk(n) if v.type == 'variable' and re.match(r'^\$[A-Za-z_]\w*$', T(v))]
            break
    check_scope_vars(root, params + ['ElevatedChild'], {'class_statement', 'function_statement', 'param_block', 'enum_statement'}, 'script scope',
                     extra_defs=['PSBoundParameters'])
    for n in walk(root):
        if n.type == 'function_statement':
            fparams = [var_name(T(v)) for v in walk(n) if v.type == 'variable' and re.match(r'^\$[A-Za-z_]\w*$', T(v)) and v.parent is not None and v.parent.type in ('parameter_list', 'script_parameter', 'param_block', 'parameter', 'attributed_variable')]
            check_scope_vars(n, fparams, {'class_statement'}, 'function ' + T([c for c in n.children if c.type == 'function_name'][0]) if [c for c in n.children if c.type == 'function_name'] else 'function',
                             extra_defs=['Bound', 'Elevate', 'Fix64', 'script'])

    # source-level checks on blanked text
    blank = blank_source(root)
    for i, ln in enumerate(blank.split('\n')):
        if re.search(r'\?\?|\?\.|&&|\|\|', ln):
            err('PS7', i + 1, 'PowerShell 7 only operator: ' + ln.strip()[:80])
    # (reserved-name checks are done on the syntax tree below)
    for n in walk(root):
        if n.type == 'expandable_string_literal':
            s = T(n)
            for mm in re.finditer(r'\$[A-Za-z_]\w*:(?!:)', s):
                err('STRING', line_of(n), 'variable followed by colon inside a double-quoted string: ' + s[:60])
                break
    check_types(root)
    check_reserved(root)
    check_forward_refs(root)

    # class-member references on unknown variables named like our typed conventions
    return 0


if __name__ == '__main__':
    main(sys.argv[1])
    for kind, ln, msg in sorted(ERRORS, key=lambda x: (x[1], x[0])):
        print('ERROR  %-12s line %-5d %s' % (kind, ln, msg))
    for kind, ln, msg in sorted(REVIEW, key=lambda x: (x[0], x[1])):
        print('review %-12s line %-5d %s' % (kind, ln, msg))
    print('classes: %d  enums: %d  errors: %d  review items: %d' % (len(CLASSES), len(ENUMS), len(ERRORS), len(REVIEW)))
    print('coverage: calls checked %d / unresolved %d ; member accesses checked %d / unresolved %d' % (
        STATS['calls_checked'], STATS['calls_unresolved'], STATS['members_checked'], STATS['members_unresolved']))
    sys.exit(1 if ERRORS else 0)
