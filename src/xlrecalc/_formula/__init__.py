"""Formula templates and code generation, with the grammar's names the engine uses.

Internal. ARCHITECTURE.md §5 describes the design. The grammar (tokens, syntax tree, exact
printing, the file form) is ``xlrecalc._grammar``; ``_forms`` gives its printer the engine's inputs.
"""

from xlrecalc._formula._codegen import ALLOWED_NAMES, MISSING, Compiled, compile_formula
from xlrecalc._formula._template import template_key
from xlrecalc._grammar._parser import Formula, FormulaSyntaxError, parse
from xlrecalc._grammar._tokens import Kind, Token, TokenizeError, tokenize

__all__ = [
    "ALLOWED_NAMES",
    "MISSING",
    "Compiled",
    "Formula",
    "FormulaSyntaxError",
    "Kind",
    "Token",
    "TokenizeError",
    "compile_formula",
    "parse",
    "template_key",
    "tokenize",
]
