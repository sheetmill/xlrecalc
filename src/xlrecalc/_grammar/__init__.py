"""Formula grammar: tokens, syntax tree, exact printing and the file form (ARCHITECTURE.md §5.2).

Internal. Its modules import only the standard library and each other (``tests/test_grammar.py``),
so that the grammar can leave the package as a whole, as the xlsx reader and writer did for xlio.
What the engine knows (its function names, its text of a number) comes in as arguments.
"""
