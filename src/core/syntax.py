"""Comment filtering by byte offsets, preserving lexical separators."""

import tree_sitter_c, tree_sitter_cpp, tree_sitter_java, tree_sitter_go
import tree_sitter_javascript, tree_sitter_typescript
import tree_sitter_bash, tree_sitter_rust, tree_sitter_yaml
from tree_sitter import Language, Parser

GRAMMARS = dict(
    shellscript=tree_sitter_bash.language,
    rust=tree_sitter_rust.language,
    yaml=tree_sitter_yaml.language,
    c=tree_sitter_c.language,
    cpp=tree_sitter_cpp.language,
    java=tree_sitter_java.language,
    go=tree_sitter_go.language,
    javascript=tree_sitter_javascript.language,
    typescript=tree_sitter_typescript.language_typescript,
    tsx=tree_sitter_typescript.language_tsx,
)


def remove(content, language, protected=None):
    data = content.encode()
    root = Parser(Language(GRAMMARS[language]())).parse(data).root_node
    todo = [root]
    cursor = 0
    parts = []
    while todo:
        node = todo.pop()
        if protected is not None and node.type in (
            "string",
            "template_string",
            "raw_string_literal",
            "string_literal",
            "interpreted_string_literal",
            "raw_string",
            "block_scalar",
            "heredoc_body",
            "double_quote_scalar",
            "single_quote_scalar",
            "text_block",
            "jsx_text",
        ):
            protected.update(range(node.start_point.row + 1, node.end_point.row + 1))
        if node.type in ("comment", "line_comment", "block_comment"):
            parts.append(data[cursor : node.start_byte])
            parts.append(b"\n" * data[node.start_byte : node.end_byte].count(b"\n") or b" ")
            cursor = node.end_byte
        elif node.child_count:
            todo.extend(reversed(node.named_children))
    parts.append(data[cursor:])
    return b"".join(parts).decode()
