"""Comment filtering by byte offsets, preserving lexical separators."""
import tree_sitter_c, tree_sitter_cpp, tree_sitter_java, tree_sitter_go
import tree_sitter_javascript, tree_sitter_typescript
from tree_sitter import Language, Parser

GRAMMARS = dict(c=tree_sitter_c.language,cpp=tree_sitter_cpp.language,
                java=tree_sitter_java.language,go=tree_sitter_go.language,
                javascript=tree_sitter_javascript.language,typescript=tree_sitter_typescript.language_typescript,
                tsx=tree_sitter_typescript.language_tsx)


def remove(content,language):
    data = content.encode()
    root = Parser(Language(GRAMMARS[language]())).parse(data).root_node
    todo = [root]
    cursor = 0
    parts = []
    while todo:
        node = todo.pop()
        if node.type in ('comment','line_comment','block_comment'):
            parts.append(data[cursor:node.start_byte])
            parts.append(b'\n'*data[node.start_byte:node.end_byte].count(b'\n') or b' ')
            cursor = node.end_byte
        elif node.child_count:
            todo.extend(reversed(node.named_children))
    parts.append(data[cursor:])
    return b''.join(parts).decode()
