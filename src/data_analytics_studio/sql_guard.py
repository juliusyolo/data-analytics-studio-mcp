"""Strict read-only SQL validator for DuckDB analytical queries.

Provides lexer-based defense-in-depth alongside DuckDB's `enable_external_access=false`
and `lock_configuration=true` runtime isolation.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Set

from .config import DataAnalyticsError

ALLOWED_LEADING_KEYWORDS: Set[str] = {
    "SELECT",
    "WITH",
    "DESCRIBE",
    "SUMMARIZE",
    "SHOW",
    "EXPLAIN",
    "VALUES",
    "PIVOT",
    "UNPIVOT",
}

# Keywords that are strictly forbidden anywhere outside quoted literals/identifiers
ALWAYS_FORBIDDEN_KEYWORDS: Set[str] = {
    "ATTACH",
    "DETACH",
    "PRAGMA",
    "INSTALL",
    "CHECKPOINT",
    "VACUUM",
    "TRUNCATE",
    "GRANT",
    "REVOKE",
}

# DDL / DML / session-mutating keywords forbidden at statement positions
STATEMENT_FORBIDDEN_KEYWORDS: Set[str] = {
    "COPY",
    "LOAD",
    "CREATE",
    "DROP",
    "INSERT",
    "UPDATE",
    "DELETE",
    "ALTER",
    "CALL",
    "SET",
    "RESET",
    "EXPORT",
    "IMPORT",
    "MERGE",
    "USE",
    "BEGIN",
    "COMMIT",
    "ROLLBACK",
}

# Two-word mutation/exfiltration patterns blocked anywhere outside quotes
FORBIDDEN_BIGRAMS = {
    ("CREATE", "TABLE"),
    ("CREATE", "TEMP"),
    ("CREATE", "TEMPORARY"),
    ("CREATE", "VIEW"),
    ("CREATE", "OR"),
    ("CREATE", "SCHEMA"),
    ("CREATE", "MACRO"),
    ("CREATE", "FUNCTION"),
    ("CREATE", "SECRET"),
    ("CREATE", "PERSISTENT"),
    ("CREATE", "INDEX"),
    ("CREATE", "SEQUENCE"),
    ("CREATE", "TYPE"),
    ("DROP", "TABLE"),
    ("DROP", "VIEW"),
    ("DROP", "SCHEMA"),
    ("DROP", "MACRO"),
    ("DROP", "SECRET"),
    ("DROP", "INDEX"),
    ("DROP", "SEQUENCE"),
    ("DROP", "TYPE"),
    ("ALTER", "TABLE"),
    ("ALTER", "VIEW"),
    ("ALTER", "DATABASE"),
    ("INSERT", "INTO"),
    ("DELETE", "FROM"),
    ("COPY", "FROM"),
    ("EXPORT", "DATABASE"),
    ("IMPORT", "DATABASE"),
}

# External-access / filesystem / secret-inspection functions blocked at SQL layer too
FORBIDDEN_FUNCTIONS: Set[str] = {
    "READ_TEXT",
    "READ_BLOB",
    "READ_CSV",
    "READ_CSV_AUTO",
    "READ_PARQUET",
    "READ_JSON",
    "READ_JSON_AUTO",
    "READ_JSON_OBJECTS",
    "READ_NDJSON",
    "READ_NDJSON_AUTO",
    "READ_NDJSON_OBJECTS",
    "READ_XLSX",
    "GLOB",
    "SNIFF_CSV",
    "PARQUET_SCAN",
    "PARQUET_METADATA",
    "PARQUET_SCHEMA",
    "PARQUET_FILE_METADATA",
    "PARQUET_KV_METADATA",
    "SQLITE_SCAN",
    "SQLITE_ATTACH",
    "POSTGRES_SCAN",
    "POSTGRES_ATTACH",
    "MYSQL_SCAN",
    "MYSQL_ATTACH",
    "ICEBERG_SCAN",
    "DELTA_SCAN",
    "ST_READ",
    "EXCEL_TEXT",
    "DUCKDB_SECRETS",
    "DUCKDB_SETTINGS",
    "DUCKDB_EXTENSIONS",
    "DUCKDB_DATABASES",
    "DUCKDB_VARIABLES",
    "PRAGMA_DATABASE_LIST",
    "PRAGMA_VERSION",
    "PRAGMA_PLATFORM",
    "WHICH_SECRET",
    "GETENV",
    "CURRENT_SETTING",
    "HTTP_GET",
    "HTTP_POST",
}


class SQLSecurityError(DataAnalyticsError):
    """Raised when a SQL query violates the read-only security policy."""


@dataclass(frozen=True)
class _Token:
    kind: str  # "WORD", "STRING", "IDENT", "SEMI", "LPAREN", "RPAREN", "DOT", "COMMA", "OTHER"
    text: str
    upper: str


def _tokenize_sql(sql: str) -> List[_Token]:
    """Tokenize SQL while stripping comments and preserving string/identifier boundaries."""
    tokens: List[_Token] = []
    n = len(sql)
    i = 0

    while i < n:
        ch = sql[i]

        # Whitespace
        if ch.isspace():
            i += 1
            continue

        # Single-line comment -- ...
        if ch == "-" and i + 1 < n and sql[i + 1] == "-":
            i += 2
            while i < n and sql[i] != "\n":
                i += 1
            continue

        # Block comment /* ... */ (supports nesting as in DuckDB/PostgreSQL)
        if ch == "/" and i + 1 < n and sql[i + 1] == "*":
            depth = 1
            i += 2
            while i < n and depth > 0:
                if sql[i] == "/" and i + 1 < n and sql[i + 1] == "*":
                    depth += 1
                    i += 2
                elif sql[i] == "*" and i + 1 < n and sql[i + 1] == "/":
                    depth -= 1
                    i += 2
                else:
                    i += 1
            if depth > 0:
                raise SQLSecurityError("Unterminated block comment in SQL query.")
            continue

        # Single-quoted string literal '...' (with '' escape)
        if ch == "'":
            start = i
            i += 1
            closed = False
            while i < n:
                if sql[i] == "'":
                    if i + 1 < n and sql[i + 1] == "'":
                        i += 2
                        continue
                    i += 1
                    closed = True
                    break
                i += 1
            if not closed:
                raise SQLSecurityError("Unterminated single-quoted string literal in SQL query.")
            lit = sql[start:i]
            tokens.append(_Token("STRING", lit, lit.upper()))
            continue

        # Double-quoted identifier "..." (with "" escape)
        if ch == '"':
            start = i
            i += 1
            closed = False
            while i < n:
                if sql[i] == '"':
                    if i + 1 < n and sql[i + 1] == '"':
                        i += 2
                        continue
                    i += 1
                    closed = True
                    break
                i += 1
            if not closed:
                raise SQLSecurityError("Unterminated double-quoted identifier in SQL query.")
            ident = sql[start:i]
            tokens.append(_Token("IDENT", ident, ident.upper()))
            continue

        # Dollar-quoted string $tag$...$tag$
        if ch == "$":
            j = i + 1
            while j < n and (sql[j].isalnum() or sql[j] == "_"):
                j += 1
            if j < n and sql[j] == "$":
                tag = sql[i : j + 1]
                end_pos = sql.find(tag, j + 1)
                if end_pos == -1:
                    raise SQLSecurityError(f"Unterminated dollar-quoted string ({tag}) in SQL query.")
                lit = sql[i : end_pos + len(tag)]
                tokens.append(_Token("STRING", lit, lit.upper()))
                i = end_pos + len(tag)
                continue

        # Punctuation
        if ch == ";":
            tokens.append(_Token("SEMI", ";", ";"))
            i += 1
            continue
        if ch == "(":
            tokens.append(_Token("LPAREN", "(", "("))
            i += 1
            continue
        if ch == ")":
            tokens.append(_Token("RPAREN", ")", ")"))
            i += 1
            continue
        if ch == ".":
            tokens.append(_Token("DOT", ".", "."))
            i += 1
            continue
        if ch == ",":
            tokens.append(_Token("COMMA", ",", ","))
            i += 1
            continue

        # Unquoted word / identifier / keyword
        if ch.isalpha() or ch == "_":
            start = i
            i += 1
            while i < n and (sql[i].isalnum() or sql[i] == "_"):
                i += 1
            word = sql[start:i]
            tokens.append(_Token("WORD", word, word.upper()))
            continue

        # Numbers & operators
        start = i
        i += 1
        while i < n and not (
            sql[i].isspace()
            or sql[i] in "();.,'\"$"
            or sql[i].isalpha()
            or sql[i] == "_"
            or (sql[i] == "-" and i + 1 < n and sql[i + 1] == "-")
            or (sql[i] == "/" and i + 1 < n and sql[i + 1] == "*")
        ):
            i += 1
        raw_op = sql[start:i]
        tokens.append(_Token("OTHER", raw_op, raw_op.upper()))

    return tokens


def validate_read_only_sql(sql: str) -> str:
    """Validate that `sql` is a single, read-only analytical query with no external-access calls.

    Returns the stripped SQL (with an optional single trailing semicolon removed).
    Raises `SQLSecurityError` if any forbidden construct is detected.
    """
    if not isinstance(sql, str) or not sql.strip():
        raise SQLSecurityError("SQL query must be a non-empty string.")

    tokens = _tokenize_sql(sql)
    if not tokens:
        raise SQLSecurityError("SQL query contains no executable statements.")

    # 1. Block multi-statement queries: only a single trailing semicolon is allowed.
    semi_indices = [idx for idx, tok in enumerate(tokens) if tok.kind == "SEMI"]
    if len(semi_indices) > 1:
        raise SQLSecurityError("Multiple SQL statements separated by `;` are strictly forbidden.")
    if len(semi_indices) == 1 and semi_indices[0] != len(tokens) - 1:
        raise SQLSecurityError("Multi-statement SQL injection (`;` followed by more tokens) is forbidden.")
    if semi_indices:
        tokens = tokens[:-1]
    if not tokens:
        raise SQLSecurityError("SQL query contains no executable statements.")

    # 2. Leading keyword must be in the read-only allowlist.
    first = tokens[0]
    if first.kind != "WORD" or first.upper not in ALLOWED_LEADING_KEYWORDS:
        if first.kind == "WORD" and first.upper in (ALWAYS_FORBIDDEN_KEYWORDS | STATEMENT_FORBIDDEN_KEYWORDS):
            raise SQLSecurityError(
                f"Forbidden SQL statement `{first.upper}`. Only read-only queries "
                f"({', '.join(sorted(ALLOWED_LEADING_KEYWORDS))}) are permitted."
            )
        raise SQLSecurityError(
            f"SQL query must start with one of: {', '.join(sorted(ALLOWED_LEADING_KEYWORDS))} "
            f"(got `{first.text}`)."
        )

    # 3. If leading keyword is EXPLAIN, validate the inner explained statement too.
    if first.upper == "EXPLAIN":
        idx = 1
        # Skip optional ANALYZE or parenthesized options like EXPLAIN (FORMAT JSON)
        while idx < len(tokens):
            if tokens[idx].kind == "WORD" and tokens[idx].upper == "ANALYZE":
                idx += 1
                continue
            if tokens[idx].kind == "LPAREN":
                depth = 1
                idx += 1
                while idx < len(tokens) and depth > 0:
                    if tokens[idx].kind == "LPAREN":
                        depth += 1
                    elif tokens[idx].kind == "RPAREN":
                        depth -= 1
                    idx += 1
                continue
            break
        if idx >= len(tokens):
            raise SQLSecurityError("EXPLAIN requires a read-only query to explain.")
        inner = tokens[idx]
        if inner.kind != "WORD" or inner.upper not in (ALLOWED_LEADING_KEYWORDS - {"EXPLAIN"}):
            raise SQLSecurityError(
                f"EXPLAIN only permits read-only queries (got `{inner.text}`)."
            )

    # 4. Walk tokens to enforce parenthesis balance, forbidden keywords, bigrams, and file functions.
    depth = 0
    for i, tok in enumerate(tokens):
        prev_tok = tokens[i - 1] if i > 0 else None
        next_tok = tokens[i + 1] if i + 1 < len(tokens) else None

        if tok.kind == "LPAREN":
            depth += 1
            continue
        if tok.kind == "RPAREN":
            depth -= 1
            if depth < 0:
                raise SQLSecurityError("Unbalanced closing parenthesis `)` in SQL query.")
            continue

        if tok.kind != "WORD":
            continue

        word = tok.upper

        # 4a. Unconditionally forbidden keywords (unless qualified after a dot like t.attach)
        if word in ALWAYS_FORBIDDEN_KEYWORDS and not (prev_tok and prev_tok.kind == "DOT"):
            raise SQLSecurityError(f"Forbidden SQL keyword `{word}` detected.")

        # 4b. Forbidden external-access / filesystem / secret functions: word(...)
        if next_tok and next_tok.kind == "LPAREN" and word in FORBIDDEN_FUNCTIONS:
            raise SQLSecurityError(
                f"External/filesystem SQL function `{tok.text}()` is forbidden. "
                "Register datasets via the `sources` parameter instead."
            )

        # 4c. Statement-starting mutating keywords appearing right after a CTE/subquery close `)` at depth 0
        if depth == 0 and prev_tok and prev_tok.kind == "RPAREN" and word in STATEMENT_FORBIDDEN_KEYWORDS:
            raise SQLSecurityError(
                f"Forbidden SQL clause `{word}` following CTE/subquery. Only read-only queries are allowed."
            )

        # 4d. Forbidden COPY ... TO / FROM and mutating bigrams anywhere outside quotes
        if next_tok and next_tok.kind == "WORD" and (word, next_tok.upper) in FORBIDDEN_BIGRAMS:
            raise SQLSecurityError(f"Forbidden SQL construct `{word} {next_tok.upper}` detected.")

        # 4e. Block `COPY (...) TO` anywhere
        if word == "COPY" and next_tok and next_tok.kind == "LPAREN":
            raise SQLSecurityError("Forbidden SQL construct `COPY (...)` detected.")

        # 4f. Block DuckDB direct file-path replacement scans (`FROM '/path/to/file'` or `JOIN '/path'`)
        if word in ("FROM", "JOIN") and next_tok and next_tok.kind == "STRING":
            raise SQLSecurityError(
                "Direct file-path replacement scans (`FROM '...'`) are forbidden. "
                "Register datasets via the `sources` parameter instead."
            )

    if depth != 0:
        raise SQLSecurityError("Unbalanced parentheses in SQL query.")

    cleaned = sql.strip()
    if cleaned.endswith(";"):
        cleaned = cleaned[:-1].rstrip()
    return cleaned
