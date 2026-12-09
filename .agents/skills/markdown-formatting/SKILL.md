---
name: markdown-formatting
description: Use when creating, editing, reviewing, or formatting Markdown documentation, READMEs, or Markdown text responses. Keep documentation human-readable and consistently structured for AI assistants.
---

# Markdown Authoring Guide

Apply these rules when writing, reviewing, or editing Markdown. Preserve existing content and meaning, and avoid unrelated formatting changes.

## Paragraph and Line Wrap Rules

- Keep short paragraphs on a single source line when that improves diff readability. Wrap long prose at natural sentence boundaries when a single source line becomes difficult to scan; do not hard-break a sentence for visual wrapping.
- Separate distinct paragraphs with exactly one empty line. Do not insert multiple consecutive empty lines.
- Preserve line breaks where they are required by the content or Markdown syntax, such as in code blocks and tables.

## README and AI-Friendly Structure

- State the document's purpose and intended audience near the beginning.
- Organize instructions around clear tasks or topics, and put prerequisites before steps that depend on them.
- Use explicit names and paths for important files, entry points, and sources of truth. Link to detailed guidance rather than duplicating it.
- Keep READMEs useful to people first; use predictable headings, lists, and tables so AI assistants can also locate setup, workflow, and validation information.
- Do not add machine-only boilerplate or reformat unrelated content just to make a document more uniform.

## Heading Architecture

- Separate headings from surrounding content with one empty line; a heading at the start of a document needs no preceding blank line.
- Do not end headings with periods, colons, or semicolons.
- Do not skip heading levels, such as moving directly from a level-one heading to a level-three heading.

## Lists and Bullet Points

- Do not insert empty lines between items in a tight list unless the items contain multiple paragraphs.
- Use hyphens for unordered list markers consistently.
- End complete-sentence list items with a period; omit the period for short fragments or keyword phrases.

## Code Blocks and Inline Code

- Include a language identifier on every fenced code block, such as `json` or `typescript`.
- When a code block references a file, add its path as `title="path-of-file"` after the language identifier, for example: ` ```typescript title="src/example.ts" `.
- Use inline code for file paths, variable names, and terminal commands, not for general text emphasis. Use bold for UI labels and actions.

## Verification

Review changed Markdown for paragraph readability, heading spacing and hierarchy, consistent list markers and punctuation, language identifiers on fenced code blocks, and titles on code blocks that reference files.