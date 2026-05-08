# xlsx_move_comments_to_inside_cells

A small script that takes an `.xlsx` file and rewrites it so that every cell
comment (both legacy comments and modern *threaded* comments) is appended into
the cell's own text content.

## The problem

Modern Excel and Google Sheets store comments as **threaded comments**, in a
separate part of the `.xlsx` archive (`xl/threadedComments/`). Several xlsx
viewers — most notably the one bundled with Nextcloud when rendering for smartphones — do not render
threaded comments at all, so the information is silently invisible when you
open the file there. Legacy comments are usually rendered, but as floating
popups that are easy to miss and don't survive copy/paste well.

This script flattens both kinds of comments directly into the cell value
(prefixed with `[comment]`), enables wrap-text, and adjusts column widths and
row heights so the result is readable. The original file is left untouched;
output is written next to it as `<name>.comments_inlined.xlsx`.

## Usage

The script is a [uv](https://github.com/astral-sh/uv) self-contained script
(its only dependency is `openpyxl`):

```
./xlsx_move_comments_to_inside_cells.py input.xlsx [output.xlsx]
```

Or with plain Python after `pip install openpyxl`:

```
python xlsx_move_comments_to_inside_cells.py input.xlsx [output.xlsx]
```

## License

AGPL v3. See [LICENSE](LICENSE).

## Credits

Written with [Claude Code](https://claude.com/claude-code).
