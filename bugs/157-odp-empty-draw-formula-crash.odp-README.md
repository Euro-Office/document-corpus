# x2t segfaults on ODP custom shape with empty draw:formula

Issue: https://github.com/Euro-Office/core/issues/157

Custom shape with `<draw:equation draw:name="f0" draw:formula=""/>` crashes x2t (SIGSEGV) on ODP import.

- Expected: file opens, shape renders as a rectangle.
- Actual: "An error has occurred while opening the file".

Changing the formula to `draw:formula="0"` makes the file open.
