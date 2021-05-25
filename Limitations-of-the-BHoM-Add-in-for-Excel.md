### Undo stack

The undo stack is cleared when

- a formula is created with the global menu or the ribbon (Already registered BHoM formulas created with Excel intellisense are fine)
- an error is recorded and displayed in the cell

So users are only able to undo their changes up to the last occurrence of one of those.

This problem is not due to Excel DNA and is part of Excel: when a macro is ran, the undo stack is cleared since macros can make large scale changes to multiple spreadsheets so an undo there would be a bit complicated.

