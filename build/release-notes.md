## DocuA11y 1.0.19

**Much better math reading**

- Auto tag now finds each displayed formula as one Math block, including its equation number, instead of splitting it into paragraphs or a table.
- The first guess reads the formula's layout from the PDF itself: fractions, square roots, powers and subscripts, limits under sums and integrals, tall braces and brackets, matrices, cases and formulas over several lines.
- The Math block preview shows the guess before you open the editor.
- The formula window fits on smaller screens.
- Screen reader text for formulas over several lines now reads each line in turn, then the equation number.
- Tagged PDF export adds missing character mappings to fonts, which is common in LaTeX papers, so every symbol can be read out.
