/**
 * NAME: enums_tables.js
 * DESC: Enums for table demos
 */

const TABLE_AUTO_PAGE_TEST = `
-- Slide 1: Introduction and Overview --
--------------------------------------------------
1. Welcome to the auto-paging table reproduction test.
2. This file is meant to trigger the "needs repair" bug.
3.    * Note: Ensure trailing spaces are preserved.
4.  - Line with a dash bullet and extra spaces at end.
5. Here is a sample line with a tab indent:		Indented info.
6. Data point: Value1   (with extra spaces)
7. Data point:	Value2	  (with tab indentation)
8. Multiple spaces are included in this line:      many spaces.
9. Here's a note: Remember to check all bullet levels.
10.	• A bullet using a tab and dot at the beginning.
11. Extra line with a mix of tabs	 and multiple spaces.
12. End-of-line spaces are critical here.
13. Line with mixed formatting:	- Indented dash bullet.
14. A very detailed point:
	    * Sub-point with tab indent and extra space at the end.
15. This line ends with spaces and a tab:
16. A simple sentence with irregular spacing.
17. Testing line-break handling:
This is a new line immediately after.
18. Lines that use "quotes" can be tricky.
19. Trailing spaces:
20.   * Another bullet with excessive indent and spacing.
`;

module.exports = {
  TABLE_AUTO_PAGE_TEST,
};
