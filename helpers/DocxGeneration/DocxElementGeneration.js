const {
  TableRow,
  TableCell,
  Paragraph,
  TextRun,
  Table,
  WidthType,
  AlignmentType,
  ImageRun,
  ExternalHyperlink,
  HeightRule,
  PageBreak,
  HorizontalPositionAlign,
  VerticalPositionAlign,
  HorizontalPositionRelativeFrom,
  VerticalPositionRelativeFrom,
  HeadingLevel,
} = require("docx");

const fs = require("fs");
const { compileKeyObject } = require("../KeyObjectFormat");

const defaultStyles = {
  pageMargin: {
    top: "2in",
    bottom: "1in",
    left: "1.5in",
    right: "1in",
  },
  secondaryColor: "#76A1D5",
  textColor: "#555555",
  primaryTextColor: "#000000",
  highlightColor: "#E03B3B",
  defaultFontFamily: "Arial", // Default fallback, should be overridden by fontSettings
  defaultFontSize: 8,
  defaultTitleFontSize: 10,
};

// Helper to get the effective font family
const getFont = (specificFont, fontSettings) => {
  return (
    specificFont || fontSettings?.fontFamily || defaultStyles.defaultFontFamily
  );
};

const baseIndent = 360;
// const spacingAfter = 200
// const headingSpacingAfter = spacingAfter * 1.5
// const spacingLine = 1.5 * 240
// const tableRowHeight = spacingAfter + 240

function textElement(
  text = "",
  color = "",
  fontSize = 0,
  bold = false,
  italics = false,
  underline = false,
  strikethrough = false,
  fontFamily = "",
  fontSettings = null
) {
  return new TextRun({
    text: text,
    font: getFont(fontFamily, fontSettings),
    size: (fontSize === 0 ? defaultStyles.defaultFontSize : fontSize) * 2,
    color: color === "" ? defaultStyles.textColor : color,
    bold: bold,
    italics: italics,
    underline: underline,
    strike: strikethrough,
  });
}

function borderStyle(none = true) {
  return none
    ? {
        top: { size: 0, color: "FFFFFF" },
        bottom: { size: 0, color: "FFFFFF" },
        left: { size: 0, color: "FFFFFF" },
        right: { size: 0, color: "FFFFFF" },
        insideHorizontal: { size: 0, color: "FFFFFF" },
        insideVertical: { size: 0, color: "FFFFFF" },
      }
    : {
        top: { size: 6, color: "#DDDDDD", style: "single" },
        bottom: { size: 6, color: "#DDDDDD", style: "single" },
        left: { size: 6, color: "#DDDDDD", style: "single" },
        right: { size: 6, color: "#DDDDDD", style: "single" },
        insideHorizontal: {
          size: 6,
          color: "#DDDDDD",
          style: "single",
        },
        insideVertical: {
          size: 6,
          color: "#DDDDDD",
          style: "single",
        },
      };
}

function imageElement(
  data,
  width = 820,
  height = 1122.24,
  type = "png",
  horizontalAlign = "left",
  horizontalRelative = "page",
  verticalAlign = "top",
  verticalRelative = "page",
  behindDocument = true
) {
  return {
    type: type,
    data: data,
    floating: {
      horizontalPosition: {
        relative: horizontalRelative,
        align: horizontalAlign,
      },
      verticalPosition: {
        relative: verticalRelative,
        align: verticalAlign,
      },
      behindDocument: behindDocument,
    },
    transformation: {
      width: width,
      height: height,
    },
  };
}

function headingElement(
  title,
  description,
  child,
  titleAlignment,
  level,
  spacing,
  titleProps = {},
  usableWidth = 8300,
  fontSettings = null
) {
  // Extract title properties with defaults
  const fontSize =
    titleProps.FontSize ||
    (!child
      ? defaultStyles.defaultTitleFontSize
      : defaultStyles.defaultFontSize);
  const fontWeight = titleProps.FontWeight || "bold";
  const fontStyle = titleProps.FontStyle; // 'italic' or undefined
  const fontFamily = getFont(titleProps.FontFamily, fontSettings);
  const color = titleProps.Color
    ? titleProps.Color.replace("#", "")
    : defaultStyles.primaryTextColor;
  const backgroundColor = titleProps.BackgroundColor
    ? titleProps.BackgroundColor.replace("#", "")
    : undefined;
  const icon = titleProps.Icon;
  const underline = titleProps.Underline;
  const headingProps = {
    heading:
      level === 1
        ? HeadingLevel.HEADING_1
        : level === 2
        ? HeadingLevel.HEADING_2
        : level === 3
        ? HeadingLevel.HEADING_3
        : level === 4
        ? HeadingLevel.HEADING_4
        : level === 5
        ? HeadingLevel.HEADING_5
        : level === 6
        ? HeadingLevel.HEADING_6
        : HeadingLevel.HEADING_1,
  };

  // Determine alignment - titleProps.Alignment takes precedence over titleAlignment parameter
  let alignment = AlignmentType.BOTH;
  const alignmentValue = titleProps.Alignment || titleAlignment;
  if (alignmentValue === "center") alignment = AlignmentType.CENTER;
  else if (alignmentValue === "left") alignment = AlignmentType.LEFT;
  else if (alignmentValue === "right") alignment = AlignmentType.RIGHT;

  // Build border for underline if specified - will be rendered as separate paragraph
  let underlineParagraph = null;

  if (underline) {
    const underlineColor = underline.Color
      ? underline.Color.replace("#", "")
      : "000000";
    const underlineWidth = underline.Width || 1;
    const underlineStyle = underline.Style || "single";
    const underlineLength = underline.Length || 100;

    // Calculate right indent based on underline length percentage
    const underlineRightIndent =
      underlineLength < 100
        ? usableWidth - (usableWidth * underlineLength) / 100
        : 0;

    underlineParagraph = new Paragraph({
      border: {
        top: {
          color: underlineColor,
          space: 1,
          style: underlineStyle,
          size: underlineWidth * 6,
        },
      },
      indent: {
        left: level > 1 ? ((level - 1) * baseIndent) / 2 : 0,
        right: underlineRightIndent,
      },
    });
  }

  const shading = backgroundColor ? { fill: backgroundColor } : undefined;
  const padding = backgroundColor ? 100 : 0; // Padding for background

  // Build title element
  let titleElement;

  if (title && icon && icon.Key) {
    // Use table for perfect vertical alignment with icon
    try {
      const iconData = fs.readFileSync(
        `public/images/${icon.Key}/title_icon.png`
      );
      const iconSize = Math.round(fontSize * 2);

      const cells = [];

      // Icon cell (before position)
      if (icon.Position === "before") {
        cells.push(
          new TableCell({
            width: { size: iconSize + 400, type: WidthType.DXA },
            children: [
              new Paragraph({
                children: [
                  new ImageRun({
                    type: "png",
                    data: iconData,
                    transformation: {
                      width: iconSize,
                      height: iconSize,
                    },
                  }),
                ],
                alignment: AlignmentType.LEFT,
              }),
            ],
            verticalAlign: "center",
            borders: {
              top: { style: "none", size: 0 },
              bottom: { style: "none", size: 0 },
              left: { style: "none", size: 0 },
              right: { style: "none", size: 0 },
            },
            margins: { top: padding, bottom: padding, left: 150, right: 50 },
            ...(shading && { shading }),
          })
        );
      }

      // Text cell
      cells.push(
        new TableCell({
          width: {
            size: usableWidth - (icon ? iconSize + 400 : 0),
            type: WidthType.DXA,
          },
          children: [
            new Paragraph({
              ...headingProps,
              children: [
                new TextRun({
                  text: title,
                  font: fontFamily,
                  size: fontSize * 2,
                  color: color,
                  bold: fontWeight === "bold",
                  italics: fontStyle === "italic",
                }),
              ],
              alignment: alignment,
            }),
          ],
          verticalAlign: "center",
          borders: {
            top: { style: "none", size: 0 },
            bottom: { style: "none", size: 0 },
            left: { style: "none", size: 0 },
            right: { style: "none", size: 0 },
          },
          margins: {
            top: padding,
            bottom: padding,
            left: icon && icon.Position === "before" ? 0 : 150,
            right: 150,
          },
          ...(shading && { shading }),
        })
      );

      // Icon cell (after position)
      if (icon.Position === "after") {
        cells.push(
          new TableCell({
            width: { size: iconSize + 400, type: WidthType.DXA },
            children: [
              new Paragraph({
                children: [
                  new ImageRun({
                    type: "png",
                    data: iconData,
                    transformation: {
                      width: iconSize,
                      height: iconSize,
                    },
                  }),
                ],
                alignment: AlignmentType.RIGHT,
              }),
            ],
            verticalAlign: "center",
            borders: {
              top: { style: "none", size: 0 },
              bottom: { style: "none", size: 0 },
              left: { style: "none", size: 0 },
              right: { style: "none", size: 0 },
            },
            margins: { top: padding, bottom: padding, left: 50, right: 150 },
            ...(shading && { shading }),
          })
        );
      }

      titleElement = new Table({
        rows: [new TableRow({ children: cells })],
        width: { size: usableWidth, type: WidthType.DXA },
        columnWidths: cells.map((cell) => cell.options.width.size), // Critical for Google Docs
        borders: {
          top: { style: "none", size: 0 },
          bottom: { style: "none", size: 0 },
          left: { style: "none", size: 0 },
          right: { style: "none", size: 0 },
          insideHorizontal: { style: "none", size: 0 },
          insideVertical: { style: "none", size: 0 },
        },
        indent: {
          size: level > 1 ? ((level - 1) * baseIndent) / 2 : 0,
          type: WidthType.DXA,
        },
      });
    } catch (err) {
      console.error(`Failed to load icon from ${icon.Url}:`, err);
      // Fallback to text-only paragraph
      titleElement = new Paragraph({
        ...headingProps,
        children: [
          new TextRun({
            text: title,
            font: fontFamily,
            size: fontSize * 2,
            color: color,
            bold: fontWeight === "bold",
            italics: fontStyle === "italic",
          }),
        ],
        alignment: alignment,
        keepNext: true,
        spacing: {
          line: spacing.line,
          before: padding,
          after: padding,
        },
        indent: {
          left:
            (level > 1 ? ((level - 1) * baseIndent) / 2 : 0) +
            (backgroundColor ? 150 : 0),
          right: backgroundColor ? 150 : 0,
        },
        ...(shading && { shading }),
      });
    }
  } else {
    // No icon - simple paragraph
    titleElement =
      title &&
      new Paragraph({
        ...headingProps,
        children: [
          new TextRun({
            text: title,
            font: fontFamily,
            size: fontSize * 2,
            color: color,
            bold: fontWeight === "bold",
            italics: fontStyle === "italic",
          }),
        ],
        alignment: alignment,
        keepNext: true,
        spacing: {
          line: spacing.line,
          before: padding,
          after: padding,
        },
        indent: {
          left:
            (level > 1 ? ((level - 1) * baseIndent) / 2 : 0) +
            (backgroundColor ? 150 : 0),
          right: backgroundColor ? 150 : 0,
        },
        ...(shading && { shading }),
      });
  }

  return {
    height: 0,
    element: [
      titleElement,
      underlineParagraph && underlineParagraph,
      !underlineParagraph &&
        new Paragraph({
          spacing: {
            after: 0,
          },
        }),
      description &&
        new Paragraph({
          children: [
            textElement(
              description,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          spacing: {
            line: spacing.line,
            after: spacing.headingAfter,
          },
          alignment: AlignmentType.JUSTIFIED,
          indent: { left: level > 1 ? ((level - 1) * baseIndent) / 2 : 0 },
        }),
    ].filter(Boolean), // Remove null/undefined values
  };
}

function tableCoverPageElement(data, spacing, fontSettings = null) {
  const rows = [];
  const globalFont = getFont(null, fontSettings);
  Object.keys(data).map((key, index) => {
    rows.push(
      new TableRow({
        children: [
          new TableCell({
            width: {
              size: 3000,
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: key,
                    color: "#555555",
                    size: 28,
                    font: globalFont,
                  }),
                ],
                spacing: { line: spacing.line },
              }),
            ],
          }),
          new TableCell({
            width: {
              size: 3505,
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: data[key],
                    color: "#76A1D5",
                    size: 28,
                    bold: true,
                    font: globalFont,
                  }),
                ],
                spacing: { line: spacing.line },
              }),
            ],
          }),
        ],
      })
    );
  });

  // Create a table with no borders
  return new Table({
    columnWidths: [3000, 3505],
    rows: rows,
    width: {
      size: 100,
      type: "auto",
    },
    borders: {
      top: { size: 0, color: "FFFFFF" },
      bottom: { size: 0, color: "FFFFFF" },
      left: { size: 0, color: "FFFFFF" },
      right: { size: 0, color: "FFFFFF" },
      insideHorizontal: { size: 0, color: "FFFFFF" },
      insideVertical: { size: 0, color: "FFFFFF" },
    },
    alignment: "center",
    margins: { left: 500 },
  });
}

function longListElement(data, level, spacing, fontSettings = null) {
  const list = [];
  let height = 0;
  data.map((item) => {
    if (typeof item === "object") {
      let row = [
        textElement(
          "• ",
          defaultStyles.textColor,
          defaultStyles.defaultFontSize,
          true,
          false,
          false,
          false,
          "",
          fontSettings
        ),
      ];
      item.map((item) => {
        switch (item.Style) {
          case "strikethrough":
            row.push(
              textElement(
                item.Text,
                defaultStyles.textColor,
                defaultStyles.defaultFontSize,
                false,
                false,
                false,
                true,
                "",
                fontSettings
              )
            );
            break;
          case "underline":
            row.push(
              textElement(
                item.Text,
                defaultStyles.textColor,
                defaultStyles.defaultFontSize,
                false,
                false,
                true,
                false,
                "",
                fontSettings
              )
            );
            break;
          default:
            row.push(
              textElement(
                item.Text,
                defaultStyles.textColor,
                defaultStyles.defaultFontSize,
                false,
                false,
                false,
                false,
                "",
                fontSettings
              )
            );
            break;
        }
      });
      list.push(
        new Paragraph({
          children: row,
          spacing: { line: spacing.line, after: spacing.after },
          alignment: AlignmentType.JUSTIFIED,
          indent: { left: level ? (level * baseIndent) / 2 : 0 },
        })
      );
    } else {
      list.push(
        new Paragraph({
          children: [
            textElement(
              "• ",
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              true,
              false,
              false,
              false,
              "",
              fontSettings
            ),
            textElement(
              item,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          spacing: { line: spacing.line, after: spacing.after },
          indent: { left: level ? (level * baseIndent) / 2 : 0 },
          alignment: AlignmentType.JUSTIFIED,
        })
      );
    }
  });
  return { height: height, element: list };
}

function shortListElement(data, numberOfColumns, spacing, fontSettings = null) {
  const rows = [];
  let index = 0;
  let row = data.slice(index, index + numberOfColumns);
  for (let i = 0; i < Math.ceil(data.length / numberOfColumns); i++) {
    const rowCells = [];
    row.map((item) =>
      rowCells.push(
        new TableCell({
          width: {
            size: 8300 / numberOfColumns,
            type: WidthType.DXA,
          },
          children: [
            new Paragraph({
              children: [
                textElement(
                  "•  ",
                  defaultStyles.primaryTextColor,
                  defaultStyles.defaultFontSize,
                  true,
                  false,
                  false,
                  false,
                  "",
                  fontSettings
                ),
                textElement(
                  item,
                  defaultStyles.primaryTextColor,
                  defaultStyles.defaultFontSize,
                  false,
                  false,
                  false,
                  false,
                  "",
                  fontSettings
                ),
              ],
              spacing: { line: spacing.line },
            }),
          ],
        })
      )
    );
    rows.push(
      new TableRow({
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
        children: rowCells,
      })
    );
    row = data.slice((i + 1) * numberOfColumns, (i + 2) * numberOfColumns);
  }

  // Create a table with no borders
  return {
    height: rows.length * spacing.line + spacing.after,
    element: [
      new Table({
        columnWidths: Array(numberOfColumns).fill(8300 / numberOfColumns),
        rows: rows,
        width: {
          size: 100,
          type: "auto",
        },
        borders: borderStyle(true),
      }),
    ],
  };
}

function tableElement(
  data,
  color,
  columnInfo,
  totalWidth,
  spacing,
  fontSettings = null
) {
  const rows = [];
  const globalFont = getFont(null, fontSettings);

  if (!columnInfo) {
    columnInfo = [];
    Object.keys(data[0]).forEach((key) => {
      columnInfo.push({ ColumnName: key });
    });
    let compiledKeyObject = compileKeyObject(data[0]);
    Object.keys(compiledKeyObject).forEach((key, index) => {
      columnInfo[index].DisplayName = key;
    });
  }

  const columnWidth = calculateColumnWidths(data, columnInfo, totalWidth);

  const height = calculateTableHeights(data, columnWidth, spacing);

  rows.push(
    new TableRow({
      height: {
        value: spacing.after + 240,
        size: 1.5 * 240,
        type: HeightRule.EXACTLY,
      },
      children: tableHeader(columnInfo, columnWidth, fontSettings),
    })
  );

  data.map((item, index) => {
    const row = [];
    row.push(
      new TableCell({
        width: {
          size: columnWidth[0],
          type: WidthType.DXA,
        },
        children: [
          new Paragraph({
            children: [
              new TextRun({
                text: `${index + 1}`,
                color: "#000000",
                size: 16,
                font: globalFont,
              }),
            ],
            spacing: { line: spacing.line },
          }),
        ],
      })
    );

    columnInfo.map((column, index) => {
      if (typeof item[`${column.ColumnName}`] !== "object")
        row.push(
          new TableCell({
            width: {
              size: columnWidth[index + 1],
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: item[`${column.ColumnName}`],
                    color: color && index === 0 ? "#0961CD" : "#555555",
                    size: 16,
                    font: globalFont,
                  }),
                ],
                spacing: { line: spacing.line },
              }),
            ],
          })
        );
      else {
        row.push(
          new TableCell({
            width: {
              size: columnWidth[index + 1],
              type: WidthType.DXA,
            },
            children: [
              ...longListElement(
                item[`${column.ColumnName}`],
                undefined,
                spacing,
                fontSettings
              ).element,
            ],
          })
        );
      }
    });

    rows.push(
      new TableRow({
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
        children: row,
      })
    );
  });
  // Create a table with no borders
  return {
    height: height,
    element: [
      new Table({
        columnWidths: columnWidth,
        rows: rows,
        width: {
          size: 100,
          type: "auto",
        },
        borders: borderStyle(false),
        margins: { top: 100, bottom: 100, left: 100, right: 100 },
      }),
    ],
  };
}

function tableHeader(columnInfo, width, fontSettings = null) {
  const row = [];

  row.push(
    new TableCell({
      width: {
        size: width[0],
        type: WidthType.DXA,
      },
      children: [
        new Paragraph({
          children: [
            textElement(
              "No. ",
              defaultStyles.primaryTextColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
        }),
      ],
      shading: {
        fill: "#E2EBF5",
      },
      verticalAlign: "center",
    })
  );
  columnInfo.map((column, index) => {
    row.push(
      new TableCell({
        width: {
          size: width[index + 1],
          type: WidthType.DXA,
        },
        children: [
          new Paragraph({
            children: [
              textElement(
                column["DisplayName"],
                defaultStyles.primaryTextColor,
                defaultStyles.defaultFontSize,
                false,
                false,
                false,
                false,
                "",
                fontSettings
              ),
            ],
            alignment: "center",
          }),
        ],
        shading: {
          fill: "#E2EBF5",
        },
        verticalAlign: "center",
      })
    );
  });
  return row;
}

function columnListElement(data, spacing, fontSettings = null) {
  const tables = [];

  let height = 0;

  data.map((item, index) => {
    const rows = [];
    rows.push(
      new TableRow({
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
        children: [
          new TableCell({
            width: {
              size: 3000,
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  textElement(
                    item.Name,
                    defaultStyles.primaryTextColor,
                    defaultStyles.defaultFontSize,
                    true,
                    false,
                    false,
                    false,
                    "",
                    fontSettings
                  ),
                ],
                spacing: { line: spacing.line },
              }),
            ],
            margins: {
              top: 100,
              bottom: 100,
              left: 100,
              right: 100,
            },
            shading: {
              fill: "#E2EBF5",
            },
            columnSpan: 2,
          }),
        ],
      })
    );
    Object.keys(item.Data).map((key, index) => {
      rows.push(
        new TableRow({
          height: {
            value: spacing.after + 240,
            size: 1.5 * 240,
            type: HeightRule.EXACTLY,
          },
          children: [
            new TableCell({
              width: {
                size: 3000,
                type: WidthType.DXA,
              },
              children: [
                new Paragraph({
                  children: [
                    textElement(
                      `• ${key}`,
                      defaultStyles.textColor,
                      defaultStyles.defaultFontSize,
                      false,
                      false,
                      false,
                      false,
                      "",
                      fontSettings
                    ),
                  ],
                  spacing: { line: spacing.line },
                }),
              ],
              margins: {
                top: 100,
                bottom: 100,
                left: 100,
                right: 100,
              },
            }),
            new TableCell({
              width: {
                size: 6000,
                type: WidthType.DXA,
              },
              children: [
                new Paragraph({
                  children: [
                    textElement(
                      item.Data[key],
                      defaultStyles.primaryTextColor,
                      defaultStyles.defaultFontSize,
                      true,
                      false,
                      false,
                      false,
                      "",
                      fontSettings
                    ),
                  ],
                  spacing: { line: spacing.line },
                }),
              ],
              margins: {
                top: 100,
                bottom: 100,
                left: 100,
                right: 100,
              },
            }),
          ],
        })
      );
    });

    height += rows.length * 1.5 * 240 + 300;

    tables.push(
      new Table({
        columnWidths: [3000, 6000],
        rows: rows,
        width: {
          size: 100,
          type: "auto",
        },
        borders: borderStyle(true),
      })
    );
  });
  // Create a table with no borders
  return { height: height, element: tables };
}

function paragraphElement(data, styles, level, spacing, fontSettings = null) {
  let paragraphs = [];
  let sentences = [];

  let eachParagraphHeight = [];

  let text = "";

  const globalFont = getFont(null, fontSettings);
  const paragraphDefaults = {
    Color: "#555555",
    Font: globalFont,
    FontSize: 8,
    Alignment: "both",
    Bullet: false,
    spaceAfter: spacing.after,
    Indent: "false",
  };

  let paragraphStyles = { ...paragraphDefaults };

  styles &&
    Object.keys(styles).map((key) => {
      paragraphStyles[key] = styles[key];
    });

  data.map((item) => {
    item.map((item) => {
      text += item.Text;

      sentences.push(
        new TextRun({
          text: item.Text,
          color: item.HighLight
            ? "#E03B3B"
            : item.Styles?.Color
            ? item.Styles.Color
            : paragraphStyles["Color"],
          font: item.Styles?.Font ? item.Styles.Font : paragraphStyles["Font"],
          size: item.Styles?.FontSize
            ? item.Styles.FontSize * 2
            : paragraphStyles["FontSize"] * 2,
          bold: item.Styles?.Bold,
          italics: item.Styles?.Italics,
          underline: item.Styles?.Underline,
          ...(item.Styles?.Fill && {
            shading: {
              fill: item.Styles.Fill,
              color: item.HighLight
                ? "#E03B3B"
                : item.Styles?.Color
                ? item.Styles.Color
                : paragraphStyles["Color"],
            },
          }),
        })
      );
    });
    paragraphs.push(
      new Paragraph({
        children: sentences,
        spacing: {
          line: spacing.line,
          // after: paragraphStyles["spaceAfter"],
        },
        alignment: paragraphStyles["Alignment"],
        bullet: paragraphStyles["Bullet"] && { level: 0 },
        ...(paragraphStyles["Fill"] && {
          shading: {
            fill: paragraphStyles["Fill"],
          },
        }),
        indent: {
          firstLine: paragraphStyles["Indent"] !== "false" ? "0.5in" : "0in",
          left: level ? (level * baseIndent) / 2 : 0,
        },
      })
    );
    sentences = [];
    eachParagraphHeight.push(
      calculateHeights(text, paragraphStyles["SpaceAfter"], spacing)
    );
    text = "";
  });

  return {
    height: eachParagraphHeight.reduce((a, b) => a + b, 0),
    eachParagraphHeight: eachParagraphHeight,
    element: paragraphs,
  };
}

function complexTableElement(data, spacing, fontSettings = null) {
  const rows = [];
  const globalFont = getFont(null, fontSettings);

  const columnWidth = [3 * 140];

  const width = (8300 - 3 * 140) / Object.keys(data.Data[0]).length;

  for (let i = 0; i < Object.keys(data.Data[0]).length; i++) {
    columnWidth.push(width);
  }

  const highestCellRow = [];

  rows.push(
    new TableRow({
      height: {
        value: spacing.after + 240,
        size: 1.5 * 240,
        type: HeightRule.EXACTLY,
      },
      children: tableHeader(data.ColumnInfoList, columnWidth, fontSettings),
    })
  );

  data.Data.forEach((row, index) => {
    const tableRow = [];
    tableRow.push(
      new TableCell({
        width: {
          size: columnWidth[0],
          type: WidthType.DXA,
        },
        children: [
          new Paragraph({
            children: [
              new TextRun({
                text: `${index + 1}`,
                color: "#000000",
                size: 16,
                font: globalFont,
              }),
            ],
            spacing: { line: spacing.line },
          }),
        ],
      })
    );

    let heightOfEachCell = [];

    Object.values(row).map((value, index) => {
      let tableCell = { height: 0, element: [] };

      switch (data.ColumnInfoList[index].Type) {
        case "highlight_paragraph":
          let elementParagraph = paragraphElement(
            value.Data ? value.Data : value,
            value.Styles && value.Styles,
            undefined,
            spacing,
            fontSettings
          );
          tableCell.height += elementParagraph.height;
          tableCell.element = [
            ...tableCell.element,
            ...elementParagraph.element,
          ];
          heightOfEachCell[index] =
            ((((elementParagraph.height - 300) / (1.5 * 240)) * 8300) /
              columnWidth[index + 1]) *
              (1.5 * 240) +
            300;
          break;
        case "multiple_components":
          let element = {};
          let heightOfMultipleComponents = 0;
          value.forEach((item) => {
            if (item.Type === "highlight_paragraph") {
              element = paragraphElement(
                item.Data,
                item.Styles,
                undefined,
                spacing,
                fontSettings
              );
              tableCell.height += element.height;
              tableCell.element = [...tableCell.element, ...element.element];
              heightOfMultipleComponents +=
                ((((element.height - 300) / (1.5 * 240)) * 8300) /
                  columnWidth[index + 1]) *
                  (1.5 * 240) +
                600;
            } else if (item.Type === "image") {
              element = imageType(item.Data);
              tableCell.height += element.height;
              tableCell.element.push(element.element);
              heightOfMultipleComponents += element.height + 300;
            } else if (item.Type === "hyperlink") {
              element = hyperLinkType(item.Data, spacing, fontSettings);
              tableCell.height += element.height;
              tableCell.element.push(element.element);
              heightOfMultipleComponents +=
                ((((element.height - 300) / (1.5 * 240)) * 8300) /
                  columnWidth[index + 1]) *
                  (1.5 * 240) +
                600;
            }
          });
          heightOfEachCell[index] = heightOfMultipleComponents;
          break;
        case "":
          let elementHeight = calculateHeights(value.Text, spacing);
          tableCell.height += elementHeight;
          tableCell.element.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: ` ${value.Text} `,
                  color: "#ff9966",
                  size: 16,
                  font: globalFont,
                }),
              ],
            })
          );
          heightOfEachCell[index] =
            ((((elementHeight - 300) / (1.5 * 240)) * 8300) /
              columnWidth[index + 1]) *
              (1.5 * 240) +
            300;
          break;
        default:
          break;
      }

      tableRow.push(
        new TableCell({
          width: {
            size: columnWidth[index + 1],
            type: WidthType.DXA,
          },
          children: tableCell.element ? [...tableCell.element] : [],
          verticalAlign: "center",
        })
      );
    });

    highestCellRow.push(Math.max(...heightOfEachCell));

    rows.push(
      new TableRow({
        children: tableRow,
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
      })
    );
  });

  return {
    height: highestCellRow.reduce((a, b) => a + b, 0),
    heightList: highestCellRow,
    element: [
      new Table({
        columnWidths: columnWidth,
        rows: rows,
        width: {
          size: 100,
          type: "auto",
        },
        borders: borderStyle(false),
        margins: { top: 100, bottom: 100, left: 100, right: 100 },
      }),
    ],
  };
}

function calculateTableV2ColumnWidths(columnInfoList, tableData, usableWidth) {
  // Check if any column has explicit Width specified
  const hasExplicitWidths = columnInfoList.some((col) => col.Width);

  if (hasExplicitWidths) {
    // Use explicit Width values from ColumnInfoList
    let totalPercentage = 0;
    const columnsWithoutWidth = [];

    // First pass: calculate widths for columns with explicit Width
    const columnWidths = columnInfoList.map((column, index) => {
      if (column.Width) {
        // Parse percentage value (e.g., "10%" -> 10)
        const percentage = parseFloat(column.Width.replace("%", ""));
        totalPercentage += percentage;
        return Math.floor((percentage / 100) * usableWidth);
      } else {
        columnsWithoutWidth.push(index);
        return 0; // Placeholder, will be calculated later
      }
    });

    // Distribute remaining width to columns without explicit Width
    if (columnsWithoutWidth.length > 0) {
      const remainingPercentage = 100 - totalPercentage;
      const remainingWidth = Math.floor(
        (remainingPercentage / 100) * usableWidth
      );
      const widthPerColumn = Math.floor(
        remainingWidth / columnsWithoutWidth.length
      );

      columnsWithoutWidth.forEach((index) => {
        columnWidths[index] = widthPerColumn;
      });
    }

    // Adjust widths to exactly match usableWidth
    const totalCalculated = columnWidths.reduce((sum, w) => sum + w, 0);
    const difference = usableWidth - totalCalculated;

    if (difference !== 0) {
      // Add difference to the widest column
      const maxIndex = columnWidths.indexOf(Math.max(...columnWidths));
      columnWidths[maxIndex] += difference;
    }

    return columnWidths;
  }

  // Fallback: Calculate widths based on content length
  const maxLengths = columnInfoList.map((column) => {
    let maxLen = (column.DisplayName || "").length;

    tableData.forEach((row) => {
      const value = row[column.ColumnName] || "";
      const valueText =
        typeof value === "object" ? JSON.stringify(value) : String(value);
      if (valueText.length > maxLen) {
        maxLen = valueText.length;
      }
    });

    return Math.max(maxLen, 5);
  });

  const totalLength = maxLengths.reduce((sum, len) => sum + len, 0);
  const paddingPerColumn = 200;
  const availableWidth = usableWidth - paddingPerColumn * columnInfoList.length;

  const columnWidths = maxLengths.map((len) => {
    const proportionalWidth = Math.floor((len / totalLength) * availableWidth);
    return Math.max(proportionalWidth + paddingPerColumn, 700);
  });

  const totalCalculated = columnWidths.reduce((sum, w) => sum + w, 0);
  const difference = usableWidth - totalCalculated;

  if (difference !== 0) {
    const maxIndex = columnWidths.indexOf(Math.max(...columnWidths));
    columnWidths[maxIndex] += difference;
  }

  return columnWidths;
}

function tableV2Element(
  data,
  spacing,
  usableWidth = 8300,
  fontSettings = null
) {
  const rows = [];
  const globalFont = getFont(null, fontSettings);
  let height = 0;

  const columnInfoList = data.ColumnInfoList || [];
  const tableData = data.Data || [];

  if (columnInfoList.length === 0 || tableData.length === 0) {
    return { height: 0, element: [] };
  }

  // Calculate column widths based on content
  const columnWidth = calculateTableV2ColumnWidths(
    columnInfoList,
    tableData,
    usableWidth
  );

  // Create header row using DisplayName from ColumnInfoList
  const headerCells = columnInfoList.map((column, index) => {
    return new TableCell({
      width: {
        size: columnWidth[index],
        type: WidthType.DXA,
      },
      children: [
        new Paragraph({
          children: [
            textElement(
              column.DisplayName || "",
              defaultStyles.primaryTextColor,
              defaultStyles.defaultFontSize,
              true, // bold for headers
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          alignment: "center",
        }),
      ],
      shading: {
        fill: "#E2EBF5",
      },
      verticalAlign: "center",
    });
  });

  rows.push(
    new TableRow({
      height: {
        value: spacing.after + 240,
        size: 1.5 * 240,
        type: HeightRule.EXACTLY,
      },
      children: headerCells,
    })
  );

  height += 1.5 * 240;

  // Create data rows using ColumnName as key to get values from each row
  tableData.forEach((rowData) => {
    const rowCells = columnInfoList.map((column, index) => {
      const value = rowData[column.ColumnName] || "";
      const valueText =
        typeof value === "object" ? JSON.stringify(value) : String(value);

      let textRun;

      switch (column.Type) {
        case "color_string":
          textRun = new TextRun({
            text: value?.Text || "",
            color: value?.Color || "#555555",
            size: 16,
            font: globalFont,
          });
          break;
        case "string":
        default:
          textRun = new TextRun({
            text: valueText,
            color: "#555555",
            size: 16,
            font: globalFont,
          });
          break;
      }

      return new TableCell({
        width: {
          size: columnWidth[index],
          type: WidthType.DXA,
        },
        children: [
          new Paragraph({
            children: [textRun],
            spacing: { line: spacing.line },
          }),
        ],
        margins: {
          top: 100,
          bottom: 100,
          left: 100,
          right: 100,
        },
        verticalAlign: "center",
      });
    });

    rows.push(
      new TableRow({
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
        children: rowCells,
      })
    );

    height += 1.5 * 240;
  });

  return {
    height: height,
    element: [
      new Table({
        columnWidths: columnWidth,
        rows: rows,
        width: {
          size: usableWidth,
          type: WidthType.DXA,
        },
        borders: borderStyle(false),
        margins: { top: 100, bottom: 100, left: 100, right: 100 },
      }),
    ],
  };
}

function imageType(data) {
  return {
    height: 500,
    element: new Paragraph({
      children: [
        new ImageRun({
          type: "png",
          data: fs.readFileSync("public/images/coffee_machine.png"),
          transformation: {
            width: 200,
            height: 200,
          },
        }),
      ],
      spacing: { line: 1.5 * 240, after: 300 },
    }),
  };
}

function hyperLinkType(data, spacing, fontSettings = null) {
  const globalFont = getFont(null, fontSettings);
  return {
    height: calculateHeights(data.Text, spacing),
    element: new Paragraph({
      children: [
        new ExternalHyperlink({
          children: [
            new TextRun({
              text: data.Text,
              style: "Hyperlink",
              color: "#555555",
              size: 16,
              font: globalFont,
            }),
          ],
          link: data.Url,
        }),
      ],
      spacing: { line: spacing.line, after: spacing.after },
    }),
  };
}

const calculateColumnWidths = (data, headers, totalWidth = 8300) => {
  const numWidth = 3 * 140;

  const longestCellPerColumn = headers.map((header) =>
    Math.max(
      header.DisplayName.length,
      ...data.map((row) =>
        row[header.ColumnName] ? row[header.ColumnName].toString().length : 0
      )
    )
  );

  const longestColumnIndex = longestCellPerColumn.indexOf(
    Math.max(...longestCellPerColumn)
  );

  let smallerColumnWidth = 0;
  headers.map((header, index) => {
    if (index !== longestColumnIndex) {
      smallerColumnWidth += header.DisplayName.length * 140;
    }
  });

  const extraWidth = totalWidth - numWidth - smallerColumnWidth;

  let columnWidths = headers.map((header, index) =>
    index === longestColumnIndex ? extraWidth : header.DisplayName.length * 140
  );

  if (columnWidths.find((x) => x < 0)) {
    const width = (8300 - numWidth) / headers.length;
    columnWidths = Array(headers.length).fill(width);
  }

  return [numWidth, ...columnWidths];
};

// Function to calculate number of lines and height dynamically in twips
const calculateHeights = (text, spacing) => {
  const numberOfLines =
    typeof text !== "object"
      ? Math.ceil((text.length * 80) / 8300)
      : text.length;

  return numberOfLines * 360 + 200; // Total height in twips
};

function calculateTableHeights(data, widths, spacing) {
  let tableLines = 1;
  data.map((item, index) => {
    const maxLine = Math.max(
      ...Object.values(item).map((value, index) =>
        Math.ceil(
          typeof value !== "object"
            ? (value.length * 80) / widths[index + 1]
            : (value.join().length * 80 * 1.5) / widths[index + 1]
        )
      )
    );
    tableLines += maxLine;
  });
  return tableLines * 1.5 * 300 + 300;
}

function twoColumnElement(data, spacing, fontSettings = null) {
  const rows = [];
  let mid = Math.ceil(data.length / 2);
  let row = [data[0], data[mid]];
  for (let i = 0; i < mid; i++) {
    const rowCells = [];
    row.map((item) =>
      rowCells.push(
        new TableCell({
          width: {
            size: 8300 / 2,
            type: WidthType.DXA,
          },
          children: [
            new Paragraph({
              children: [
                textElement(
                  item?.Key ? item?.Key + " " : "",
                  defaultStyles.primaryTextColor,
                  defaultStyles.defaultFontSize,
                  false,
                  false,
                  false,
                  false,
                  "",
                  fontSettings
                ),
                textElement(
                  item?.Value,
                  defaultStyles.primaryTextColor,
                  defaultStyles.defaultFontSize,
                  true,
                  false,
                  false,
                  false,
                  "",
                  fontSettings
                ),
              ],
              spacing: { line: spacing.line },
            }),
          ],
        })
      )
    );
    rows.push(
      new TableRow({
        children: rowCells,
        height: {
          value: spacing.after + 240,
          size: 1.5 * 240,
          type: HeightRule.EXACTLY,
        },
      })
    );
    row = [data[i + 1], data[mid + i + 1]];
  }

  // Create a table with no borders
  return {
    height: rows.length * spacing.line + spacing.after,
    element: [
      new Table({
        columnWidths: Array(2).fill(8300 / 2),
        rows: rows,
        width: {
          size: 100,
          type: "auto",
        },
        borders: borderStyle(true),
      }),
    ],
  };
}

function orderListElement(data, level, spacing, fontSettings = null) {
  const list = [];
  let height = 0;

  data.forEach((item) => {
    if (item.Title) {
      list.push(
        new Paragraph({
          children: [
            textElement(
              `${item.Title}`,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          spacing: { line: spacing.line, after: spacing.after },
          numbering: {
            reference: level === 0 ? "numbering-reference" : "alpha-reference",
            level: level || 0,
          },
        })
      );
    }

    if (item.Description) {
      list.push(
        new Paragraph({
          children: [
            textElement(
              item.Description,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          spacing: { line: spacing.line, after: spacing.after },
          indent: {
            left: (level + 1) * baseIndent,
          },
        })
      );
    }

    if (item.Type === "complex_data") {
      list.push(
        ...complexDataElement(
          item.Data,
          (level || 0) + 1,
          spacing,
          fontSettings
        ).element
      );
    }
  });

  return {
    height: height,
    element: list,
  };
}

function complexDataElement(data, level = 0, spacing, fontSettings = null) {
  const elements = [];
  let height = 0;

  data.forEach((section) => {
    let heading = headingElement(
      section.Title,
      section.Description,
      true,
      section.TitleAlignment,
      level + 1,
      spacing,
      {},
      8300,
      fontSettings
    );

    if (heading?.element) {
      elements.push(...heading.element);
    }

    if (section.Data) {
      let dataElement;
      switch (section.Type) {
        case "long_list":
          dataElement = longListElement(
            section.Data,
            level + 1,
            spacing,
            fontSettings
          );
          if (dataElement?.element) {
            elements.push(...dataElement.element);
          }
          break;

        case "order_list":
          dataElement = orderListElement(
            section.Data,
            section.Level,
            spacing,
            fontSettings
          );
          if (dataElement?.element) {
            elements.push(...dataElement.element);
          }
          break;

        default:
          if (Array.isArray(section.Data)) {
            dataElement = longListElement(
              section.Data,
              level + 1,
              spacing,
              fontSettings
            );
            if (dataElement?.element) {
              elements.push(...dataElement.element);
            }
          }
          break;
      }
    }
  });

  return {
    height: height,
    element: elements,
  };
}

async function figureLabelElement(data, spacing, fontSettings = null) {
  const elements = [];
  let height = 0;

  for (let index = 0; index < data.length; index++) {
    const item = data[index];

    try {
      // Add page break before (except for the first item)
      if (index > 0) {
        elements.push(
          new Paragraph({
            children: [new PageBreak()],
          })
        );
      }

      // Convert SVG to PNG using sharp (since docx only supports png, jpg, gif, bmp)
      const sharp = require("sharp");

      // Convert SVG string to buffer
      const svgBuffer = Buffer.from(item.SvgString, "utf-8");

      // Get original SVG dimensions
      const metadata = await sharp(svgBuffer).metadata();
      const originalWidth = metadata.width || 800;
      const originalHeight = metadata.height || 600;

      // Calculate dynamic dimensions based on page width
      // Page usable width is ~8300 twips, convert to pixels (~580px at standard DPI)
      // Use 70% of page width for images to look good
      const maxPageWidth = 550;
      const maxPageHeight = 400;

      // Calculate dimensions maintaining aspect ratio
      const aspectRatio = originalWidth / originalHeight;
      let imageWidth = originalWidth;
      let imageHeight = originalHeight;

      // Scale down if larger than max dimensions
      if (imageWidth > maxPageWidth) {
        imageWidth = maxPageWidth;
        imageHeight = imageWidth / aspectRatio;
      }

      if (imageHeight > maxPageHeight) {
        imageHeight = maxPageHeight;
        imageWidth = imageHeight * aspectRatio;
      }

      // Ensure minimum size for very small images
      const minSize = 200;
      if (imageWidth < minSize && imageHeight < minSize) {
        if (aspectRatio > 1) {
          imageWidth = minSize;
          imageHeight = imageWidth / aspectRatio;
        } else {
          imageHeight = minSize;
          imageWidth = imageHeight * aspectRatio;
        }
      }

      // Round to integers
      imageWidth = Math.round(imageWidth);
      imageHeight = Math.round(imageHeight);

      // Convert to PNG with calculated dimensions
      const pngBuffer = await sharp(svgBuffer)
        .png()
        .resize(imageWidth, imageHeight, {
          fit: "contain",
          background: { r: 255, g: 255, b: 255, alpha: 1 },
        })
        .toBuffer();

      const numberOfSpacerLines = 8;
      for (let i = 0; i < numberOfSpacerLines; i++) {
        elements.push(
          new Paragraph({
            children: [
              textElement(
                " ",
                defaultStyles.textColor,
                defaultStyles.defaultFontSize
              ),
            ],
            spacing: {
              line: spacing.line,
              after: 0,
            },
          })
        );
      }

      elements.push(
        new Paragraph({
          children: [
            new ImageRun({
              type: "png",
              data: pngBuffer,
              transformation: {
                width: imageWidth,
                height: imageHeight,
              },
            }),
          ],
          alignment: AlignmentType.CENTER,
          spacing: {
            line: spacing.line,
            after: 200, // Small space between image and label
          },
        })
      );

      height += imageHeight + 200;

      elements.push(
        new Paragraph({
          children: [
            textElement(
              item.FigureLabel,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false
            ),
          ],
          alignment: AlignmentType.CENTER,
          spacing: {
            line: spacing.line,
            after: spacing.after,
          },
        })
      );

      height += calculateHeights(item.FigureLabel, spacing);
    } catch (error) {
      console.error("Error processing figure:", error);

      if (index > 0) {
        elements.push(
          new Paragraph({
            children: [new PageBreak()],
          })
        );
      }

      const numberOfSpacerLines = 8;
      for (let i = 0; i < numberOfSpacerLines; i++) {
        elements.push(
          new Paragraph({
            children: [
              textElement(
                " ",
                defaultStyles.textColor,
                defaultStyles.defaultFontSize
              ),
            ],
            spacing: {
              line: spacing.line,
              after: 0,
            },
          })
        );
      }

      elements.push(
        new Paragraph({
          children: [
            textElement(
              `[Image error: ${item.FigureLabel}]`,
              defaultStyles.textColor,
              defaultStyles.defaultFontSize,
              false,
              false,
              false,
              false,
              "",
              fontSettings
            ),
          ],
          alignment: AlignmentType.CENTER,
          spacing: {
            line: spacing.line,
            after: spacing.after,
          },
        })
      );
    }
  }

  return {
    height: height,
    element: elements,
  };
}

function twoColumnListElement(
  data,
  spacing,
  usableWidth = 8300,
  fontSettings = null,
  props = {}
) {
  const rows = [];
  let height = 0;
  const globalFont = getFont(null, fontSettings);

  // Get list style from props (default to "bullet" for backward compatibility)
  const listStyle = props?.ListStyle || "bullet";

  // Define default styles
  const defaultKeyColor = "555555";
  const defaultValueColor = "000000";
  const defaultFontSize = 8;

  const keyColumnWidth = props?.KeyWidth
    ? (parseFloat(String(props.KeyWidth).replace("%", "")) * usableWidth) / 100
    : (25 / 100) * usableWidth;

  const valueColumnWidth = usableWidth - keyColumnWidth;

  data.forEach((item, index) => {
    // Get props for this item
    const keyProps = item.Props?.KeyProps || {};
    const valueProps = item.Props?.ValueProps || {};

    // Merge with defaults - use globalFont as fallback instead of hardcoded 'Roboto'
    const keyColor = keyProps.Color?.replace("#", "") || defaultKeyColor;
    const keyFontSize = keyProps.FontSize || defaultFontSize;
    const keyBold = keyProps.Bold || false;
    const keyItalics = keyProps.Italics || false;
    const keyFont = keyProps.Font || globalFont;

    const valueColor = valueProps.Color?.replace("#", "") || defaultValueColor;
    const valueFontSize = valueProps.FontSize || defaultFontSize;
    const valueBold = valueProps.Bold || false;
    const valueItalics = valueProps.Italics || false;
    const valueFont = valueProps.Font || globalFont;

    // Determine prefix based on listStyle
    let prefix = "";
    switch (listStyle) {
      case "bullet":
        prefix = "• ";
        break;
      case "numbering":
        prefix = `${index + 1}. `;
        break;
      case "none":
      default:
        prefix = "";
        break;
    }

    rows.push(
      new TableRow({
        children: [
          new TableCell({
            width: {
              size: keyColumnWidth,
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  textElement(
                    prefix + item.DisplayName + ":",
                    keyColor,
                    keyFontSize,
                    keyBold,
                    keyItalics,
                    false,
                    false,
                    keyFont
                  ),
                ],
                spacing: { line: spacing.line },
              }),
            ],
            margins: {
              top: 50,
              bottom: 50,
              left: 0,
              right: 100,
            },
          }),
          new TableCell({
            width: {
              size: valueColumnWidth,
              type: WidthType.DXA,
            },
            children: [
              new Paragraph({
                children: [
                  textElement(
                    item.Value,
                    valueColor,
                    valueFontSize,
                    valueBold,
                    valueItalics,
                    false,
                    false,
                    valueFont
                  ),
                ],
                spacing: { line: spacing.line },
              }),
            ],
            margins: {
              top: 50,
              bottom: 50,
              left: 100,
              right: 0,
            },
          }),
        ],
      })
    );

    height += 240;
  });

  return {
    height: height,
    element: [
      new Table({
        columnWidths: [keyColumnWidth, valueColumnWidth],
        rows: rows,
        width: {
          size: usableWidth,
          type: WidthType.DXA,
        },
        borders: borderStyle(true),
      }),
    ],
  };
}

function multipleSectionsElement(
  data,
  level = 0,
  spacing,
  usableWidth = 8300,
  fontSettings = null
) {
  const elements = [];

  // Data.Data is an array of sections, each section is an array of components
  const sections = data.Data || [];

  sections.forEach((section, sectionIndex) => {
    // Add spacing between sections (except for the first one)
    if (sectionIndex > 0) {
      elements.push(
        new Paragraph({
          children: [],
          spacing: { after: spacing.after },
        })
      );
    }

    // Each section is an array of components
    section.forEach((component) => {
      let componentElement;

      switch (component.Type) {
        case "paragraph":
          componentElement = paragraphElement(
            component.Data,
            component.Styles,
            level,
            spacing,
            fontSettings
          );
          if (componentElement?.element) {
            elements.push(...componentElement.element);
          }
          break;

        case "two_column_list":
          componentElement = twoColumnListElement(
            component.Data,
            spacing,
            usableWidth,
            fontSettings,
            component.Props
          );
          if (componentElement?.element) {
            elements.push(...componentElement.element);
          }
          break;

        // case "long_list":
        //   componentElement = longListElement(
        //     component.Data,
        //     level,
        //     spacing,
        //     fontSettings
        //   );
        //   if (componentElement?.element) {
        //     elements.push(...componentElement.element);
        //     height += componentElement.height || 0;
        //   }
        //   break;

        // case "order_list":
        //   componentElement = orderListElement(
        //     component.Data,
        //     component.Level || level,
        //     spacing,
        //     fontSettings
        //   );
        //   if (componentElement?.element) {
        //     elements.push(...componentElement.element);
        //     height += componentElement.height || 0;
        //   }
        //   break;

        // case "table_v2":
        //   componentElement = tableV2Element(
        //     component,
        //     spacing,
        //     usableWidth,
        //     fontSettings
        //   );
        //   if (componentElement?.element) {
        //     elements.push(...componentElement.element);
        //     height += componentElement.height || 0;
        //   }
        //   break;

        default:
          console.warn(
            `Unknown component type in multiple_sections: ${component.Type}`
          );
          break;
      }

      elements.push(
        new Paragraph({
          children: [],
          // spacing: { after: spacing.after },
        })
      );
    });
  });

  return {
    element: elements,
  };
}

function headerBannerElement(data, usableWidth, spacing, fontSettings = null) {
  const { Props, Logo, Content, BottomBar } = data;
  const globalFont = getFont(null, fontSettings);
  const backgroundColor = Props.BackgroundColor
    ? Props.BackgroundColor.replace("#", "")
    : "FFFFFF";
  const padding = Props.Padding || { Top: 0, Bottom: 0, Left: 0, Right: 0 };

  // Determine number of columns based on BottomBar content
  const bottomContent = BottomBar?.Content || [];
  const numColumns = bottomContent.length > 1 ? 2 : 1;
  const colWidth = Math.floor(usableWidth / numColumns);
  const columnWidths = Array(numColumns).fill(colWidth);

  const rows = [];

  // Main Content Cell
  const contentElements = [];

  // Add Logo
  if (Logo && Logo.Key) {
    try {
      const logoData = fs.readFileSync(`public/images/${Logo.Key}/logo.png`);
      contentElements.push(
        new Paragraph({
          children: [
            new ImageRun({
              data: logoData,
              transformation: {
                width: Logo.Width || 100,
                height: Logo.Height || 100,
              },
              type: "png",
            }),
          ],
          alignment:
            Logo.Alignment === "center"
              ? AlignmentType.CENTER
              : Logo.Alignment === "right"
              ? AlignmentType.RIGHT
              : AlignmentType.LEFT,
          spacing: { before: padding.Top, after: 200 }, // Add some space after logo
        })
      );
    } catch (err) {
      console.error(`Failed to load logo from ${Logo.Url}:`, err);
    }
  }

  // Add Text Content
  if (Content && Array.isArray(Content)) {
    Content.forEach((item) => {
      contentElements.push(
        new Paragraph({
          children: [
            new TextRun({
              text: item.Text,
              color: item.Props?.Color
                ? item.Props.Color.replace("#", "")
                : "000000",
              size: (item.Props?.FontSize || 12) * 2,
              bold: item.Props?.FontWeight === "bold",
              font: globalFont,
            }),
          ],
          alignment:
            item.Props?.Alignment === "center"
              ? AlignmentType.CENTER
              : item.Props?.Alignment === "right"
              ? AlignmentType.RIGHT
              : AlignmentType.LEFT,
          spacing: {
            before: 100,
            after: 100,
          },
        })
      );
    });
  }

  // Add padding at the bottom of the main content
  contentElements.push(
    new Paragraph({
      children: [],
      spacing: { after: padding.Bottom },
    })
  );

  rows.push(
    new TableRow({
      children: [
        new TableCell({
          children: contentElements,
          width: { size: usableWidth, type: WidthType.DXA },
          columnSpan: numColumns,
          shading: {
            fill: backgroundColor,
          },
          borders: {
            top: { style: "none", size: 0 },
            bottom: { style: "none", size: 0 },
            left: { style: "none", size: 0 },
            right: { style: "none", size: 0 },
          },
          margins: {
            left: padding.Left,
            right: padding.Right,
          },
        }),
      ],
    })
  );

  // Bottom Bar Row
  if (BottomBar) {
    const bottomBarColor = BottomBar.BackgroundColor
      ? BottomBar.BackgroundColor.replace("#", "")
      : "CCCCCC";

    const bottomCells = [];

    if (bottomContent.length > 0) {
      const leftItem = bottomContent[0];
      const rightItem = bottomContent.length > 1 ? bottomContent[1] : null;

      bottomCells.push(
        new TableCell({
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: leftItem.Text,
                  color: leftItem.Props?.Color
                    ? leftItem.Props.Color.replace("#", "")
                    : "000000",
                  size: 24, // 12pt
                  font: globalFont,
                }),
              ],
              alignment: AlignmentType.LEFT,
            }),
          ],
          width: { size: colWidth, type: WidthType.DXA },
          shading: { fill: bottomBarColor },
          verticalAlign: "center",
          borders: {
            top: { style: "none", size: 0 },
            bottom: { style: "none", size: 0 },
            left: { style: "none", size: 0 },
            right: { style: "none", size: 0 },
          },
          margins: { top: 100, bottom: 100, left: padding.Left },
        })
      );

      if (rightItem) {
        bottomCells.push(
          new TableCell({
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: rightItem.Text,
                    color: rightItem.Props?.Color
                      ? rightItem.Props.Color.replace("#", "")
                      : "000000",
                    size: 24, // 12pt
                    font: globalFont,
                  }),
                ],
                alignment: AlignmentType.RIGHT,
              }),
            ],
            width: { size: colWidth, type: WidthType.DXA },
            shading: { fill: bottomBarColor },
            verticalAlign: "center",
            borders: {
              top: { style: "none", size: 0 },
              bottom: { style: "none", size: 0 },
              left: { style: "none", size: 0 },
              right: { style: "none", size: 0 },
            },
            margins: { top: 100, bottom: 100, right: padding.Right },
          })
        );
      }
    }

    rows.push(
      new TableRow({
        children: bottomCells,
      })
    );
  }

  return {
    height: 0,
    element: [
      new Table({
        rows: rows,
        width: {
          size: usableWidth,
          type: WidthType.DXA,
        },
        columnWidths: columnWidths,
        borders: {
          top: { style: "none", size: 0 },
          bottom: { style: "none", size: 0 },
          left: { style: "none", size: 0 },
          right: { style: "none", size: 0 },
          insideHorizontal: { style: "none", size: 0 },
          insideVertical: { style: "none", size: 0 },
        },
      }),
    ],
  };
}

module.exports = {
  imageElement,
  headingElement,
  tableCoverPageElement,
  longListElement,
  shortListElement,
  tableElement,
  columnListElement,
  paragraphElement,
  calculateHeights,
  calculateColumnWidths,
  calculateTableHeights,
  complexTableElement,
  twoColumnElement,
  orderListElement,
  complexDataElement,
  figureLabelElement,
  twoColumnListElement,
  headerBannerElement,
  tableV2Element,
  multipleSectionsElement,
};
