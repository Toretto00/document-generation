const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  SectionType,
  PageNumber,
  NumberFormat,
  AlignmentType,
  Footer,
  Header,
  PageBreak,
  PageOrientation,
  TableRow,
  TableCell,
  Table,
  WidthType,
  HeightRule,
  TabStopType,
  BorderStyle,
} = require("docx");
const fs = require("fs");
const path = require("path");

const {
  imageElement,
  headingElement,
  tableCoverPageElement,
  longListElement,
  shortListElement,
  tableElement,
  columnListElement,
  paragraphElement,
  complexTableElement,
  twoColumnElement,
  orderListElement,
  figureLabelElement,
  twoColumnListElement,
  headerBannerElement,
  tableV2Element,
  multipleSectionsElement,
} = require("./DocxElementGeneration");

const { compileKeyObject } = require("../KeyObjectFormat");
const { getUniqueFileName } = require("../FileNameFormat");
const { pluralize } = require("../Pluralize");

const PAGE_SIZES = {
  A4: { width: 11906, height: 16838 },
  A3: { width: 16838, height: 23811 },
  A5: { width: 8391, height: 11906 },
  LETTER: { width: 12240, height: 15840 },
  LEGAL: { width: 12240, height: 20160 },
  TABLOID: { width: 15840, height: 24480 },
  EXECUTIVE: { width: 10440, height: 15120 },
  B4: { width: 10368, height: 14688 },
  B5: { width: 7296, height: 10368 },
};

const defaultStyles = {
  pageMargin: {
    top: "2in",
    bottom: "1in",
    left: "1.5in",
    right: "1in",
  },
  pageSize: {
    orientation: PageOrientation.PORTRAIT,
    ...PAGE_SIZES.A4, // Default to A4
  },
  secondaryColor: "#76A1D5",
  textColor: "#555555",
  primaryTextColor: "#000000",
  fontFamily: "Arial",
  defaultFontSize: 12,
  defaultTitleFontSize: 14,
  spacing: {
    after: 200,
    headingAfter: 200, // 200 * 1.5
    line: 360, // 1.5 * 240
  },
};

function formatMargin(margin, hasBackgroundImage) {
  if (!margin) return null;

  const marginMap = {
    Top: "top",
    Bottom: "bottom",
    Left: "left",
    Right: "right",
  };

  let formattedMargin = {};

  Object.entries(margin).forEach(([key, value]) => {
    if (marginMap[key]) {
      if (key === "Top" && hasBackgroundImage) {
        formattedMargin[marginMap[key]] = `${value}in`;
      } else {
        formattedMargin[marginMap[key]] = `${value}in`;
      }
    }
  });

  return formattedMargin;
}

function formatPageSize(templateSize, pageOrientation) {
  if (!templateSize) return defaultStyles.pageSize;

  const size = templateSize.toUpperCase();
  return {
    orientation:
      pageOrientation === "LANDSCAPE"
        ? PageOrientation.LANDSCAPE
        : PageOrientation.PORTRAIT,
    ...(PAGE_SIZES[size] || PAGE_SIZES.A4),
  };
}

// convert in to dxa
const toDxa = (val) => {
  if (typeof val === "string" && val.endsWith("in")) {
    return parseFloat(val) * 1440;
  }
  return val;
};

async function generateDocx(
  fileName,
  data,
  pageSettings = {},
  isDraftResult = false
) {
  try {
    let { Sections, CoverPage, ...coverPage } = data;

    const spacingSettings = {
      ...defaultStyles.spacing,
      ...(pageSettings.spacing && {
        after:
          typeof pageSettings.spacing.after === "number"
            ? pageSettings.spacing.after
            : defaultStyles.spacing.after,
        headingAfter:
          typeof pageSettings.spacing.headingAfter === "number"
            ? pageSettings.spacing.headingAfter
            : defaultStyles.spacing.headingAfter,
        line:
          typeof pageSettings.spacing.line === "number"
            ? pageSettings.spacing.line
            : defaultStyles.spacing.line,
      }),
    };

    let coverImage = null;
    let contentImage = null;

    if (pageSettings.coverBackgroundImgKey) {
      coverImage = fs.readFileSync(
        `public/images/${pageSettings.coverBackgroundImgKey}/cover_background_img.png`
      );
    }

    if (pageSettings.backgroundImage) {
      if (pageSettings.bodyBackgroundImgKey) {
        contentImage = fs.readFileSync(
          `public/images/${pageSettings.bodyBackgroundImgKey}/body_background_img.png`
        );
      }
    }

    const formattedMargin = formatMargin(
      pageSettings.pageMargin,
      pageSettings.backgroundImage
    );

    const customMargin = {
      ...defaultStyles.pageMargin,
      ...(formattedMargin || {}),
    };

    const pageSize = formatPageSize(
      pageSettings.templateSize,
      pageSettings.pageOrientation
    );

    // Create fontSettings object to propagate global font to all element functions
    const fontSettings = {
      fontFamily: pageSettings.fontFamily || defaultStyles.fontFamily,
    };

    // Generate sections asynchronously
    const sections = [];
    if (CoverPage && CoverPage.length > 0 && pageSettings.coverPage !== false) {
      sections.push(
        coverPageGeneration(
          CoverPage,
          coverImage,
          customMargin,
          pageSize,
          spacingSettings,
          fontSettings
        )
      );
    }
    sections.push(
      await contentPageGeneration(
        Sections,
        contentImage,
        pageSettings.backgroundImage,
        customMargin,
        pageSize,
        isDraftResult,
        spacingSettings,
        pageSettings,
        fontSettings
      )
    );

    const globalFont = fontSettings.fontFamily;

    const doc = new Document({
      styles: {
        default: {
          document: {
            run: {
              font: globalFont,
            },
          },
        },
        paragraphStyles: [
          {
            id: "Normal",
            name: "Normal",
            basedOn: "Normal",
            next: "Normal",
            run: {
              font: globalFont,
            },
          },
        ],
      },
      numbering: {
        config: [
          {
            reference: "numbering-reference",
            levels: [
              {
                level: 0,
                format: "decimal",
                text: "%1.",
                alignment: AlignmentType.START,
                style: {
                  paragraph: {
                    indent: { left: 360, hanging: 360 },
                  },
                  run: {
                    size: 16,
                    font: globalFont,
                    color: defaultStyles.primaryTextColor,
                  },
                },
              },
            ],
          },
          {
            reference: "alpha-reference",
            levels: [
              {
                level: 1,
                format: "lowerLetter",
                text: "%2.",
                alignment: AlignmentType.START,
                style: {
                  paragraph: {
                    indent: { left: 720, hanging: 360 },
                  },
                  run: {
                    size: 16,
                    font: globalFont,
                    color: defaultStyles.primaryTextColor,
                  },
                },
              },
            ],
          },
        ],
      },
      sections: sections,
    });

    fileName = getUniqueFileName("public/files/DOCX", `${fileName}.docx`);

    const filePath = path.join("public", "files", "DOCX", fileName);

    const buffer = await Packer.toBuffer(doc);

    fs.writeFileSync(filePath, buffer);

    return {
      ResponseCode: 1000,
      ResponseMessage: "DOCX Generated successfully!",
      Results: filePath,
    };
  } catch (e) {
    console.error(e);
    return {
      ResponseCode: 2054,
      ResponseMessage: "DOCX Generated failed. Please try again!",
    };
  }
}

function coverPageGeneration(
  coverPage,
  coverImage,
  customMargin,
  pageSize,
  spacingSettings,
  fontSettings = null
) {
  const globalFont = fontSettings?.fontFamily || "Arial";
  const margin = {
    top: toDxa(customMargin.top),
    bottom: toDxa(customMargin.bottom),
    left: toDxa(customMargin.left),
    right: toDxa(customMargin.right),
  };

  const usableWidth = pageSize.width - margin.left - margin.right;
  const usableHeight = pageSize.height - margin.top - margin.bottom - 400;

  // Convert DXA → px estimate (/15)
  let imgWidth = pageSize.width / 15;
  let imgHeight = pageSize.height / 15;

  if (pageSize.orientation === PageOrientation.LANDSCAPE) {
    const temp = imgWidth;
    imgWidth = imgHeight;
    imgHeight = temp;
  }

  // Create 9-zone structure
  const zones = {
    "top-left": [],
    "top-center": [],
    "top-right": [],
    "center-left": [],
    "center-center": [],
    "center-right": [],
    "bottom-left": [],
    "bottom-center": [],
    "bottom-right": [],
  };

  // Map coverPage sections to zones based on Position
  coverPage.forEach((section) => {
    const { Position } = section.Props;
    const vertical = Position.Vertical || "center"; // top, center, bottom
    const horizontal = Position.Horizontal || "center"; // left, center, right
    const zoneKey = `${vertical}-${horizontal}`;

    // Add content to corresponding zone
    if (zones[zoneKey]) {
      zones[zoneKey].push(section);
    }
  });

  // Helper function to render content for each zone
  const renderZoneContent = (zoneSections, horizontalAlign) => {
    const content = [];
    let verticalAlign = null; // Track vertical alignment preference

    // Map horizontal alignment
    let alignType = AlignmentType.LEFT;
    if (horizontalAlign === "center") alignType = AlignmentType.CENTER;
    else if (horizontalAlign === "right") alignType = AlignmentType.RIGHT;

    zoneSections.forEach((section, sectionIndex) => {
      const { Props, Data } = section;
      const isLastSection = sectionIndex === zoneSections.length - 1;

      // Check for VerticalAlignment in Props
      if (Props.VerticalAlignment && !verticalAlign) {
        verticalAlign = Props.VerticalAlignment; // 'top', 'center', or 'bottom'
      }

      // Check for Divider and add line at top
      if (Props.Divider && Props.Divider.Position === "top") {
        // Use a single-cell table to create a divider with controlled width
        const dividerWidth = Math.floor(usableWidth * 0.5); // Half of usable width
        const dividerColor = Props.Divider.Color?.replace("#", "") || "000000";
        content.push(
          new Table({
            width: { size: dividerWidth, type: WidthType.DXA },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: dividerWidth, type: WidthType.DXA },
                    children: [new Paragraph({})],
                    borders: {
                      top: { style: BorderStyle.NONE },
                      bottom: {
                        style: BorderStyle.SINGLE,
                        size: 6,
                        color: dividerColor,
                      },
                      left: { style: BorderStyle.NONE },
                      right: { style: BorderStyle.NONE },
                    },
                  }),
                ],
              }),
            ],
            borders: {
              top: { style: BorderStyle.NONE },
              bottom: { style: BorderStyle.NONE },
              left: { style: BorderStyle.NONE },
              right: { style: BorderStyle.NONE },
              insideHorizontal: { style: BorderStyle.NONE },
              insideVertical: { style: BorderStyle.NONE },
            },
          })
        );
        // Add spacing after divider
        content.push(
          new Paragraph({
            spacing: { after: 200 },
          })
        );
      }

      // Override alignType if Props.Alignment is specified
      if (Props.Alignment === "center") alignType = AlignmentType.CENTER;
      else if (Props.Alignment === "right") alignType = AlignmentType.RIGHT;
      else if (Props.Alignment === "left") alignType = AlignmentType.LEFT;

      Data.forEach((item, itemIndex) => {
        const isLastItem = itemIndex === Data.length - 1;

        // Check for alignment override at item level
        let itemAlignType = alignType;
        if (item.Props?.Alignment === "center")
          itemAlignType = AlignmentType.CENTER;
        else if (item.Props?.Alignment === "right")
          itemAlignType = AlignmentType.RIGHT;
        else if (item.Props?.Alignment === "left")
          itemAlignType = AlignmentType.LEFT;

        if (item.Type === "string") {
          content.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: item.Data,
                  bold: item.Props.FontWeight === "bold",
                  size: item.Props.FontSize * 2,
                  color: item.Props.Color?.replace("#", "") || "000000",
                  font: item.Props.Font || globalFont,
                  allCaps: item.Props.Uppercase,
                }),
              ],
              alignment: itemAlignType,
              spacing: { after: 300 },
            })
          );
        } else if (item.Type === "metadata_listing") {
          // Get props for metadata styling
          const metadataProps = item.Props || {};
          const keyBold = metadataProps.KeyBold || false;
          const rowBreak = metadataProps.RowBreak || false;
          const textColor = metadataProps.Color?.replace("#", "") || null;
          const valueColor = metadataProps.ValueColor?.replace("#", "") || null;

          if (rowBreak) {
            // Stacked layout: DisplayName and Value on separate lines
            item.Data.forEach((rowItem, index) => {
              // DisplayName paragraph
              content.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: rowItem.DisplayName + ":",
                      color: textColor || "555555",
                      size: (item.Props.FontSize || 10) * 2,
                      font: item.Props.Font || globalFont,
                      bold: keyBold,
                      allCaps: item.Props.Uppercase,
                    }),
                  ],
                  spacing: {
                    line: spacingSettings.line,
                    // after: 100, // Small gap before value
                  },
                  alignment: itemAlignType,
                })
              );

              // Value paragraph
              content.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: rowItem.Value,
                      color: valueColor || textColor || "000000",
                      size: (item.Props.FontSize || 10) * 2,
                      font: item.Props.Font || globalFont,
                      bold: item.Props.FontWeight === "bold",
                      allCaps: item.Props.Uppercase,
                    }),
                  ],
                  spacing: {
                    line: spacingSettings.line,
                    // after: index < item.Data.length - 1 ? 150 : 300,
                  },
                  alignment: itemAlignType,
                })
              );
            });
          } else {
            // Horizontal layout with tabstops (original behavior)
            const KEY_COLUMN_WIDTH = 1440; // 1 inches in DXA
            const TAB_POSITION = KEY_COLUMN_WIDTH + 360; // Add small gap after key column

            item.Data.forEach((rowItem, index) => {
              content.push(
                new Paragraph({
                  children: [
                    new TextRun({
                      text: rowItem.DisplayName,
                      color: textColor || "555555",
                      size: (item.Props?.FontSize || 10) * 2,
                      font: item.Props?.Font || globalFont,
                      bold: keyBold,
                    }),
                    new TextRun({
                      text: "\t",
                    }),
                    new TextRun({
                      text: rowItem.Value,
                      color: textColor || "000000",
                      size: (item.Props?.FontSize || 10) * 2,
                      font: item.Props?.Font || globalFont,
                    }),
                  ],
                  tabStops: [
                    {
                      type: TabStopType.LEFT,
                      position: TAB_POSITION,
                    },
                  ],
                  indent: {
                    left: TAB_POSITION, // Value column position
                    hanging: TAB_POSITION, // Pull first line back to position 0 for DisplayName
                  },
                  spacing: {
                    line: spacingSettings.line,
                    after: index < item.Data.length - 1 ? 150 : 300,
                  },
                  alignment: itemAlignType,
                })
              );
            });
          }
        }
        if (Props.Stretch === "space-between" && !isLastItem) {
          content.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: "",
                }),
              ],
              spacing: { after: 800 }, // Extra spacing between sections
            })
          );
        }
      });

      // Check for Divider and add line at bottom
      if (Props.Divider && Props.Divider.Position === "bottom") {
        // Use a single-cell table to create a divider with controlled width
        const dividerWidth = Math.floor(usableWidth * 0.5); // Half of usable width
        const dividerColor = Props.Divider.Color?.replace("#", "") || "000000";
        // Add spacing before divider
        content.push(
          new Paragraph({
            spacing: { before: 200 },
          })
        );
        content.push(
          new Table({
            width: { size: dividerWidth, type: WidthType.DXA },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: dividerWidth, type: WidthType.DXA },
                    children: [new Paragraph({})],
                    borders: {
                      top: {
                        style: BorderStyle.SINGLE,
                        size: 6,
                        color: dividerColor,
                      },
                      bottom: { style: BorderStyle.NONE },
                      left: { style: BorderStyle.NONE },
                      right: { style: BorderStyle.NONE },
                    },
                  }),
                ],
              }),
            ],
            borders: {
              top: { style: BorderStyle.NONE },
              bottom: { style: BorderStyle.NONE },
              left: { style: BorderStyle.NONE },
              right: { style: BorderStyle.NONE },
              insideHorizontal: { style: BorderStyle.NONE },
              insideVertical: { style: BorderStyle.NONE },
            },
          })
        );
      }

      // Add spacing after section if Stretch is "space-between"
      if (Props.Stretch === "space-between" && !isLastSection) {
        content.push(
          new Paragraph({
            children: [
              new TextRun({
                text: "",
              }),
            ],
            spacing: { after: 800 }, // Extra spacing between sections
          })
        );
      }
    });

    return { content, verticalAlign };
  };

  // Calculate row heights and column widths for 9-zone grid
  const rowHeights = [
    Math.floor(usableHeight * 0.25), // Top row
    Math.floor(usableHeight * 0.5), // Middle row
    Math.floor(usableHeight * 0.25), // Bottom row
  ];

  const columnWidths = [
    Math.floor(usableWidth * 0.3), // Left column
    Math.floor(usableWidth * 0.55), // Center column
    Math.floor(usableWidth * 0.15), // Right column
  ];

  // Create table layout with dynamic cell merging based on content positions
  const tableRows = ["top", "center", "bottom"].map((vertical, rowIndex) => {
    const leftZoneKey = `${vertical}-left`;
    const centerZoneKey = `${vertical}-center`;
    const rightZoneKey = `${vertical}-right`;

    // Check which zones have content
    const hasLeftContent = zones[leftZoneKey] && zones[leftZoneKey].length > 0;
    const hasCenterContent =
      zones[centerZoneKey] && zones[centerZoneKey].length > 0;
    const hasRightContent =
      zones[rightZoneKey] && zones[rightZoneKey].length > 0;

    // Determine merge pattern based on content positions
    let mergePattern = "none"; // 'left-center', 'center-right', or 'none'

    if (hasLeftContent && !hasCenterContent && !hasRightContent) {
      // Content only in left -> merge left+center
      mergePattern = "left-center";
    } else if (hasRightContent && !hasLeftContent && !hasCenterContent) {
      // Content only in right -> merge center+right
      mergePattern = "center-right";
    } else if (hasLeftContent && hasCenterContent && !hasRightContent) {
      // Content in left and center -> merge left+center
      mergePattern = "left-center";
    } else if (hasRightContent && hasCenterContent && !hasLeftContent) {
      // Content in center and right -> merge center+right
      mergePattern = "center-right";
    } else if (hasLeftContent && hasRightContent) {
      // Content in both left and right -> no merge, 3 cells
      mergePattern = "none";
    } else if (hasCenterContent && !hasLeftContent && !hasRightContent) {
      // Content only in center -> merge center+right (default behavior)
      mergePattern = "center-right";
    }

    // Render content for each zone
    const leftResult = renderZoneContent(zones[leftZoneKey], "left");
    const centerResult = renderZoneContent(zones[centerZoneKey], "center");
    const rightResult = renderZoneContent(zones[rightZoneKey], "right");

    const cells = [];

    if (mergePattern === "left-center") {
      const mergedContent = [...leftResult.content, ...centerResult.content];
      const mergedVerticalAlign =
        leftResult.verticalAlign ||
        centerResult.verticalAlign ||
        (vertical === "top"
          ? "top"
          : vertical === "bottom"
          ? "bottom"
          : "center");

      cells.push(
        new TableCell({
          width: {
            size: columnWidths[0] + columnWidths[1],
            type: WidthType.DXA,
          },
          columnSpan: 2,
          children:
            mergedContent.length > 0 ? mergedContent : [new Paragraph({})],
          verticalAlign: mergedVerticalAlign,
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );

      cells.push(
        new TableCell({
          width: { size: columnWidths[2], type: WidthType.DXA },
          children:
            rightResult.content.length > 0
              ? rightResult.content
              : [new Paragraph({})],
          verticalAlign:
            rightResult.verticalAlign ||
            (vertical === "top"
              ? "top"
              : vertical === "bottom"
              ? "bottom"
              : "center"),
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );
    } else if (mergePattern === "center-right") {
      cells.push(
        new TableCell({
          width: { size: columnWidths[0], type: WidthType.DXA },
          children:
            leftResult.content.length > 0
              ? leftResult.content
              : [new Paragraph({})],
          verticalAlign:
            leftResult.verticalAlign ||
            (vertical === "top"
              ? "top"
              : vertical === "bottom"
              ? "bottom"
              : "center"),
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );

      const mergedContent = [...centerResult.content, ...rightResult.content];
      const mergedVerticalAlign =
        centerResult.verticalAlign ||
        rightResult.verticalAlign ||
        (vertical === "top"
          ? "top"
          : vertical === "bottom"
          ? "bottom"
          : "center");

      cells.push(
        new TableCell({
          width: {
            size: columnWidths[1] + columnWidths[2],
            type: WidthType.DXA,
          },
          columnSpan: 2,
          children:
            mergedContent.length > 0 ? mergedContent : [new Paragraph({})],
          verticalAlign: mergedVerticalAlign,
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );
    } else {
      cells.push(
        new TableCell({
          width: { size: columnWidths[0], type: WidthType.DXA },
          children:
            leftResult.content.length > 0
              ? leftResult.content
              : [new Paragraph({})],
          verticalAlign:
            leftResult.verticalAlign ||
            (vertical === "top"
              ? "top"
              : vertical === "bottom"
              ? "bottom"
              : "center"),
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );

      cells.push(
        new TableCell({
          width: { size: columnWidths[1], type: WidthType.DXA },
          children:
            centerResult.content.length > 0
              ? centerResult.content
              : [new Paragraph({})],
          verticalAlign:
            centerResult.verticalAlign ||
            (vertical === "top"
              ? "top"
              : vertical === "bottom"
              ? "bottom"
              : "center"),
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );

      cells.push(
        new TableCell({
          width: { size: columnWidths[2], type: WidthType.DXA },
          children:
            rightResult.content.length > 0
              ? rightResult.content
              : [new Paragraph({})],
          verticalAlign:
            rightResult.verticalAlign ||
            (vertical === "top"
              ? "top"
              : vertical === "bottom"
              ? "bottom"
              : "center"),
          borders: {
            top: { style: BorderStyle.NONE },
            bottom: { style: BorderStyle.NONE },
            left: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            insideHorizontal: { style: BorderStyle.NONE },
            insideVertical: { style: BorderStyle.NONE },
          },
        })
      );
    }

    return new TableRow({
      height: { value: rowHeights[rowIndex], rule: HeightRule.EXACTLY },
      children: cells,
    });
  });

  const layoutTable = new Table({
    rows: tableRows,
    width: {
      size: usableWidth,
      type: WidthType.DXA,
    },
    columnWidths: columnWidths,
    borders: {
      top: { style: BorderStyle.NONE },
      bottom: { style: BorderStyle.NONE },
      left: { style: BorderStyle.NONE },
      right: { style: BorderStyle.NONE },
      insideHorizontal: { style: BorderStyle.NONE },
      insideVertical: { style: BorderStyle.NONE },
    },
  });

  // Prepare header children based on coverImage validity
  const headerChildren = [];

  // Only add image if coverImage is valid (not null, undefined, or empty string)
  if (coverImage && coverImage !== "") {
    headerChildren.push(
      new Paragraph({
        children: [
          new ImageRun(
            imageElement(
              coverImage,
              imgWidth,
              imgHeight,
              "png",
              "left",
              "page",
              "top",
              "page",
              true
            )
          ),
        ],
      })
    );
  } else {
    // If no valid cover image, add empty paragraph
    headerChildren.push(new Paragraph({}));
  }

  return {
    properties: {
      page: {
        margin: customMargin,
        size: pageSize,
      },
      type: SectionType.NEXT_PAGE,
    },
    headers: {
      default: new Header({
        children: headerChildren,
      }),
    },
    children: [layoutTable],
  };
}

async function contentPageGeneration(
  sections,
  contentImage,
  backgroundImage,
  customMargin,
  pageSize,
  isDraftResult,
  spacingSettings,
  pageSettings = {},
  fontSettings = null
) {
  const globalFont = fontSettings?.fontFamily || "Arial";
  // Extract page number settings from pageSettings (comes from template)
  const pageNumberConfig = pageSettings.pageNumber || {};
  const showPageNumber = pageNumberConfig.Show !== false; // Default to true
  const pageNumberPosition = pageNumberConfig.Position || "footer"; // 'header' or 'footer'
  const pageNumberAlignment = pageNumberConfig.Alignment || "center"; // 'left', 'center', or 'right'

  // Map alignment string to AlignmentType
  const getAlignment = (align) => {
    switch (align) {
      case "left":
        return AlignmentType.LEFT;
      case "right":
        return AlignmentType.RIGHT;
      case "center":
      default:
        return AlignmentType.CENTER;
    }
  };

  // Get number format type
  const getNumberFormat = (format) => {
    switch (format) {
      case "upperRoman":
        return NumberFormat.UPPER_ROMAN;
      case "lowerRoman":
        return NumberFormat.LOWER_ROMAN;
      case "upperLetter":
        return NumberFormat.UPPER_LETTER;
      case "lowerLetter":
        return NumberFormat.LOWER_LETTER;
      case "decimal":
      default:
        return NumberFormat.DECIMAL;
    }
  };

  // Create page number paragraph with custom styling
  const createPageNumberParagraph = () => {
    const prefix = pageNumberConfig.Prefix || "";
    const suffix = pageNumberConfig.Suffix || "";

    const children = [];

    if (prefix) {
      children.push(
        new TextRun({
          text: prefix,
          size: (pageNumberConfig.FontSize || 10) * 2,
          font: pageNumberConfig.Font || globalFont,
          color: pageNumberConfig.Color?.replace("#", "") || "000000",
        })
      );
    }

    children.push(
      new TextRun({
        children: [PageNumber.CURRENT],
        size: (pageNumberConfig.FontSize || 10) * 2,
        font: pageNumberConfig.Font || globalFont,
        color: pageNumberConfig.Color?.replace("#", "") || "000000",
      })
    );

    if (suffix) {
      children.push(
        new TextRun({
          text: suffix,
          size: (pageNumberConfig.FontSize || 10) * 2,
          font: pageNumberConfig.Font || globalFont,
          color: pageNumberConfig.Color?.replace("#", "") || "000000",
        })
      );
    }

    return new Paragraph({
      alignment: getAlignment(pageNumberAlignment),
      children: children,
      spacing: {
        before: pageNumberPosition === "footer" ? 200 : 0,
        after: pageNumberPosition === "header" ? 200 : 0,
      },
    });
  };

  // Build header children
  const buildHeaderChildren = () => {
    const headerChildren = [];
    const margin = {
      left: toDxa(customMargin.left),
      right: toDxa(customMargin.right),
    };
    const usableHeaderWidth = pageSize.width - margin.left - margin.right;

    // Check if we need to create a header with logo and page number on same line
    const hasLogo = pageSettings.customHeader?.Logo;
    const hasCustomHeaderText = pageSettings.customHeader?.Text;
    const showPageNumberInHeader =
      showPageNumber && pageNumberPosition === "header";

    if ((hasLogo || hasCustomHeaderText) && showPageNumberInHeader) {
      // Create a table with logo/text on left and page number on right
      const pageNumberWidth = 1500; // DXA units for page number

      const leftCellChildren = [];

      // Add background image if enabled (but not in table - add separately)
      if (backgroundImage === true && contentImage) {
        // Convert DXA to image dimensions (divide by 15, same as cover page)
        const bgWidth = pageSize.width / 15;
        const bgHeight = pageSize.height / 15;
        headerChildren.push(
          new Paragraph({
            children: [
              new ImageRun(imageElement(contentImage, bgWidth, bgHeight)),
            ],
            spacing: { after: 0, before: 0, line: 1, lineRule: "exact" },
          })
        );
      }

      // Build left cell content (logo and/or text)
      const leftParagraphChildren = [];

      if (hasLogo) {
        leftParagraphChildren.push(
          new ImageRun({
            data: fs.readFileSync(pageSettings.customHeader.Logo),
            transformation: {
              width: (pageSettings.customHeader.Props?.LogoWidth || 100) / 5,
              height: (pageSettings.customHeader.Props?.LogoHeight || 30) / 5,
            },
          })
        );
      }

      if (hasCustomHeaderText) {
        leftParagraphChildren.push(
          new TextRun({
            text: (hasLogo ? "  " : "") + pageSettings.customHeader.Text,
            size: (pageSettings.customHeader.Props?.FontSize || 10) * 2,
            bold: pageSettings.customHeader.Props?.FontWeight === "bold",
            color:
              pageSettings.customHeader.Props?.Color?.replace("#", "") ||
              "000000",
            font: pageSettings.customHeader.Props?.Font || globalFont,
          })
        );
      }

      leftCellChildren.push(
        new Paragraph({
          children: leftParagraphChildren,
          alignment: AlignmentType.LEFT,
        })
      );

      // Create table with logo/text on left and page number on right
      const headerTable = new Table({
        width: {
          size: usableHeaderWidth,
          type: WidthType.DXA,
        },
        borders: {
          top: { style: BorderStyle.NONE },
          bottom: { style: BorderStyle.NONE },
          left: { style: BorderStyle.NONE },
          right: { style: BorderStyle.NONE },
          insideHorizontal: { style: BorderStyle.NONE },
          insideVertical: { style: BorderStyle.NONE },
        },
        rows: [
          new TableRow({
            children: [
              // Left cell - Logo and/or text
              new TableCell({
                width: {
                  size: usableHeaderWidth - pageNumberWidth,
                  type: WidthType.DXA,
                },
                verticalAlign: "top",
                borders: {
                  top: { style: BorderStyle.NONE },
                  bottom: { style: BorderStyle.NONE },
                  left: { style: BorderStyle.NONE },
                  right: { style: BorderStyle.NONE },
                },
                children: leftCellChildren,
              }),
              // Right cell - Page number
              new TableCell({
                width: {
                  size: pageNumberWidth,
                  type: WidthType.DXA,
                },
                verticalAlign: "top",
                borders: {
                  top: { style: BorderStyle.NONE },
                  bottom: { style: BorderStyle.NONE },
                  left: { style: BorderStyle.NONE },
                  right: { style: BorderStyle.NONE },
                },
                children: [createPageNumberParagraph()],
              }),
            ],
          }),
        ],
      });

      headerChildren.push(headerTable);

      // Add border below if specified
      if (pageSettings.customHeader?.Props?.Border?.Bottom) {
        headerChildren.push(
          new Paragraph({
            children: [new TextRun({ text: "" })],
            border: {
              bottom: {
                color:
                  pageSettings.customHeader.Props.Border.Color?.replace(
                    "#",
                    ""
                  ) || "000000",
                space: 1,
                style: BorderStyle.SINGLE,
                size: (pageSettings.customHeader.Props.Border.Width || 1) * 6,
              },
            },
            spacing: { after: 100 },
          })
        );
      }
    } else {
      // Original logic for other cases
      if (pageSettings.customHeader) {
        const { Text, Props, Logo } = pageSettings.customHeader;
        const alignment =
          Props?.Alignment === "center"
            ? AlignmentType.CENTER
            : Props?.Alignment === "right"
            ? AlignmentType.RIGHT
            : AlignmentType.LEFT;

        const firstParagraphChildren = [];

        // Add background image first (behind document)
        if (backgroundImage === true && contentImage) {
          // Convert DXA to image dimensions (divide by 15, same as cover page)
          const bgWidth = pageSize.width / 15;
          const bgHeight = pageSize.height / 15;
          firstParagraphChildren.push(
            new ImageRun(imageElement(contentImage, bgWidth, bgHeight))
          );
        }

        // Add logo if exists
        if (Logo) {
          firstParagraphChildren.push(
            new ImageRun({
              data: fs.readFileSync(Logo),
              transformation: {
                width: (Props?.LogoWidth || 100) / 5,
                height: (Props?.LogoHeight || 30) / 5,
              },
            })
          );
        }

        // Add text
        if (Text) {
          firstParagraphChildren.push(
            new TextRun({
              text: Logo ? "  " + Text : Text,
              size: (Props?.FontSize || 10) * 2,
              bold: Props?.FontWeight === "bold",
              color: Props?.Color?.replace("#", "") || "000000",
              font: Props?.Font || globalFont,
            })
          );
        }

        headerChildren.push(
          new Paragraph({
            children: firstParagraphChildren,
            alignment: alignment,
          })
        );

        // Add border as separate paragraph if specified
        if (Props?.Border?.Bottom) {
          headerChildren.push(
            new Paragraph({
              children: [new TextRun({ text: "" })],
              border: {
                bottom: {
                  color: Props.Border.Color?.replace("#", "") || "000000",
                  space: 1,
                  style: BorderStyle.SINGLE,
                  size: (Props.Border.Width || 1) * 6,
                },
              },
              spacing: { after: 50 },
            })
          );
        }
      } else {
        // No custom header - just add background image if enabled
        if (backgroundImage === true && contentImage) {
          // Convert DXA to image dimensions (divide by 15, same as cover page)
          const bgWidth = pageSize.width / 15;
          const bgHeight = pageSize.height / 15;
          headerChildren.push(
            new Paragraph({
              children: [
                new ImageRun(imageElement(contentImage, bgWidth, bgHeight)),
              ],
              // Use exact line rule with minimal height to create zero-height paragraph
              spacing: { after: 0, before: 0, line: 1, lineRule: "exact" },
            })
          );
        }
      }

      // Add page number to header if configured (and not already added in table)
      if (showPageNumberInHeader && !hasLogo && !hasCustomHeaderText) {
        headerChildren.push(createPageNumberParagraph());
      }
    }

    return headerChildren.length > 0 ? headerChildren : [new Paragraph({})];
  };

  // Build footer children
  const buildFooterChildren = () => {
    const footerChildren = [];

    // Add custom footer if exists
    if (pageSettings.customFooter) {
      const { Text, Props } = pageSettings.customFooter;
      const alignment =
        Props?.Alignment === "center"
          ? AlignmentType.CENTER
          : Props?.Alignment === "right"
          ? AlignmentType.RIGHT
          : AlignmentType.LEFT;

      // Add border if specified (before text)
      if (Props?.Border?.Top) {
        footerChildren.push(
          new Paragraph({
            children: [new TextRun({ text: "" })],
            border: {
              top: {
                color: Props.Border.Color?.replace("#", "") || "000000",
                space: 1,
                style: BorderStyle.SINGLE,
                size: (Props.Border.Width || 1) * 6,
              },
            },
            spacing: {
              before: 50,
              after: 100,
            },
          })
        );
      }

      footerChildren.push(
        new Paragraph({
          children: [
            new TextRun({
              text: Text || "",
              size: (Props?.FontSize || 10) * 2,
              bold: Props?.FontWeight === "bold",
              color: Props?.Color?.replace("#", "") || "000000",
              font: Props?.Font || globalFont,
            }),
          ],
          alignment: alignment,
        })
      );
    }

    // Add page number to footer if configured
    if (showPageNumber && pageNumberPosition === "footer") {
      footerChildren.push(createPageNumberParagraph());
    }

    return footerChildren.length > 0 ? footerChildren : [new Paragraph({})];
  };

  let newPage = {
    properties: {
      page: {
        margin: customMargin,
        size: pageSize,
        pageNumbers: {
          start: pageNumberConfig.StartFrom || 1,
          formatType: getNumberFormat(pageNumberConfig.Format || "decimal"),
        },
      },
      type: SectionType.NEXT_PAGE,
    },
    headers: {
      default: new Header({
        children: buildHeaderChildren(),
      }),
    },
    footers: {
      default: new Footer({
        children: buildFooterChildren(),
      }),
    },
    children: [],
  };

  const margin = {
    top: toDxa(customMargin.top),
    bottom: toDxa(customMargin.bottom),
    left: toDxa(customMargin.left),
    right: toDxa(customMargin.right),
  };

  const usableWidth = pageSize.width - margin.left - margin.right;

  for (const section of sections) {
    await renderSection(
      section,
      newPage,
      false,
      isDraftResult,
      spacingSettings,
      usableWidth,
      fontSettings
    );
  }

  return newPage;
}

async function renderSection(
  section,
  newPage,
  childTitle,
  isDraftResult,
  spacingSettings,
  usableWidth,
  fontSettings = null,
  currentLevel = 1
) {
  const space = new Paragraph({ spacing: { after: spacingSettings.after } });

  if (section.Type === "page_separator") {
    newPage.children.push(
      new Paragraph({
        children: [new PageBreak()],
      })
    );
    return;
  }

  let heading = headingElement(
    section.Title,
    section.Description,
    childTitle,
    section.TitleAlignment,
    currentLevel,
    spacingSettings,
    section.TitleProps,
    usableWidth,
    fontSettings
  );

  newPage.children.push(...heading.element);

  if (section.Data) {
    let dataElement = {};
    if (section.Type === "complex_table") {
      dataElement = await elementGenerate(
        section.Type,
        section,
        null,
        null,
        null,
        spacingSettings,
        usableWidth,
        fontSettings,
        section.Props
      );
    } else if (section.Type === "paragraph") {
      dataElement = await elementGenerate(
        section.Type,
        section,
        null,
        null,
        null,
        spacingSettings,
        usableWidth,
        fontSettings,
        section.Props
      );
    } else if (section.Type === "table_v2") {
      dataElement = await elementGenerate(
        section.Type,
        section,
        null,
        null,
        null,
        spacingSettings,
        usableWidth,
        fontSettings,
        section.Props
      );
    } else if (section.Type === "multiple_sections") {
      dataElement = await elementGenerate(
        section.Type,
        section,
        null,
        null,
        section.Level,
        spacingSettings,
        usableWidth,
        fontSettings,
        section.Props
      );
    } else {
      dataElement = await elementGenerate(
        section.Type,
        section.Data,
        section.ColumnInfoList,
        isDraftResult ? 9360 : 8300,
        section.Level,
        spacingSettings,
        usableWidth,
        fontSettings,
        section.Props
      );
    }
    if (dataElement?.element) {
      dataElement.element.push(space);

      newPage.children.push(...dataElement.element);
    }
  }

  if (Array.isArray(section.Children) && section.Children.length > 0) {
    for (const child of section.Children) {
      await renderSection(
        child,
        newPage,
        true,
        isDraftResult,
        spacingSettings,
        usableWidth,
        fontSettings,
        currentLevel + 1
      );
    }
  }
}

async function elementGenerate(
  type,
  data,
  columnInfo,
  totalWidth,
  level,
  spacingSettings,
  usableWidth,
  fontSettings = null,
  props = null
) {
  switch (type) {
    case "long_list":
      return longListElement(data, level, spacingSettings, fontSettings);
    case "short_list":
      const longestString = data.reduce(
        (longest, current) =>
          current.length > longest.length ? current : longest,
        ""
      );
      return shortListElement(
        data,
        longestString.length * 140 < 4000 ? 4 : 2,
        spacingSettings,
        fontSettings
      );
    case "table":
      return tableElement(
        data,
        false,
        columnInfo,
        totalWidth,
        spacingSettings,
        fontSettings
      );
    case "table_color":
      return tableElement(
        data,
        true,
        columnInfo,
        totalWidth,
        spacingSettings,
        fontSettings
      );
    case "column_list":
      return columnListElement(data, spacingSettings, fontSettings);
    case "paragraph":
      return paragraphElement(
        data.Data ? data.Data : data,
        data.Styles,
        level,
        spacingSettings,
        fontSettings
      );
    case "complex_table":
      return complexTableElement(data, spacingSettings, fontSettings);
    case "two_column":
      return twoColumnElement(data, spacingSettings, fontSettings);
    case "two_column_list":
      return twoColumnListElement(
        data,
        spacingSettings,
        usableWidth,
        fontSettings,
        props
      );
    case "order_list":
      return orderListElement(data, level, spacingSettings, fontSettings);
    case "figure_label":
      return await figureLabelElement(data, spacingSettings, fontSettings);
    case "heading":
      return headerBannerElement(
        data,
        usableWidth,
        spacingSettings,
        fontSettings
      );
    case "table_v2":
      return tableV2Element(data, spacingSettings, usableWidth, fontSettings);
    case "multiple_sections":
      return multipleSectionsElement(
        data,
        level,
        spacingSettings,
        usableWidth,
        fontSettings
      );
    default:
      break;
  }
}

module.exports = { generateDocx };
