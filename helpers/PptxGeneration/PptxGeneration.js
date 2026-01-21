const pptxgen = require("pptxgenjs");
const path = require("path");
const { getUniqueFileName } = require("../FileNameFormat");
const fs = require("fs");

const COMPRESS = true;

// Default font for entire presentation (can be overridden via input JSON)
let DEFAULT_FONT = "Arial";

// Slide dimensions (LAYOUT_WIDE)
const SLIDE_WIDTH = 13.33;
const SLIDE_HEIGHT = 7.5;
const MARGIN = 0.5;
const CONTENT_WIDTH = SLIDE_WIDTH - MARGIN * 2;
const MAX_CONTENT_Y = SLIDE_HEIGHT - MARGIN - 0.3; // Leave some padding at bottom

// Function to get styles with current DEFAULT_FONT
function getStyles() {
  return {
    Title: {
      fontSize: 44,
      fontFace: DEFAULT_FONT,
      color: "000000",
      bold: true,
      align: "center",
      valign: "middle",
      height: 1.2,
    },
    Subtitle: {
      fontSize: 24,
      fontFace: DEFAULT_FONT,
      color: "000000",
      bold: false,
      align: "center",
      valign: "middle",
      height: 0.8,
    },
    Header: {
      fontSize: 24,
      fontFace: DEFAULT_FONT,
      color: "000000",
      bold: true,
      align: "left",
      valign: "middle",
      height: 0.8,
    },
    Subheader: {
      fontSize: 18,
      fontFace: DEFAULT_FONT,
      color: "555555",
      bold: false,
      align: "left",
      valign: "middle",
      height: 0.6,
    },
    Body: {
      fontSize: 14,
      fontFace: DEFAULT_FONT,
      color: "000000",
      align: "left",
      valign: "top",
      height: 0.8,
    },
    Bullet: {
      fontSize: 14,
      fontFace: DEFAULT_FONT,
      color: "000000",
      lineHeight: 0.4,
    },
    OrderedList: {
      fontSize: 14,
      fontFace: DEFAULT_FONT,
      color: "000000",
      lineHeight: 0.4,
    },
    SlideStatusHeader: {
      fontSize: 14,
      fontFace: DEFAULT_FONT,
      bold: true,
      align: "center",
      valign: "middle",
      height: 0.4,
    },
  };
}

// Function to get table defaults with current DEFAULT_FONT
function getTableDefaults() {
  return {
    fontSize: 11,
    fontFace: DEFAULT_FONT,
    border: { pt: 1, color: "CCCCCC" },
    align: "left",
    valign: "middle",
    rowHeight: 0.35,
  };
}

// ================
// HELPER FUNCTIONS
// ================

/**
 * Parse startAt option for ordered lists with fallback to default
 * @param {object} options - Options object containing startAt
 * @param {number} defaultValue - Default value if parsing fails
 * @returns {number} - Parsed start number
 */
function parseStartNumber(options, defaultValue = 1) {
  if (options?.startAt !== undefined && options?.startAt !== null) {
    const parsed = parseInt(options.startAt, 10);
    if (!isNaN(parsed)) return parsed;
  }
  return defaultValue;
}

/**
 * Calculate text metrics for height estimation
 * @param {string} text - Text content
 * @param {number} fontSize - Font size in points
 * @param {number} containerWidth - Container width in inches
 * @returns {object} - { charsPerLine, lines, lineHeight }
 */
function calculateTextMetrics(text, fontSize, containerWidth) {
  const charsPerInch = 180 / fontSize;
  const charsPerLine = Math.floor(containerWidth * charsPerInch);
  const lines =
    Math.ceil(text.length / charsPerLine) + (text.split("\n").length - 1);
  const lineHeight = (fontSize * 1.5) / 72;
  return { charsPerLine, lines, lineHeight };
}

/**
 * Calculate text width for badges and labels
 * @param {string} text - Text content
 * @param {number} fontSize - Font size in points
 * @param {number} extraPadding - Additional padding in inches
 * @returns {number} - Width in inches
 */
function calculateTextWidth(text, fontSize, extraPadding = 0.2) {
  return (text.length * fontSize) / 72 + extraPadding;
}

/**
 * Parse RGBA or hex color string to hex format
 * @param {string} color - Color string (rgba or hex format)
 * @param {string} defaultColor - Default color if parsing fails
 * @returns {string} - Hex color string without #
 */
function parseColorToHex(color, defaultColor = "E5E7EB") {
  if (!color) return defaultColor;

  const rgbaMatch = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
  if (rgbaMatch) {
    const alphaMatch = color.match(/,\s*([\d.]+)\)$/);
    const alpha = alphaMatch ? parseFloat(alphaMatch[1]) : 1;
    const r = Math.round(parseInt(rgbaMatch[1]) * alpha + 255 * (1 - alpha));
    const g = Math.round(parseInt(rgbaMatch[2]) * alpha + 255 * (1 - alpha));
    const b = Math.round(parseInt(rgbaMatch[3]) * alpha + 255 * (1 - alpha));
    return (
      r.toString(16).padStart(2, "0") +
      g.toString(16).padStart(2, "0") +
      b.toString(16).padStart(2, "0")
    ).toUpperCase();
  }

  return color.replace("#", "");
}

/**
 * Add simple text element (Title, Subtitle, Header, Subheader)
 * @param {object} slide - PowerPoint slide object
 * @param {string} text - Text content
 * @param {number} yPosition - Current Y position
 * @param {object} style - Style object from STYLES
 * @param {object} customOptions - Custom options to merge
 * @param {number} extraSpacing - Additional spacing after element
 * @returns {number} - New Y position
 */
function addSimpleTextElement(
  slide,
  text,
  yPosition,
  style,
  customOptions = {},
  extraSpacing = 0
) {
  slide.addText(text, {
    x: MARGIN,
    y: yPosition,
    w: CONTENT_WIDTH,
    h: style.height,
    ...style,
    ...customOptions,
  });
  return yPosition + style.height + extraSpacing;
}

// Status color mapping for SlideStatusHeader
const STATUS_COLORS = {
  infringed: { bgColor: "FEE4B1", textColor: "B45309" },
  invalid: { bgColor: "FEE4B1", textColor: "B45309" },
  partial_invalid: { bgColor: "FEE4B1", textColor: "B45309" },
  no_infringed: { bgColor: "D1FAE5", textColor: "065F46" },
  not_invalid: { bgColor: "D1FAE5", textColor: "065F46" },
  default: { bgColor: "E5E7EB", textColor: "374151" },
};

/**
 * Estimate text height based on content length
 * @param {string} text - The text content
 * @param {number} fontSize - Font size in points
 * @param {number} containerWidth - Width of the container in inches
 * @returns {number} - Estimated height in inches
 */
function estimateTextHeight(
  text,
  fontSize = 14,
  containerWidth = CONTENT_WIDTH
) {
  if (!text || typeof text !== "string") return 0.5;

  // Use helper for text metrics calculation
  const { lines, lineHeight } = calculateTextMetrics(
    text,
    fontSize,
    containerWidth
  );

  // Return estimated height with some padding
  return Math.max(0.5, lines * lineHeight + 0.2);
}

/**
 * Estimate the height of an element
 */
function estimateElementHeight(item, type) {
  const STYLES = getStyles();
  const TABLE_DEFAULTS = getTableDefaults();
  const style = STYLES[type] || STYLES.Body;

  switch (type) {
    case "Title":
    case "Subtitle":
    case "Header":
    case "Subheader":
      return style.height + 0.2;

    case "SlideStatusHeader":
      return style.height + 0.1;

    case "Body":
      // Dynamic height based on text content
      return estimateTextHeight(item.Text, style.fontSize, CONTENT_WIDTH);

    case "Bullet":
    case "OrderedList":
      const bulletItems = Array.isArray(item.Text) ? item.Text : [item.Text];
      // Calculate height for each bullet item considering text wrapping
      let totalHeight = 0.3; // padding
      bulletItems.forEach((bulletText) => {
        const textHeight = estimateTextHeight(
          bulletText,
          style.fontSize,
          CONTENT_WIDTH - 0.5 // Account for bullet indent
        );
        totalHeight += Math.max(0.35, textHeight);
      });
      return totalHeight;

    case "Table":
      if (item.Data && Array.isArray(item.Data)) {
        const rowHeight = item.Options?.rowHeight || TABLE_DEFAULTS.rowHeight;
        return item.Data.length * rowHeight + 0.3;
      }
      return 2.0;

    case "Image":
      return (item.Options?.h || 3) + 0.3;

    case "ColorHashtags":
      // Label + hashtag badges row
      return 0.5;

    default:
      return 0.8;
  }
}

/**
 * Create a new slide with optional continuation header
 */
function createSlide(pptx, isTitle = false) {
  const slide = pptx.addSlide();

  if (isTitle) {
    slide.background = { color: "1A365D" };
  } else {
    slide.background = { color: "FFFFFF" };
  }

  let yPosition = MARGIN;

  return { slide, yPosition };
}

/**
 * @param {object} pptx - PowerPoint generation instance
 * @param {object|null} currentStatusHeader - Status header item to add, or null
 * @returns {object} - { slide, yPosition }
 */
function createContinuationSlide(pptx, currentStatusHeader) {
  const { slide, yPosition: initY } = createSlide(pptx, false);
  let yPosition = initY;

  if (currentStatusHeader) {
    yPosition = addElementToSlide(
      slide,
      currentStatusHeader,
      "SlideStatusHeader",
      yPosition,
      {}
    );
  }

  return { slide, yPosition };
}

/**
 * Add element to slide, returns new Y position
 */
function addElementToSlide(slide, item, type, yPosition, customOptions = {}) {
  const STYLES = getStyles();
  const TABLE_DEFAULTS = getTableDefaults();
  const style = STYLES[type] || STYLES.Body;

  switch (type) {
    case "SlideStatusHeader":
      // Get colors from input item, or fall back to default
      const bgColor = item.BgColor || STATUS_COLORS.default.bgColor;
      const textColor = item.TextColor || STATUS_COLORS.default.textColor;
      const statusStyle = style;

      // Add background shape for the status bar (full width)
      slide.addShape("rect", {
        x: 0,
        y: 0,
        w: SLIDE_WIDTH,
        h: statusStyle.height,
        fill: { color: bgColor },
        line: { color: bgColor },
      });

      // Add status text
      slide.addText(item.Text, {
        x: 0,
        y: 0,
        w: SLIDE_WIDTH,
        h: statusStyle.height,
        ...statusStyle,
        color: textColor,
        ...customOptions,
      });
      return statusStyle.height + 0.4;

    case "Title":
    case "Subtitle":
      return addSimpleTextElement(
        slide,
        item.Text,
        yPosition,
        style,
        customOptions,
        0.2
      );

    case "Header":
    case "Subheader":
      return addSimpleTextElement(
        slide,
        item.Text,
        yPosition,
        style,
        customOptions,
        0
      );

    case "Body":
      // Calculate dynamic height based on text content
      const bodyHeight = estimateTextHeight(
        item.Text,
        style.fontSize,
        CONTENT_WIDTH
      );
      slide.addText(item.Text, {
        x: MARGIN,
        y: yPosition,
        w: CONTENT_WIDTH,
        h: bodyHeight,
        ...style,
        ...customOptions,
      });
      return yPosition + bodyHeight;

    case "Bullet":
    case "OrderedList":
      const listItems = Array.isArray(item.Text) ? item.Text : [item.Text];
      const isOrdered = type === "OrderedList";
      // Calculate dynamic height based on text content
      let listTotalHeight = 0.1; // Reduced initial padding from 0.2

      listItems.forEach((itemText) => {
        if (!itemText) return;
        // Use helper for text metrics calculation
        const { lines, lineHeight } = calculateTextMetrics(
          itemText,
          style.fontSize,
          CONTENT_WIDTH - 0.5 // Account for indent
        );
        // Use a tighter padding per item (0.05 instead of implied large padding)
        listTotalHeight += lines * lineHeight + 0.05;
      });
      // Add end padding
      listTotalHeight += 0.1;

      slide.addText(
        listItems.map((text, idx) => {
          const options = {
            breakLine: idx < listItems.length - 1,
            color: style.color,
            paraSpaceAfter: idx < listItems.length - 1 ? 6 : 0, // Only add space between items, not after the last one
          };

          if (isOrdered) {
            const startNum = parseStartNumber(customOptions);

            options.bullet = {
              type: "number",
              numberStart: startNum + idx,
              startAt: startNum + idx, // Legacy/Alternative property support
              indentLevel: 0,
            };
          } else {
            options.bullet = true;
          }

          return { text, options };
        }),
        {
          x: MARGIN,
          y: yPosition,
          w: CONTENT_WIDTH,
          h: listTotalHeight,
          fontSize: style.fontSize,
          fontFace: style.fontFace,
          valign: "top",
          ...customOptions,
        }
      );
      return yPosition + listTotalHeight;

    case "Table":
      if (item.Data && Array.isArray(item.Data)) {
        const tableData = formatTableData(item.Data, item.Options);
        const rowHeight = item.Options?.rowHeight || TABLE_DEFAULTS.rowHeight;
        const tableHeight = item.Data.length * rowHeight;

        slide.addTable(tableData, {
          x: MARGIN,
          y: yPosition,
          w: CONTENT_WIDTH,
          ...TABLE_DEFAULTS,
          autoPage: true,
          autoPageRepeatHeader: item.Options?.headerRow || false,
          autoPageSlideStartY: MARGIN,
          ...customOptions,
        });

        return yPosition + tableHeight;
      }
      return yPosition;

    case "Image":
      if (item.Path || item.Data) {
        const imgHeight = customOptions.h || 3;
        slide.addImage({
          path: item.Path,
          data: item.Data,
          x: customOptions.x || MARGIN,
          y: customOptions.y || yPosition,
          w: customOptions.w || 4,
          h: imgHeight,
        });
        return yPosition + imgHeight;
      }
      return yPosition;

    case "ColorHashtags":
      // Render label and colored hashtag badges as rounded shapes
      const hashtagLabel = item.Label || "";
      const hashtags = item.Hashtags || [];

      if (hashtags.length === 0) {
        return yPosition;
      }

      let currentX = MARGIN;
      const badgeHeight = 0.3;
      const badgeSpacing = 0.1;
      const badgePaddingX = 0.08;

      // Add label first
      if (hashtagLabel) {
        const bodyStyle = STYLES.Body;
        const labelWidth = calculateTextWidth(hashtagLabel, bodyStyle.fontSize);
        slide.addText(hashtagLabel, {
          x: currentX,
          y: yPosition,
          w: labelWidth,
          h: badgeHeight,
          ...STYLES.Body,
          valign: "middle",
        });
        currentX += labelWidth + 0.05;
      }

      // Add each hashtag as a rounded rectangle shape with text
      hashtags.forEach((hashtag) => {
        const bgColor = parseColorToHex(hashtag.BgColor);
        const textContent = hashtag.Text || "";
        const bodyStyle = STYLES.Body;
        const badgeWidth = calculateTextWidth(
          textContent,
          bodyStyle.fontSize,
          badgePaddingX * 2 + 0.1
        );

        // Add rounded rectangle shape
        slide.addShape("roundRect", {
          x: currentX,
          y: yPosition,
          w: badgeWidth,
          h: badgeHeight,
          fill: { color: bgColor },
          line: { color: bgColor },
          rectRadius: 0.05,
        });

        // Add text on top of shape
        slide.addText(textContent, {
          x: currentX,
          y: yPosition,
          w: badgeWidth,
          h: badgeHeight,
          fontSize: bodyStyle.fontSize,
          fontFace: bodyStyle.fontFace,
          color: bodyStyle.color,
          align: "center",
          valign: "middle",
        });

        currentX += badgeWidth + badgeSpacing;
      });

      return yPosition + badgeHeight + 0.15;

    default:
      if (item.Text) {
        slide.addText(item.Text, {
          x: MARGIN,
          y: yPosition,
          w: CONTENT_WIDTH,
          h: 0.5,
          ...STYLES.Body,
          ...customOptions,
        });
        return yPosition + 0.5;
      }
      return yPosition;
  }
}

// Format table data with header styling
function formatTableData(data, options = {}) {
  if (!options?.headerRow || !options?.headerStyle) {
    return data;
  }

  return data.map((row, rowIndex) => {
    if (rowIndex === 0) {
      // Apply header styling to first row
      return row.map((cell) => {
        if (typeof cell === "string") {
          return { text: cell, options: options.headerStyle };
        }
        return {
          ...cell,
          options: { ...options.headerStyle, ...(cell.options || {}) },
        };
      });
    }
    return row;
  });
}

/**
 * Split bullet items that overflow the slide
 * Each item is evaluated based on its actual text height
 */
function splitBulletItems(items, availableHeight, fontSize = 14) {
  if (!Array.isArray(items) || items.length === 0) {
    return { current: [], remaining: [] };
  }

  const current = [];
  const remaining = [];
  let usedHeight = 0.3; // initial padding

  for (let i = 0; i < items.length; i++) {
    const bulletText = items[i];
    const itemHeight = Math.max(
      0.35,
      estimateTextHeight(bulletText, fontSize, CONTENT_WIDTH - 0.5)
    );

    if (usedHeight + itemHeight <= availableHeight) {
      current.push(bulletText);
      usedHeight += itemHeight;
    } else {
      // This item and all remaining go to next slide
      remaining.push(...items.slice(i));
      break;
    }
  }

  return { current, remaining };
}

/**
 * Split text content that overflows the slide
 * @param {string} text - The text to split
 * @param {number} availableHeight - Available height in inches
 * @param {number} fontSize - Font size in points
 * @param {number} containerWidth - Container width in inches
 * @returns {object} - { current: string, remaining: string }
 */
function splitTextContent(
  text,
  availableHeight,
  fontSize = 14,
  containerWidth = CONTENT_WIDTH
) {
  if (!text || typeof text !== "string") {
    return { current: "", remaining: "" };
  }

  // Calculate how many characters can fit
  const charsPerInch = 180 / fontSize;
  const charsPerLine = Math.floor(containerWidth * charsPerInch);
  const lineHeight = (fontSize * 1.5) / 72;
  const maxLines = Math.floor((availableHeight - 0.2) / lineHeight);

  if (maxLines <= 0) {
    return { current: "", remaining: text };
  }

  const maxChars = maxLines * charsPerLine;

  if (text.length <= maxChars) {
    return { current: text, remaining: "" };
  }

  // Find a good break point (end of sentence or word)
  let breakPoint = maxChars;

  // Try to break at end of paragraph
  const paragraphBreak = text.lastIndexOf("\n", maxChars);
  if (paragraphBreak > maxChars * 0.5) {
    breakPoint = paragraphBreak + 1;
  } else {
    // Try to break at end of sentence
    const sentenceBreak = Math.max(
      text.lastIndexOf(". ", maxChars),
      text.lastIndexOf("! ", maxChars),
      text.lastIndexOf("? ", maxChars)
    );
    if (sentenceBreak > maxChars * 0.5) {
      breakPoint = sentenceBreak + 2;
    } else {
      // Break at word boundary
      const wordBreak = text.lastIndexOf(" ", maxChars);
      if (wordBreak > maxChars * 0.5) {
        breakPoint = wordBreak + 1;
      }
    }
  }

  return {
    current: text.slice(0, breakPoint).trim(),
    remaining: text.slice(breakPoint).trim(),
  };
}

/**
 * Generate PPTX from structured data with dynamic overflow handling
 * @param {string} fileName - Output filename
 * @param {array} data - Array of arrays, each inner array is a slide with elements
 * @returns {Promise<object>} - Response with file path or error
 */
async function generatePptx(fileName, data, config = {}) {
  try {
    // Set global font from config or use default "Arial"
    if (config.fontFace) {
      DEFAULT_FONT = config.fontFace;
    } else {
      DEFAULT_FONT = "Arial";
    }

    let pptx = new pptxgen();

    // Handle data format - expect array of arrays
    const slides = Array.isArray(data) ? data : [];

    // Set presentation properties
    pptx.layout = "LAYOUT_WIDE";
    pptx.theme = {
      headFontFace: DEFAULT_FONT,
      bodyFontFace: DEFAULT_FONT,
    };

    // Process each slide data
    for (let slideIndex = 0; slideIndex < slides.length; slideIndex++) {
      const slideData = slides[slideIndex];
      if (!Array.isArray(slideData)) continue;

      // Determine if this is a title slide
      const isTitle = slideData.some((item) => item.Type === "Title");

      // Create initial slide
      let { slide, yPosition } = createSlide(pptx, isTitle);

      // Track current header and status header for continuation slides
      let currentHeader = null;
      let currentStatusHeader = null;

      // Elements pending for overflow
      let pendingElements = [...slideData];

      while (pendingElements.length > 0) {
        const item = pendingElements.shift();
        const type = item.Type || "Body";
        const customOptions = item.Options || {};

        // Track SlideStatusHeader for continuation slides
        if (type === "SlideStatusHeader") {
          currentStatusHeader = item;
        }

        // Track header for continuation
        if (type === "Header") {
          currentHeader = item.Text;
        }

        // Estimate element height
        const elementHeight = estimateElementHeight(item, type);

        // Check if element fits on current slide
        if (yPosition + elementHeight > MAX_CONTENT_Y) {
          // Handle overflow based on element type
          if (
            (type === "Bullet" || type === "OrderedList") &&
            Array.isArray(item.Text)
          ) {
            // Split list items across slides
            const availableHeight = MAX_CONTENT_Y - yPosition;
            const STYLES = getStyles();
            const { current, remaining } = splitBulletItems(
              item.Text,
              availableHeight,
              STYLES[type].fontSize
            );

            if (current.length > 0) {
              // Add what fits on current slide
              yPosition = addElementToSlide(
                slide,
                { ...item, Text: current },
                type,
                yPosition,
                customOptions
              );
            }

            if (remaining.length > 0) {
              // Create continuation slide
              const result = createContinuationSlide(pptx, currentStatusHeader);
              slide = result.slide;
              yPosition = result.yPosition;

              // Calculate start number for remaining items if OrderedList
              let nextOptions = { ...(item.Options || {}) };
              if (type === "OrderedList") {
                const currentStart = parseStartNumber(nextOptions);
                nextOptions.startAt = currentStart + current.length;
              }

              // Put remaining bullets back in pending
              pendingElements.unshift({
                ...item,
                Text: remaining,
                Options: nextOptions,
              });
            }
          } else if (type === "Table") {
            // Tables use built-in autoPage, just add it
            yPosition = addElementToSlide(
              slide,
              item,
              type,
              yPosition,
              customOptions
            );
          } else if (
            type === "Body" &&
            item.Text &&
            typeof item.Text === "string"
          ) {
            // Split body text across slides
            const availableHeight = MAX_CONTENT_Y - yPosition;
            const STYLES = getStyles();
            const { current, remaining } = splitTextContent(
              item.Text,
              availableHeight,
              STYLES.Body.fontSize,
              CONTENT_WIDTH
            );

            if (current) {
              // Add what fits on current slide
              yPosition = addElementToSlide(
                slide,
                { ...item, Text: current },
                type,
                yPosition,
                customOptions
              );
            }

            if (remaining) {
              // Create continuation slide
              const result = createContinuationSlide(pptx, currentStatusHeader);
              slide = result.slide;
              yPosition = result.yPosition;

              // Put remaining text back in pending
              pendingElements.unshift({ ...item, Text: remaining });
            }
          } else {
            // Create continuation slide for other elements
            const result = createContinuationSlide(pptx, currentStatusHeader);
            slide = result.slide;
            yPosition = result.yPosition;

            // Add element to new slide
            yPosition = addElementToSlide(
              slide,
              item,
              type,
              yPosition,
              customOptions
            );
          }
        } else {
          // Element fits, but check for orphan headers/subheaders
          // If this is a Header or Subheader and no content would fit after it, move to next slide
          if (type === "Header" || type === "Subheader") {
            const remainingSpaceAfterHeader =
              MAX_CONTENT_Y - (yPosition + elementHeight);
            const nextItem = pendingElements[0];

            let shouldMoveToNextSlide = false;

            if (nextItem) {
              const nextType = nextItem.Type || "Body";

              // Calculate the height of the FIRST item that would be placed after the header
              let firstItemHeight = 0;
              const STYLES = getStyles();

              if (nextType === "Bullet" || nextType === "OrderedList") {
                // For lists, estimate height matching splitBulletItems logic
                // splitBulletItems uses: usedHeight = 0.3 (initial padding) + max(0.35, itemHeight)
                const listItems = Array.isArray(nextItem.Text)
                  ? nextItem.Text
                  : [nextItem.Text];
                if (listItems.length > 0 && listItems[0]) {
                  const firstItem = listItems[0];
                  const itemTextHeight = estimateTextHeight(
                    firstItem,
                    STYLES[nextType]?.fontSize || 14,
                    CONTENT_WIDTH - 0.5
                  );
                  // Match splitBulletItems: 0.3 padding + max(0.35, itemHeight)
                  firstItemHeight = 0.3 + Math.max(0.35, itemTextHeight);
                }
              } else {
                // For other types, use full element height
                firstItemHeight = estimateElementHeight(nextItem, nextType);
              }

              // If even the first item won't fit, move header to next slide
              if (firstItemHeight > remainingSpaceAfterHeader) {
                shouldMoveToNextSlide = true;
              }
            }
            // Note: If no nextItem, we don't need to move - the header is just the last element

            if (shouldMoveToNextSlide) {
              const result = createContinuationSlide(pptx, currentStatusHeader);
              slide = result.slide;
              yPosition = result.yPosition;
            }
          }

          // Add element to slide
          yPosition = addElementToSlide(
            slide,
            item,
            type,
            yPosition,
            customOptions
          );
        }
      }
    }

    // Generate unique filename and save
    const outputDir = "public/files/PPTX";

    // Ensure the output directory exists
    fs.mkdirSync(outputDir, { recursive: true });

    fileName = getUniqueFileName(outputDir, `${fileName}.pptx`);

    const filePath = path.join(outputDir, fileName);

    await pptx.writeFile({ fileName: filePath, compression: COMPRESS });

    return {
      ResponseCode: 1000,
      ResponseMessage: "PPTX Generated successfully!",
      Results: filePath,
    };
  } catch (error) {
    console.error("PPTX Generation Error:", error);
    return {
      ResponseCode: 2054,
      ResponseMessage: "PPTX Generation failed. Please try again!",
      Error: error.message,
    };
  }
}

module.exports = {
  generatePptx,
};
