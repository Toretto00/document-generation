const { compileAllKeyObject } = require('../KeyObjectFormat');

// Function to wrap text within a specified character limit per line
const wrapTextByWidth = (text, maxWidth) => {
    const words = text.split(' ');
    const lines = [];
    let line = '';

    words.forEach(word => {
        // Check if adding the word would exceed the max width
        if ((line + word).length > maxWidth) {
            lines.push(line.trim()); // Add the line and start a new one
            line = word + ' ';
        } else {
            line += word + ' ';
        }
    });
    lines.push(line.trim()); // Add any remaining text

    return lines;
};

// Function to format a table with fixed-width columns and dynamically wrapped text
const formatTable = (data, maxColumnWidth = 40) => {
    let tableContent = '';

    data = compileAllKeyObject(data);

    // Calculate column widths based on maxColumnWidth and header lengths
    const headers = Object.keys(data[0]);
    const columnWidths = headers.map(header => {
        return Math.min(maxColumnWidth, Math.max(
            header.length,
            ...data.map(row => row[header] ? row[header].toString().length : 0)
        ));
    });

    // Width of the numbering column ("No.")
    const numWidth = Math.max(3, data.length.toString().length);

    // Header row
    tableContent += 'No.'.padEnd(numWidth) + ' | ';
    headers.forEach((header, index) => {
        tableContent += header.padEnd(columnWidths[index]) + ' | ';
    });
    tableContent += '\n';

    // Separator row
    tableContent += '-'.repeat(numWidth) + '-|-';
    headers.forEach((_, index) => {
        tableContent += '-'.repeat(columnWidths[index]) + '-|-';
    });
    tableContent += '\n';

    // Data rows with wrapped text
    data.forEach((row, index) => {
        const wrappedRow = headers.map((header, i) => {
            const cellText = row[header] ? row[header].toString() : '';
            return wrapTextByWidth(cellText, columnWidths[i]);
        });

        // Maximum row height based on the number of wrapped lines
        const maxHeight = Math.max(...wrappedRow.map(cell => cell.length));

        // Render each line of the row
        for (let line = 0; line < maxHeight; line++) {
            tableContent += (line === 0 ? `${(index + 1).toString().padEnd(numWidth)}` : ''.padEnd(numWidth)) + ' | ';
            headers.forEach((_, i) => {
                const cellContent = wrappedRow[i][line] || '';
                tableContent += cellContent.padEnd(columnWidths[i]) + ' | ';
            });
            tableContent += '\n';
        }

        // Separator after each row
        tableContent += '-'.repeat(numWidth) + '-|-';
        headers.forEach((_, index) => {
            tableContent += '-'.repeat(columnWidths[index]) + '-|-';
        });
        tableContent += '\n';
    });

    return tableContent;
};

module.exports = { formatTable };
