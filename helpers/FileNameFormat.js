const path = require('path');
const fs = require('fs');

function getUniqueFileName(directory, fileName) {
    // Get the file extension
    const ext = path.extname(fileName);
    // Get the file name without the extension
    const baseName = path.basename(fileName, ext);

    let newFileName = fileName;
    let counter = 1;

    // Loop until we find a unique name
    while (fs.existsSync(path.join(directory, newFileName))) {
        // Add number (counter) to the file name before the extension
        newFileName = `${baseName} (${counter})${ext}`;
        counter++;
    }

    return newFileName;
}

module.exports = {getUniqueFileName}