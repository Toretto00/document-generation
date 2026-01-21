const fs = require('fs');
const path = require('path');

const {getUniqueFileName} = require('../FileNameFormat')
const {compileKeyObject} = require('../KeyObjectFormat');
const {formatTable} = require('./TxtElementGeneration');

// Function to format cover page
const formatCoverPage = (coverData) => {
    let coverContent = `*** ${coverData.ReportTitle.toUpperCase()} ***\n\n`;
    coverContent += `Date: ${coverData.Date}\n`;
    coverContent += `Submitted To: ${coverData.SubmittedTo}\n`;
    coverContent += `Email: ${coverData.Email}\n`;
    coverContent += `Client Reference: ${coverData.ClientReference}\n`;
    coverContent += `Reported By: ${coverData.ReportedBy}\n\n\n`;
    return coverContent;
};

// Recursive function to format sections
const formatSection = (section, indent = '') => {
    let sectionContent = '';

    // Title and description
    if(section.Title)
        if(indent.includes('\t'))
            sectionContent += `${indent}* ${section.Title} *\n\n`;
        else
            sectionContent += `${indent}** ${section.Title.toUpperCase()} **\n\n`;
    if (section.Description) {
        sectionContent += `${indent}${section.Description}\n\n`;
    }

    // Type-based content rendering
    if (section.Type) {
        switch (section.Type) {
            case 'long_list':
            case 'short_list':
                // sectionContent += `${indent}List:\n`;
                section.Data.forEach((item, index) => {
                    sectionContent += `\t${indent}${index + 1}. ${item}\n`;
                });
                sectionContent += '\n';
                break;

            case 'table':
            case 'table_color':
                sectionContent += `${indent}`;
                sectionContent += formatTable(section.Data);
                sectionContent += '\n';
                break;

            case 'column_list':
                section.Data.map((item, index) => {
                    sectionContent += `${indent}${item.Name}\n\n`;
                    const newObj = compileKeyObject(item.Data);
                    Object.keys(newObj).map((key) => {
                        sectionContent += `${indent}• ${key}: ${newObj[key]}\n`;
                    })
                    sectionContent += '\n';
                })
                break;

            case 'paragraph':
                section.Data.map((item, index) => {
                    sectionContent += `${indent}`;
                    item.map((item, index) => {
                        sectionContent += `${item.Text}`;
                    })
                    sectionContent += '\n';
                })
                sectionContent += '\n';
                break;

            default:
                // sectionContent += `${indent}Unsupported content type\n\n`;
        }
    }

    // Process children sections if any
    if (section.Children) {
        section.Children.forEach(child => {
            sectionContent += formatSection(child, indent + '\t');
        });
    }

    return sectionContent;
};

function textFileGeneration (fileName, data) {
    try {
        const {Sections, ...coverPage}  = data;

        // const sections = data.Sections
        // Initialize content
        let content = formatCoverPage(coverPage);

        // Format each section
        Sections.forEach(section => {
            content += formatSection(section);
        });

        // Define the file path
        let uniqueFileName = getUniqueFileName("output/TXT", `${fileName}.txt`)

        const filePath = path.join('output', 'TXT', uniqueFileName);

        // Write content to .txt file
        fs.writeFile(filePath, content, (err) => {
            if (err) {
                return {
                    ResponseCode:  2054,
                    ResponseMessage:  "TXT Generated failed. Please try again!",
                }
            }

            return {
                ResponseCode:  1000,
                ResponseMessage:  "TXT Generated successfully!",
                Results:filePath
            }
        });
        return {
            ResponseCode:  1000,
            ResponseMessage:  "TXT Generated successfully!",
            Results:filePath
        }
    } catch (error){
        console.error(error);
        return {
            ResponseCode:  2054,
            ResponseMessage:  "TXT Generated failed. Please try again!",
        }
    }
}

module.exports = {textFileGeneration};