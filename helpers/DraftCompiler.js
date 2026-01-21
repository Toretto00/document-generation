const md = require('markdown-it')({ breaks: true })

function draftCompiler(data) {
    const result = {
        Sections: [],
    }
    Object.keys(data).forEach((key) => {
        result['Sections'].push(sectionCompiler(key, data[key]))
    })

    return result
}

function sectionCompiler(key, data, type) {
    let resultObj = {}
    if (typeof data['DraftResultText'] === 'string') {
        resultObj = {
            Title: key.replace(/([A-Z])/g, ' $1').trim(),
            Description: data['DraftResultText'],
        }
    } else {
        resultObj = {
            Title: key.replace(/([A-Z])/g, ' $1').trim(),
        }
    }

    if (data['TableData']) {
        resultObj['Data'] = data['TableData']
        resultObj['ColumnInfoList'] = data['ColumnInfoList']
        resultObj['Type'] = 'table'
    }
    return resultObj
}

function modifyClaims(htmlString) {
    return htmlString.replace(
        /<h\d>.*?Claim (\d+).*?<\/h\d>\s*<p>/g,
        (match, claimNumber) => {
            return `<p>${claimNumber}. `
        }
    )
}

function convertIntoParagraph(data) {
    const { Sections, ...coverPage } = data
    let tempArr = []
    Sections.forEach((section) => {
        if (section.Description) {
            tempArr.push({
                Title: section.Title,
                Data: modifyClaims(md.render(section.Description))
                    .replace(/&quot;/g, '"')
                    .replace(/\n/g, '')
                    .split(/<[^>]+>/)
                    .filter(Boolean)
                    .map((item) => [{ Text: item }]),
                Styles: {
                    spaceAfter: 200,
                },
                Type: 'paragraph',
            })
        } else {
            tempArr.push(section)
        }
    })
    return {
        Sections: tempArr,
        ...coverPage,
    }
}

module.exports = { draftCompiler, modifyClaims, convertIntoParagraph }
