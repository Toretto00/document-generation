const fs = require('fs')

const {
    getTitleAndTextArrFromDescription,
} = require('./getTitleAndTextArrFromDescription')

function patentCompiler(data) {
    const result = {
        Sections: [],
    }
    Object.keys(data).forEach((key) => {
        if (
            [
                'ApplicationNumber',
                'Country',
                'FiledDate',
                'PatentID',
                'PriorityDate',
                'PublishedDate',
                'Status',
                'Title',
            ].includes(key)
        ) {
            result[key] = data[key]
        } else {
            switch (key) {
                case 'Abstract':
                    result['Sections'].push(sectionCompiler(key, data[key]))
                    break
                case 'Assignee':
                case 'CPC':
                case 'Inventor':
                case 'IPC':
                    result['Sections'].push(
                        sectionCompiler(key, data[key], 'short_list')
                    )
                    break
                case 'Claims':
                    result['Sections'].push(
                        sectionCompiler(key, data[key], 'long_list')
                    )
                    break
                case 'Description':
                    result['Sections'].push(
                        sectionCompiler(key, data[key], 'parent')
                    )
                    break
                default:
                    break
            }
        }
    })

    return result
}

function sectionCompiler(key, data, type) {
    const resultObj = { Title: key }
    switch (type) {
        case 'long_list':
            resultObj['Data'] = splitStringLongList(data)
            resultObj['Type'] = type
            break
        case 'short_list':
            resultObj['Data'] = data.split(';')
            resultObj['Type'] = type
            break
        case 'parent':
            resultObj['Children'] = getTitleAndTextArrFromDescription(data)
            break
        default:
            resultObj['Description'] = data
            break
    }
    return resultObj
}

function splitStringLongList(str) {
    // Regular expression to match the pattern: space, digit, and a dot after the digit
    const regex = / (?=\d+\.)/

    // Split the string based on this pattern
    return str.split(regex)
}

module.exports = { patentCompiler }
