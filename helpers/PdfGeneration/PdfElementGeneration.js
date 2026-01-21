const {compileKeyObject} = require('../KeyObjectFormat')

function shortListElement(section, html, numberOfColumns) {
    html += `<div class="short-list" style="grid-template-columns: repeat(${numberOfColumns}, 1fr)">`
    section.Data.forEach((item) => {
        html += `<li>${item}</li>`
    })
    html += '</div>'
    return html
}

function longListElement(data) {
    let html = '<ul class="long-list">'
    data.forEach((item) => {
        html += `<li>${item}</li>`
    })
    html += '</ul>'
    return html
}

function tableElement(section, html, color) {
    html += '<table class="table"><thead><tr><th>No.</th>'

    if (!section.ColumnInfoList) {
        let ColumnInfoList = []

        Object.keys(section.Data[0]).forEach((key) => {
            ColumnInfoList.push({
                ColumnName: key,
            })
        })
        Object.keys(compileKeyObject(section.Data[0])).forEach((key, index) => {
            ColumnInfoList[index].DisplayName = key
        })
        section.ColumnInfoList = ColumnInfoList
    }

    Object.keys(section.ColumnInfoList).forEach((key) => {
        html += `<th>${section.ColumnInfoList[key].DisplayName}</th>`
    })

    html += '</tr></thead><tbody>'
    section.Data.forEach((row, index) => {
        html += `<tr><td>${index + 1}.</td>`
        section.ColumnInfoList.forEach((item, index) => {
            if (index === 0 && color)
                html += `<td class="table-cell-color">${typeof row[item.ColumnName] === 'string' ? row[item.ColumnName] : longListElement(row[item.ColumnName])}</td>`
            else
                html += `<td>${typeof row[item.ColumnName] === 'string' ? row[item.ColumnName] : longListElement(row[item.ColumnName])}</td>`
        })
        html += '</tr>'
    })
    html += '</tbody></table>'
    return html
}

function columnListElement(section, html) {
    section.Data.forEach((item) => {
        html += `<div class="column-list"><div class="column-list-name">${item.Name}</div><div class="column-list-data"><ul class="details">`
        const obj = compileKeyObject(item.Data)
        for (let key in obj) {
            html += `<li><span>${key}</span><div>${obj[key]}</div></li>`
        }
        html += '</ul></div></div>'
    })
    return html
}

function paragraphElement(section, styles) {
    const defaultStyles = {
        Color: '#555555',
        Font: 'Roboto',
        FontSize: 8,
        Alignment: 'both',
        Bullet: false,
    }

    const paragraphStyles = {...defaultStyles, ...styles}

    function getStyleString(itemStyles) {
        return {
            backgroundColor: itemStyles?.Fill || '#ffffff',
            color: itemStyles?.Color,
            fontFamily: itemStyles?.Font,
            fontSize: itemStyles?.FontSize ? `${itemStyles.FontSize}px` : null,
            textDecoration: itemStyles?.Underline ? 'underline' : null,
        }
    }

    function wrapText(text, styles) {
        if (!styles) return text
        return [
            styles.Bold && '<b>',
            styles.Italics && '<i>',
            styles.Underline && '<u>',
            text,
            styles.Underline && '</u>',
            styles.Italics && '</i>',
            styles.Bold && '</b>',
        ]
            .filter(Boolean)
            .join('')
    }

    return section
        .map((paragraph) => {
            const paragraphAlign =
                paragraphStyles.Alignment === 'both'
                    ? 'justify'
                    : paragraphStyles.Alignment
            const spans = paragraph
                .map((item) => {
                    const styles = getStyleString(item.Styles)
                    const styleAttrs = Object.entries(styles)
                        .filter(([_, value]) => value !== null)
                        .map(([key, value]) => `${key}: ${value}`)
                        .join('; ')

                    const className = item.HighLight ? 'class="highlight"' : ''
                    return `<span ${className} style="${styleAttrs}">${wrapText(item.Text, item.Styles)}</span>`
                })
                .join('')

            return `<p class="paragraph" style="text-align: ${paragraphAlign}; background-color: ${paragraphStyles.Fill || '#ffffff'}; font-size: ${paragraphStyles.FontSize}px">${spans}</p>`
        })
        .join('')
}

function complexTableElement(section, html) {
    html += '<table class="table"><thead><tr><th>No.</th>'
    section.ColumnInfoList.forEach((info) => {
        html += `<th>${info.DisplayName}</th>`
    })

    html += '</tr></thead><tbody>'
    section.Data.forEach((row, index) => {
        html += `<tr><td>${index + 1}.</td>`
        section.ColumnInfoList.forEach((eachColumnInfo, index) => {
            let columnName = eachColumnInfo.ColumnName;
            let item = row[columnName] ? row[columnName] : []
            html += `<td>`
            switch (eachColumnInfo.Type) {
                case 'highlight_paragraph':
                    html += paragraphElement(
                        item.Data ? item.Data : item,
                        item.Styles && item.Styles
                    )
                    break
                case 'multiple_components':
                    item.forEach((value) => {
                        if (value.Type === 'highlight_paragraph') {
                            html += paragraphElement(value.Data, value.Styles)
                        } else if (value.Type === 'image') {
                            html += imageElement(value.Data.Source)
                        } else if (value.Type === 'hyperlink') {
                            html += hyperLinkElement(value.Data)
                        }
                    })
                    break
                case '':
                    html += "<p style='display: flex; align-items: center'>"
                    if (item.IconBefore === 'Warning') {
                        html +=
                            '<i class="fa-solid fa-triangle-exclamation" style="color: #FFD43B;"></i>'
                    }
                    html += `<span class="warning">${item.Text}</span>`
                    if (item.IconAfter === 'Info') {
                        html +=
                            '<i class="fa-solid fa-circle-info" style="color: #74C0FC;"></i>'
                    }
                    html += '</p>'
                    break
                default:
                    break
            }
            html += `</td>`
        })
        html += '</tr>'
    })
    html += '</tbody></table>'

    return html
}

function imageElement(value) {
    let html = ''
    html += `<img src="${value}" alt="image"></br>`
    return html
}

function hyperLinkElement(value) {
    let html = ''
    html += `<a href="${value.Url}" target="_blank">${value.Text}</a>`
    return html
}

module.exports = {
    shortListElement,
    longListElement,
    tableElement,
    columnListElement,
    paragraphElement,
    complexTableElement,
}
