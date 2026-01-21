const puppeteer = require('puppeteer')
const fs = require('fs')
const handlebars = require('handlebars')
const path = require('path')
const {createDir} = require("../../utils/utils");
const md = require('markdown-it')({breaks: true})
const {
    shortListElement,
    longListElement,
    tableElement,
    columnListElement,
    paragraphElement,
    complexTableElement,
} = require('./PdfElementGeneration')
const {getUniqueFileName} = require('../FileNameFormat')
const {compileKeyObject} = require('../KeyObjectFormat')
const {modifyClaims} = require('../DraftCompiler')
const {pluralize} = require('../Pluralize')

async function generatePDF(fileName, data, draftStyle = false) {
    console.log("Got called generatePDF: ", fileName)
    try {
        let {Sections, ...coverPage} = data

        coverPage = compileKeyObject(coverPage)

        const FTOTemplate = templateCompile('FTO-template')

        data.CoverImageBase64 = imageEncoding(
            'public/images/cover-background-image.png'
        )
        data.ContentImageBase64 = imageEncoding(
            'public/images/content-background-image.png'
        )

        const FTOHtml = FTOTemplate({
            Sections,
            coverPage,
            CoverImageBase64: data.CoverImageBase64,
            ContentImageBase64: data.ContentImageBase64,
        })

        const browser = await puppeteer.launch({
            headless: true,
            defaultViewport: null,
            // executablePath: '/usr/bin/chromium-browser',  // required to launch chromium in vm
            args: ['--no-sandbox', '--disable-setuid-sandbox'],
            // headless: false,
        })

        const FTOPage = await browser.newPage()

        await FTOPage.setContent(FTOHtml, {
            waitUntil: 'networkidle0',
        })

        await FTOPage.evaluate((draftStyle) => {
            const pageHeight = !draftStyle ? 1123 : 1056
            const content = document.querySelector('#content')
            const sections = Array.from(content.querySelectorAll('.section'))

            let currentPage = document.createElement('div')
            currentPage.classList.add('page')
            currentPage.classList.add(draftStyle ? 'page-draft' : 'page-normal')
            content.innerHTML = ''
            content.appendChild(currentPage)

            sections.forEach((section) => {
                const sectionType = section.dataset.type
                const sectionClone = section.cloneNode(true)

                if (sectionType === 'page_separator') {
                    currentPage = createNewPage()
                    return
                }

                const title = sectionClone.querySelector('.title')
                const description = sectionClone.querySelector('.description')
                const hasDirectContent = Array.from(sectionClone.children).some(
                    (child) =>
                        !child.classList.contains('title') &&
                        !child.classList.contains('description') &&
                        child.textContent.trim()
                )
                const hasChildren =
                    section.Children && section.Children.length > 0

                if (title && !description && !hasDirectContent && hasChildren) {
                    const tempContainer = document.createElement('div')
                    tempContainer.appendChild(title.cloneNode(true))
                    currentPage.appendChild(tempContainer)

                    if (currentPage.offsetHeight > pageHeight - 150) {
                        currentPage.removeChild(tempContainer)
                        currentPage = createNewPage()
                    } else {
                        currentPage.removeChild(tempContainer)
                    }

                    currentPage.appendChild(sectionClone)
                    return
                }

                const tempContainer = document.createElement('div')
                if (title) tempContainer.appendChild(title.cloneNode(true))
                currentPage.appendChild(tempContainer)

                const remainingSpace = pageHeight - currentPage.offsetHeight
                if (remainingSpace < 100) {
                    currentPage.removeChild(tempContainer)
                    currentPage = createNewPage()
                    currentPage.appendChild(sectionClone)
                } else {
                    currentPage.removeChild(tempContainer)
                    currentPage.appendChild(sectionClone)
                }

                if (currentPage.offsetHeight > pageHeight) {
                    currentPage.removeChild(sectionClone)
                    const paragraphsToHandle =
                        findParagraphsToHandle(sectionClone)

                    if (paragraphsToHandle.length > 0) {
                        splitSectionWithParagraphs(
                            sectionClone,
                            currentPage,
                            paragraphsToHandle
                        )
                    } else {
                        switch (sectionType) {
                            case 'short_list':
                                splitShortList(sectionClone, currentPage)
                                break
                            case 'long_list':
                                splitLongList(sectionClone, currentPage)
                                break
                            case 'table':
                            case 'table_color':
                            case 'complex_table':
                                splitTableContent(sectionClone, currentPage)
                                break
                            default:
                                currentPage = createNewPage()
                                currentPage.appendChild(sectionClone)
                        }
                    }
                }

                currentPage = content.querySelector('.page:last-child')
            })

            function splitShortList(section, currentPage) {
                const title = section.querySelector('.title')
                const description = section.querySelector('.description')
                const list = section.querySelector('.short-list')
                if (!list) return

                const gridStyle =
                    list.style.gridTemplateColumns ||
                    window.getComputedStyle(list).gridTemplateColumns
                if (gridStyle.includes('repeat(')) {
                    const match = gridStyle.match(/repeat\((\d+)/)
                    if (match && match[1]) {
                        columnsCount = parseInt(match[1]) || 2
                    }
                }

                let newSection = createSectionWithContent(
                    section,
                    title,
                    description
                )
                currentPage.appendChild(newSection)

                let currentList = document.createElement('div')
                currentList.setAttribute('class', list.getAttribute('class'))
                currentList.style.gridTemplateColumns = `repeat(${columnsCount}, 1fr)`

                let container = description
                    ? newSection.querySelector('.description')
                    : newSection
                container.appendChild(currentList)

                const items = Array.from(list.querySelectorAll('li'))
                let currentRow = []

                if (currentPage.offsetHeight > pageHeight - 100) {
                    currentPage.removeChild(newSection)
                    currentPage = createNewPage()
                    newSection = createSectionWithContent(
                        section,
                        title,
                        description
                    )
                    currentPage.appendChild(newSection)
                    container = description
                        ? newSection.querySelector('.description')
                        : newSection
                    currentList = document.createElement('div')
                    currentList.setAttribute(
                        'class',
                        list.getAttribute('class')
                    )
                    currentList.style.gridTemplateColumns = `repeat(${columnsCount}, 1fr)`
                    container.appendChild(currentList)
                }

                for (let i = 0; i < items.length; i++) {
                    const item = items[i].cloneNode(true)
                    currentRow.push(item)

                    if (
                        currentRow.length === columnsCount ||
                        i === items.length - 1
                    ) {
                        currentRow.forEach((rowItem) =>
                            currentList.appendChild(rowItem)
                        )

                        if (currentPage.offsetHeight > pageHeight) {
                            currentRow.forEach(() =>
                                currentList.removeChild(currentList.lastChild)
                            )

                            currentPage = createNewPage()
                            newSection = createSectionWithContent(
                                section,
                                null,
                                null
                            )
                            currentPage.appendChild(newSection)

                            currentList = document.createElement('div')
                            currentList.setAttribute(
                                'class',
                                list.getAttribute('class')
                            )
                            currentList.style.gridTemplateColumns = `repeat(${columnsCount}, 1fr)`
                            newSection.appendChild(currentList)

                            currentRow.forEach((rowItem) =>
                                currentList.appendChild(rowItem)
                            )
                        }
                        currentRow = []
                    }
                }
            }

            function splitLongList(section, currentPage) {
                const title = section.querySelector('.title')
                const description = section.querySelector('.description')
                const list = section.querySelector('.long-list')
                if (!list) return

                let newSection = createSectionWithContent(
                    section,
                    title,
                    description
                )
                currentPage.appendChild(newSection)

                let currentList = document.createElement('ul')
                currentList.setAttribute('class', list.getAttribute('class'))

                let container = description
                    ? newSection.querySelector('.description')
                    : newSection
                container.appendChild(currentList)

                const items = Array.from(list.querySelectorAll('li'))

                if (currentPage.offsetHeight > pageHeight - 100) {
                    currentPage.removeChild(newSection)
                    currentPage = createNewPage()
                    newSection = createSectionWithContent(
                        section,
                        title,
                        description
                    )
                    currentPage.appendChild(newSection)
                    container = description
                        ? newSection.querySelector('.description')
                        : newSection
                    currentList = document.createElement('ul')
                    currentList.setAttribute(
                        'class',
                        list.getAttribute('class')
                    )
                    container.appendChild(currentList)
                }

                let isFirstPage = true
                let currentItemCount = 0
                let lastAddedItem = null

                for (let i = 0; i < items.length; i++) {
                    const item = items[i].cloneNode(true)

                    if (lastAddedItem) {
                        lastAddedItem.style.marginBottom = ''
                    }

                    currentList.appendChild(item)
                    lastAddedItem = item
                    currentItemCount++

                    if (i === items.length - 1) {
                        item.style.marginBottom = '0'
                    }

                    if (currentPage.offsetHeight > pageHeight) {
                        currentList.removeChild(item)
                        lastAddedItem = currentList.lastElementChild
                        currentItemCount--

                        if (isFirstPage && currentItemCount <= 2) {
                            currentPage.removeChild(newSection)
                            currentPage = createNewPage()
                            newSection = createSectionWithContent(
                                section,
                                title,
                                description
                            )
                            currentPage.appendChild(newSection)
                            container = description
                                ? newSection.querySelector('.description')
                                : newSection
                            currentList = document.createElement('ul')
                            currentList.setAttribute(
                                'class',
                                list.getAttribute('class')
                            )
                            container.appendChild(currentList)
                            currentItemCount = 0
                            lastAddedItem = null
                            i--
                            continue
                        }

                        if (lastAddedItem) {
                            lastAddedItem.style.marginBottom = '0'
                        }

                        currentPage = createNewPage()
                        newSection = createSectionWithContent(
                            section,
                            null,
                            null
                        )
                        currentPage.appendChild(newSection)

                        currentList = document.createElement('ul')
                        currentList.setAttribute(
                            'class',
                            list.getAttribute('class')
                        )
                        newSection.appendChild(currentList)
                        currentList.appendChild(item)
                        lastAddedItem = item
                        currentItemCount = 1

                        if (i < items.length - 1) {
                            item.style.marginBottom = ''
                        } else {
                            item.style.marginBottom = '0'
                        }
                    }

                    isFirstPage = false
                }

                if (lastAddedItem) {
                    lastAddedItem.style.marginBottom = '0'
                }
            }

            function splitTableContent(section, currentPage) {
                const title = section.querySelector('.title')
                const description = section.querySelector('.description')
                const table = section.querySelector('table')
                if (!table) return

                if (!document.getElementById('table-split-styles')) {
                    const style = document.createElement('style')
                    style.id = 'table-split-styles'
                    style.textContent = `
                        table.consistent-table {
                            table-layout: auto !important;
                            width: 100% !important;
                            border-collapse: collapse !important;
                        }
                        table.consistent-table th,
                        table.consistent-table td {
                            white-space: normal !important;
                        }
                        .collapsed-header {
                            visibility: collapse !important;
                            position: absolute;
                            z-index: -100;
                        }
                    `
                    document.head.appendChild(style)
                }

                let columnWidths = []

                function captureColumnWidths(table) {
                    const cells = table.querySelector('tr').cells
                    return Array.from(cells).map(
                        (cell) => window.getComputedStyle(cell).width
                    )
                }

                function createNewTable(isFirstTable = false) {
                    const newTable = table.cloneNode(false)
                    newTable.classList.add('consistent-table')
                    newTable.style.width = '100%'

                    const header = headerRow.cloneNode(true)
                    if (!isFirstTable) {
                        header.classList.add('collapsed-header')
                        Array.from(header.cells).forEach((cell, index) => {
                            if (columnWidths[index]) {
                                cell.style.width = columnWidths[index]
                            }
                        })
                    }
                    newTable.appendChild(header)
                    return newTable
                }

                let newSection = createSectionWithContent(
                    section,
                    title,
                    description
                )
                currentPage.appendChild(newSection)

                const rows = Array.from(table.querySelectorAll('tr'))
                if (rows.length === 0) return

                const headerRow = rows[0]
                const bodyRows = rows.slice(1)

                let currentTable = createNewTable(true)
                newSection.appendChild(currentTable)

                if (bodyRows.length > 0) {
                    currentTable.appendChild(bodyRows[0].cloneNode(true))
                    columnWidths = captureColumnWidths(currentTable)
                    if (bodyRows.length === 1) {
                        if (currentPage.offsetHeight > pageHeight - 100) {
                            currentPage.removeChild(newSection)
                            currentPage = createNewPage()

                            newSection = createSectionWithContent(
                                section,
                                title,
                                description
                            )
                            currentPage.appendChild(newSection)

                            currentTable = createNewTable(false)
                            newSection.appendChild(currentTable)
                            const newRow = bodyRows[0].cloneNode(true)
                            Array.from(newRow.cells).forEach((cell, index) => {
                                if (columnWidths[index]) {
                                    cell.style.width = columnWidths[index]
                                }
                            })
                            currentTable.appendChild(newRow)
                            return
                        }
                        return
                    }
                    currentTable.removeChild(currentTable.lastChild)
                }

                if (currentPage.offsetHeight > pageHeight) {
                    currentPage.removeChild(newSection)
                    currentPage = createNewPage()

                    newSection = createSectionWithContent(
                        section,
                        title,
                        description
                    )
                    currentPage.appendChild(newSection)

                    currentTable = createNewTable(false)
                    newSection.appendChild(currentTable)
                }

                let isFirstPage = true
                let currentRowCount = 0

                for (let i = 0; i < bodyRows.length; i++) {
                    const newRow = bodyRows[i].cloneNode(true)
                    Array.from(newRow.cells).forEach((cell, index) => {
                        if (columnWidths[index]) {
                            cell.style.width = columnWidths[index]
                        }
                    })
                    currentTable.appendChild(newRow)
                    currentRowCount++

                    if (currentPage.offsetHeight > pageHeight) {
                        currentTable.removeChild(currentTable.lastChild)
                        currentRowCount--

                        if (isFirstPage && currentRowCount <= 2) {
                            currentPage.removeChild(newSection)
                            currentPage = createNewPage()

                            newSection = createSectionWithContent(
                                section,
                                title,
                                description
                            )
                            currentPage.appendChild(newSection)

                            currentTable = createNewTable(false)
                            newSection.appendChild(currentTable)

                            currentRowCount = 0
                            i--
                            continue
                        }

                        currentPage = createNewPage()
                        newSection = createSectionWithContent(
                            section,
                            null,
                            null
                        )
                        currentPage.appendChild(newSection)

                        currentTable = createNewTable(false)
                        newSection.appendChild(currentTable)
                        const nextRow = newRow.cloneNode(true)
                        Array.from(nextRow.cells).forEach((cell, index) => {
                            if (columnWidths[index]) {
                                cell.style.width = columnWidths[index]
                            }
                        })
                        currentTable.appendChild(nextRow)
                        currentRowCount = 1
                    }

                    isFirstPage = false
                }
            }

            function findParagraphsToHandle(section) {
                const allParagraphs = Array.from(section.querySelectorAll('p'))
                return allParagraphs.filter((p) => {
                    const isInTable = !!p.closest('table')
                    const isInDescription = !!p.closest('.description')
                    const isDirectChild = p.parentElement === section
                    return !isInTable && (isInDescription || isDirectChild)
                })
            }

            function splitSectionWithParagraphs(
                section,
                currentPage,
                paragraphs
            ) {
                const title = section.querySelector('.title')
                const description = section.querySelector('.description')
                const sectionType = section.dataset.type
                const minContentHeight = 100

                let newSection = createSectionWithContent(section, title, null)
                currentPage.appendChild(newSection)

                let currentContainer = newSection
                let descriptionContainer = null

                function splitParagraphContent(p, container) {
                    const maxWidth = draftStyle ? 576 : 553.92

                    let currentP = p.cloneNode(false)
                    container.appendChild(currentP)

                    const tempDiv = document.createElement('div')
                    tempDiv.innerHTML = p.innerHTML
                    const sentences = tempDiv.innerHTML.split(
                        /(?<=\.|\!|\?)\s+(?=[^<>]*(?:<|$))/
                    )
                    let currentContent = []

                    function measureText(text, element) {
                        const testP = element.cloneNode(false)
                        const style = window.getComputedStyle(element)

                        testP.style.cssText = style.cssText
                        testP.style.width = style.width
                        testP.style.visibility = 'hidden'
                        testP.style.position = 'absolute'
                        testP.style.whiteSpace = 'pre-wrap'

                        testP.innerHTML = text
                        container.appendChild(testP)

                        const measurements = {
                            width: testP.offsetWidth,
                            height: testP.offsetHeight,
                            lineHeight: parseInt(style.lineHeight),
                            lines: Math.ceil(
                                testP.offsetHeight / parseInt(style.lineHeight)
                            ),
                        }

                        container.removeChild(testP)
                        return measurements
                    }

                    function findOptimalBreak(text, nextSentence) {
                        const words = nextSentence.split(/\s+/)
                        let bestFit = ''
                        let remaining = nextSentence

                        for (let i = 0; i < words.length; i++) {
                            const testLine =
                                text + ' ' + words.slice(0, i + 1).join(' ')
                            const metrics = measureText(testLine, currentP)

                            if (metrics.width > maxWidth * 0.98) {
                                remaining = words.slice(i).join(' ')
                                break
                            }

                            bestFit = words.slice(0, i + 1).join(' ')
                            if (i === words.length - 1) {
                                remaining = ''
                            }
                        }

                        return {
                            addedText: bestFit ? text + ' ' + bestFit : text,
                            remaining: remaining,
                        }
                    }

                    for (let i = 0; i < sentences.length; i++) {
                        const sentence = sentences[i].trim()
                        if (!sentence) continue

                        const previousContent = currentContent.join(' ')
                        currentContent.push(sentence)
                        currentP.innerHTML = currentContent.join(' ')

                        if (currentPage.offsetHeight > pageHeight) {
                            currentContent.pop()
                            currentP.innerHTML = previousContent

                            const {addedText, remaining} = findOptimalBreak(
                                previousContent,
                                sentence
                            )
                            currentP.innerHTML = addedText

                            currentPage = createNewPage()
                            const newSection = createSectionWithContent(
                                section,
                                null,
                                null
                            )
                            currentPage.appendChild(newSection)

                            if (container.classList.contains('description')) {
                                const descriptionContainer =
                                    document.createElement('div')
                                descriptionContainer.setAttribute(
                                    'class',
                                    'description'
                                )
                                newSection.appendChild(descriptionContainer)
                                container = descriptionContainer
                            } else {
                                container = newSection
                            }

                            currentP = p.cloneNode(false)
                            container.appendChild(currentP)
                            currentContent = []

                            if (remaining) {
                                currentContent.push(remaining)
                                currentP.innerHTML = remaining
                            }

                            continue
                        }
                    }

                    return container
                }

                if (description) {
                    descriptionContainer = document.createElement('div')
                    descriptionContainer.setAttribute('class', 'description')
                    currentContainer.appendChild(descriptionContainer)

                    const descriptionParagraphs = Array.from(
                        description.querySelectorAll('p')
                    )
                    for (const p of descriptionParagraphs) {
                        descriptionContainer = splitParagraphContent(
                            p,
                            descriptionContainer
                        )
                    }
                }

                for (const p of paragraphs) {
                    if (p.closest('.description')) continue
                    currentContainer = splitParagraphContent(
                        p,
                        currentContainer
                    )
                }

                if (
                    descriptionContainer &&
                    !descriptionContainer.hasChildNodes()
                ) {
                    currentContainer.removeChild(descriptionContainer)
                }
                if (!newSection.hasChildNodes()) {
                    currentPage.removeChild(newSection)
                }

                return currentPage
            }

            function createNewPage() {
                const newPage = document.createElement('div')
                newPage.classList.add('page')
                newPage.classList.add(draftStyle ? 'page-draft' : 'page-normal')
                content.appendChild(newPage)
                return newPage
            }

            function createSectionWithContent(
                originalSection,
                title,
                description
            ) {
                const newSection = document.createElement('div')
                newSection.setAttribute(
                    'class',
                    originalSection.getAttribute('class')
                )
                newSection.setAttribute(
                    'data-type',
                    originalSection.dataset.type
                )

                if (title) {
                    newSection.appendChild(title.cloneNode(true))
                }

                if (description) {
                    newSection.appendChild(description.cloneNode(true))
                }

                return newSection
            }
        }, draftStyle)

        const destinationFolderPath = path.join("public", "files", "PDF")
        createDir(destinationFolderPath)

        let uniqueFileName = getUniqueFileName(destinationFolderPath, `${fileName}.pdf`)
        const filePath = `public/files/PDF/${uniqueFileName}`

        await FTOPage.setViewport({
            width: 794, // A4 width in pixels at 96 DPI
            height: 1123, // A4 height in pixels at 96 DPI
            deviceScaleFactor: 1,
        })

        await FTOPage.pdf({
            timeout: 120000,
            path: filePath,
            format: !draftStyle ? 'A4' : 'letter',
            printBackground: true,
        })

        console.log('PDF generated successfully!')

        await browser.close()

        return {
            ResponseCode: 1000,
            ResponseMessage: 'PDF Generated successfully!',
            Results: filePath,
        }
    } catch (error) {
        console.error('Error generating PDF:', error)
        return {
            ResponseCode: 2054,
            ResponseMessage: 'PDF Generated failed. Please try again!',
        }
    }
}

function imageEncoding(imagePathString) {
    return fs.readFileSync(path.resolve(imagePathString)).toString('base64')
}

function templateCompile(templateName) {
    const templatePath = path.join("src", "templates", `${templateName}.html`);
    const templateContent = fs.readFileSync(templatePath, "utf-8");

    handlebars.registerHelper('renderCover', function (coverPage) {
        let html = ''
        let title = ''
        let content = ''
        let reportedBy = ''
        Object.keys(coverPage).map((key) => {
            switch (key) {
                case 'Title':
                case 'Report Title':
                    title += `<h1 class="cover-title">${coverPage[key]}</h1>`
                    break
                case 'Reported By':
                    reportedBy += `<div class="cover-sign">
                          <p class="cover-meta-data">${key}</p>
                          <p class="sign-name">${coverPage[key]}</p>
                        </div>`
                    break
                default:
                    let keyLabel = key;
                    if (key === "Email") {
                        keyLabel = "Created By"
                    }
                    content += `<div class="meta-data-content">
                        <p>${keyLabel}</p>
                        <p class="meta-data-special-text">${coverPage[key]}</p>
                      </div>`
                    break
            }
        })

        html =
            title +
            '<div class="meta-data-contain">' +
            content +
            '</div>' +
            (reportedBy ? reportedBy : '<div class="meta-data-content"></div>')

        return new handlebars.SafeString(html)
    })

    handlebars.registerHelper('renderSection', function (section, options) {
        let html = `<div class="section" data-type="${section.Type}">`

        html += `<div class="title ${options === 'child-title' ? options : ''}" data-type="${section.Type}">${
            (section.Type === 'short_list' || section.Type === 'long_list') &&
            section.Data?.length > 1
                ? pluralize(section.Title)
                : section.Title
        }</div>`

        if (section.Description) {
            const modifiedDescription = modifyClaims(
                md.render(section.Description.replace('---', ''))
            ).replace(/<p>/g, '<p class="paragraph">')

            html += `<div class="description">${modifiedDescription}</div>`
        }

        switch (section.Type) {
            case 'short_list':
                const longestString = section.Data.reduce(
                    (longest, current) =>
                        current.length > longest.length ? current : longest,
                    ''
                )
                html = shortListElement(
                    section,
                    html,
                    longestString.length < 45 ? 4 : 2
                )
                break
            case 'long_list':
                html += longListElement(section.Data, html)
                break
            case 'table':
                html = tableElement(section, html)
                break
            case 'table_color':
                html = tableElement(section, html, true)
                break
            case 'column_list':
                html = columnListElement(section, html)
                break
            case 'paragraph':
                html += paragraphElement(
                    section.Data.Data ? section.Data.Data : section.Data,
                    section.Data.Styles && section.Data.Styles
                )
                break
            case 'complex_table':
                html = complexTableElement(section, html)
                break
            default:
                break
        }

        html += '</div>'

        if (section.Children) {
            section.Children.forEach((child) => {
                html += handlebars.helpers.renderSection(child, 'child-title')
            })
        }

        return new handlebars.SafeString(html)
    })

    return handlebars.compile(templateContent)
}

module.exports = {generatePDF}
