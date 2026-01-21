const express = require('express')
const bodyParser = require('body-parser')
const { generatePDF } = require('../helpers/PdfGeneration/PdfGeneration')
const { textFileGeneration } = require('../helpers/TxtGeneration/TextFileGeneration')
const { generateDocx } = require('../helpers/DocxGeneration/DocxGeneration')
const { generateXlsx } = require('../helpers/XlsxGeneration/XlsxGeneration')
const { generatePptx } = require('../helpers/PptxGeneration/PptxGeneration')
const { patentCompiler } = require('../helpers/PatentCompiler')
const { draftCompiler, convertIntoParagraph } = require('../helpers/DraftCompiler')
const cors = require('cors')
let app = express()

app.use(bodyParser.json({ limit: '10mb' }))

app.use(
  cors({
    origin: 'http://localhost:3000',
    methods: ['GET', 'POST', 'PUT', 'DELETE'],
    allowedHeaders: ['Content-Type', 'Authorization'],
  }),
)

app.post('/pdf-generation', async function (request, response) {
  let {
    FileName,
    Data,
    CoverPage,
    BackgroundImage,
    TemplateSize,
    PageMargin,
    FontFamily,
    PageNumber,
    Header,
  } = request.body

  let pageSettings = {
    coverPage: CoverPage,
    backgroundImage: BackgroundImage,
    templateSize: TemplateSize,
    pageMargin: PageMargin,
    fontFamily: FontFamily,
    pageNumber: PageNumber,
    header: Header,
  }

  if (request.body.Type === 'patent_info') {
    Data = patentCompiler(Data)
  } else if (request.body.Type === 'draft_result') {
    Data = draftCompiler(Data)
    Data.Title = 'Draft Result'
  }

  try {
    const result = await generatePDF(
      FileName,
      Data,
      pageSettings,
      request.body.Type === 'draft_result',
    )
    if (result.ResponseCode !== 1000) {
      response.status(500)
      response.send({
        ResponseCode: 2054,
        ResponseMessage: 'PDF Generated failed. Please try again!',
      })
      return
    }
    response.status(200)
    response.send(result)
  } catch (error) {
    console.error('Error generating PDF:', error)
  }
})

app.post('/docx-generation', async function (request, response) {
  let {
    FileName,
    Data,
    CoverPage,
    CoverBackgroundImgKey,
    BackgroundImage,
    BodyBackgroundImgKey,
    TemplateSize,
    PageMargin,
    FontFamily,
    Spacing,
    PageNumber,
    Header,
    PageOrientation,
    CustomHeader,
  } = request.body

  let pageSettings = {
    coverPage: CoverPage,
    coverBackgroundImgKey: CoverBackgroundImgKey,
    backgroundImage: BackgroundImage,
    bodyBackgroundImgKey: BodyBackgroundImgKey,
    templateSize: TemplateSize,
    pageMargin: PageMargin,
    fontFamily: FontFamily,
    spacing: Spacing,
    pageNumber: PageNumber,
    header: Header,
    pageOrientation: PageOrientation,
    customHeader: CustomHeader,
  }

  if (request.body.Type === 'patent_info') {
    Data = patentCompiler(Data)
  } else if (request.body.Type === 'draft_result') {
    Data = draftCompiler(Data)
    Data.Title = 'Draft Result'
    Data = convertIntoParagraph(Data)
  }

  try {
    const result = await generateDocx(
      FileName,
      Data,
      pageSettings,
      request.body.Type === 'draft_result',
    )
    if (result.ResponseCode !== 1000) {
      response.status(500)
      response.send({
        ResponseCode: 2054,
        ResponseMessage: 'DOCX Generated failed. Please try again!',
      })
      return
    }

    // Send the file content
    const path = require('path')
    const absolutePath = path.resolve(result.Results)
    response.sendFile(absolutePath)
  } catch (error) {
    console.error('Error generating DOCX:', error)
    response.status(500).send('Error generating DOCX')
  }
})

app.post('/txt-generation', async function (request, response) {
  const { FileName, Data } = request.body

  try {
    const result = textFileGeneration(FileName, Data)
    if (result.ResponseCode !== 1000) {
      response.status(500)
      response.send({
        ResponseCode: 2054,
        ResponseMessage: 'TXT Generated failed. Please try again!',
      })
      return
    }
    response.status(200)
    response.send(result)
  } catch (error) {
    console.error('Error generating TXT:', error)
  }
})

app.post('/xlsx-generation', async function (request, response) {
  const { FileName, Data } = request.body
  try {
    const result = await generateXlsx(FileName, Data)
    if (result.ResponseCode !== 1000) {
      response.status(500)
      response.send({
        ResponseCode: 2054,
        ResponseMessage: 'XLSX Generated failed. Please try again!',
      })
      return
    }
    response.status(200)
    response.send(result)
  } catch (error) {
    console.error('Error generating XLSX:', error)
    response.status(500).send('Error generating XLSX')
  }
})

app.post('/pptx-generation', async function (request, response) {
  const { FileName, Data } = request.body
  try {
    const result = await generatePptx(FileName, Data)
    if (result.ResponseCode !== 1000) {
      response.status(500)
      response.send({
        ResponseCode: 2054,
        ResponseMessage: 'PPTX Generated failed. Please try again!',
      })
      return
    }
    response.status(200)
    response.send(result)
  } catch (error) {
    console.error('Error generating PPTX:', error)
    response.status(500).send('Error generating PPTX')
  }
})

app.listen(3001)
