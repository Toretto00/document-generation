/**
 * NAME: demos.js
 * AUTH: Brent Ely (https://github.com/gitbrent/)
 * DESC: Common test/demo slides for all library features
 * DEPS: Used by various demos (./demos/browser, ./demos/node, etc.)
 * VER.: 3.12.0
 * BLD.: 20230319
 */

const { COMPRESS, CUST_NAME } = require('./enums.js')
const { createMasterSlides, testSlideBackgrounds } = require('./masters.js')
const { genSlides_Chart } = require('./demo_chart.js')
const { genSlides_Image } = require('./demo_image.js')
const { genSlides_Master } = require('./demo_master.js')
const { genSlides_Media } = require('./demo_media.js')
const { genSlides_Shape } = require('./demo_shape.js')
const { genSlides_Table } = require('./demo_table.js')
const { genSlides_Text } = require('./demo_text.js')

const DEPRECATED_TEST_MODE = false

// ==================================================================================================================

function runEveryTest(pptxgen) {
  return execGenSlidesFuncs(
    ['Master', 'Chart', 'Image', 'Media', 'Shape', 'Text', 'Table'],
    pptxgen,
  )
}

function execGenSlidesFuncs(type, pptxgen) {
  // STEP 1: Instantiate new PptxGenJS object
  let pptx = typeof PptxGenJS !== 'undefined' ? new PptxGenJS() : new pptxgen()

  // STEP 2: Set Presentation props (as QA test only - these are not required)
  pptx.title = 'PptxGenJS Test Suite Presentation'
  pptx.subject = 'PptxGenJS Test Suite Export'
  pptx.author = 'Brent Ely'
  pptx.company = CUST_NAME
  pptx.revision = '15'

  // STEP 3: Set layout
  pptx.layout = 'LAYOUT_WIDE'

  // STEP 4: Create Master Slides
  createMasterSlides(pptx)

  // STEP 5: Run requested test
  let arrTypes = typeof type === 'string' ? [type] : type
  arrTypes.forEach((type) => {
    if (type === 'Master') {
      genSlides_Master(pptx)
      if (DEPRECATED_TEST_MODE) testSlideBackgrounds(pptx)
    } else if (type === 'Chart') genSlides_Chart(pptx)
    else if (type === 'Image') genSlides_Image(pptx)
    else if (type === 'Media') genSlides_Media(pptx)
    else if (type === 'Shape') genSlides_Shape(pptx)
    else if (type === 'Table') genSlides_Table(pptx)
    else if (type === 'Text') genSlides_Text(pptx)
  })

  // LAST: Export Presentation
  return pptx.writeFile({
    fileName: `PptxGenJS_Demo_${type}_${new Date().toISOString().replace(/\D/gi, '')}`,
    compression: COMPRESS,
  })
}

module.exports = {
  runEveryTest,
  execGenSlidesFuncs,
}
