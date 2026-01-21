/**
 * enums_charts.js
 * enums (data) for chart demos
 */

// MISC

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('')
const MONS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
const QTRS = ['Q1', 'Q2', 'Q3', 'Q4']
//
const COLOR_RED = 'FF0000'
const COLOR_YLW = 'F2AF00'
const COLOR_GRN = '7AB800'
const COLOR_UNK = 'A9A9A9'
const COLOR_COMP = '4472C4'
const COLOR_CANC = '672C7E'
const COLORS_RYGU = [COLOR_RED, COLOR_YLW, COLOR_GRN, COLOR_COMP, COLOR_CANC, COLOR_UNK]
//
const COLORS_ACCENT = ['4472C4', 'ED7D31', 'FFC000', '70AD47'] // 1,2,4,6
const COLORS_SPECTRUM = [
  '56B4E4',
  '126CB0',
  '672C7E',
  'E92A31',
  'F06826',
  'E9AF1F',
  '51B747',
  '189247',
] // B-G spectrum wheel
const COLORS_CHART = [
  '003f5c',
  '0077b6',
  '084c61',
  '177e89',
  '3066be',
  '00a9b5',
  '58508d',
  'bc5090',
  'db3a34',
  'ff6361',
  'ffa600',
]
const COLORS_VIVID = ['ff595e', 'F38940', 'ffca3a', '8ac926', '1982c4', '5FBDE1', '6a4c93'] // (R, Y, G, B, P)

const dataChartPieStat = [
  {
    name: 'Project Status',
    labels: ['Red', 'Yellow', 'Green', 'Complete', 'Cancelled', 'Unknown'],
    values: [25, 5, 5, 5, 5, 5],
  },
]
const dataChartPieLocs = [
  {
    name: 'Sales by Location',
    labels: ['CN', 'DE', 'GB', 'MX', 'JP', 'IN', 'US'],
    values: [69, 35, 40, 85, 38, 99, 101],
  },
]
const dataChartBar3Series = [
  {
    name: 'Americas',
    labels: ['Phones', 'Laptops', 'Tablets', 'Desktops'],
    values: [1400, 2000, 2500, 3000],
  },
  {
    name: 'Asia',
    labels: ['Phones', 'Laptops', 'Tablets', 'Desktops'],
    values: [2000, 2800, 3200, 5000],
  },
  {
    name: 'Europe',
    labels: ['Phones', 'Laptops', 'Tablets', 'Desktops'],
    values: [1400, 2000, 3000, 3800],
  },
]
const arrDataLineStat = [
  { name: 'Red', labels: QTRS, values: [1, 3, 5, 7] },
  { name: 'Yellow', labels: QTRS, values: [5, 26, 32, 30] },
  { name: 'Green', labels: QTRS, values: [7, 52, 18, 67] },
  { name: 'Complete', labels: QTRS, values: [3, 5, 17, 1] },
]

const labels8Series = [
  'Product A',
  'Product B',
  'Product C',
  'Product D',
  'Product E',
  'Product F',
  'Product G',
]
const dataChartBar8Series = [
  { name: 'Strategy 1', labels: labels8Series, values: [100, 101, 140, 70, 54, 25, 100] },
  { name: 'Strategy 2', labels: labels8Series, values: [105, 140, 144, 152, 35, 100, 44] },
  { name: 'Strategy 3', labels: labels8Series, values: [120, 80, 160, 144, 20, 180, 60] },
  { name: 'Strategy 4', labels: labels8Series, values: [90, 79, 162, 170, 99, 79, 16] },
  { name: 'Strategy 5', labels: labels8Series, values: [118, 99, 137, 20, 181, 159, 13] },
  { name: 'Strategy 6', labels: labels8Series, values: [18, 199, 117, 120, 131, 109, 43] },
  { name: 'Strategy 7', labels: labels8Series, values: [92, 75, 127, 120, 21, 169, 33] },
  { name: 'Strategy 8', labels: labels8Series, values: [118, 99, 137, 20, 181, 159, 13] },
]

// LABELS
const EVSALES_LBLS = [
  '2012', '2013', '2014', '2015', '2016', '2017', '2018', '2019', '2020', '2021', '2022', '2023', '2024',
]
const INTRATES_LBLS = [
  '2007', '2008', '2009', '2010', '2011', '2012', '2013', '2014', '2015', '2016', '2017', '2018', '2019', '2020',
]
const CEOPAY_LBLS = [
  '1965', '1966', '1967', '1968', '1969', '1970', '1971', '1972', '1973', '1974', '1975', '1976', '1977', '1978',
  '1979', '1980', '1981', '1982', '1983', '1984', '1985', '1986', '1987', '1988', '1989', '1990', '1991', '1992',
  '1993', '1994', '1995', '1996', '1997', '1998', '1999', '2000', '2001', '2002', '2003', '2004', '2005', '2006',
  '2007', '2008', '2009', '2010', '2011', '2012', '2013', '2014', '2015', '2016', '2017', '2018', '2019', '2020',
]
const BTC_LBLS = [
  'Oct-2014', 'Nov-2014', 'Dec-2014', 'Jan-2015', 'Feb-2015', 'Mar-2015', 'Apr-2015', 'May-2015', 'Jun-2015',
  'Jul-2015', 'Aug-2015', 'Sep-2015', 'Oct-2015', 'Nov-2015', 'Dec-2015', 'Jan-2016', 'Feb-2016', 'Mar-2016',
  'Apr-2016', 'May-2016', 'Jun-2016', 'Jul-2016', 'Aug-2016', 'Sep-2016', 'Oct-2016', 'Nov-2016', 'Dec-2016',
  'Jan-2017', 'Feb-2017', 'Mar-2017', 'Apr-2017', 'May-2017', 'Jun-2017', 'Jul-2017', 'Aug-2017', 'Sep-2017',
  'Oct-2017', 'Nov-2017', 'Dec-2017', 'Jan-2018', 'Feb-2018', 'Mar-2018', 'Apr-2018', 'May-2018', 'Jun-2018',
  'Jul-2018', 'Aug-2018', 'Sep-2018', 'Oct-2018', 'Nov-2018', 'Dec-2018', 'Jan-2019', 'Feb-2019', 'Mar-2019',
  'Apr-2019', 'May-2019', 'Jun-2019', 'Jul-2019', 'Aug-2019', 'Sep-2019', 'Oct-2019', 'Nov-2019', 'Dec-2019',
  'Jan-2020', 'Feb-2020', 'Mar-2020', 'Apr-2020', 'May-2020', 'Jun-2020', 'Jul-2020', 'Aug-2020', 'Sep-2020',
  'Oct-2020', 'Nov-2020', 'Dec-2020', 'Jan-2021', 'Feb-2021', 'Mar-2021', 'Apr-2021', 'May-2021', 'Jun-2021',
  'Jul-2021', 'Aug-2021', 'Sep-2021', 'Oct-2021', 'Nov-2021', 'Dec-2021', 'Jan-2022', 'Feb-2022', 'Mar-2022',
  'Apr-2022', 'May-2022',
]

// FEDIVERSE MAU
const dataPoints = [
  { date: '2019-01', users: 659873 },
  { date: '2019-11', users: 743112 },
  { date: '2020-03', users: 1523817 },
  { date: '2020-07', users: 1789023 },
  { date: '2020-11', users: 1987450 },
  { date: '2021-05', users: 2543912 },
  { date: '2021-11', users: 3128756 },
  { date: '2022-05', users: 4178263 },
  { date: '2022-11', users: 4983427 },
  { date: '2023-02', users: 6874312 },
  { date: '2023-05', users: 8990458 },
  { date: '2023-08', users: 11247839 },
  { date: '2023-11', users: 12987324 },
  { date: '2024-02', users: 14058732 },
  { date: '2024-06', users: 13576218 },
  { date: '2024-09', users: 10987413 },
  { date: '2024-12', users: 13158749 },
  { date: '2025-03', users: 14538124 },
]

// Transform the data into Chart format
const chartData = [
  {
    name: 'Total Users by Month',
    labels: dataPoints.map((item) => item.date),
    values: dataPoints.map((item) => item.users),
  },
]

//
const CHART_DATA = {
  Fedi_MAU: {
    sourceUrl: 'https://fediverse.observer/',
    chartTitle: 'Fediverse Statistics',
    chartData: chartData,
  },
  EvSales_Vol: {
    sourceUrl: 'https://www.iea.org/data-and-statistics/charts/electric-car-sales-2012-2024',
    chartTitle: 'Electric Vehicle Sales',
    chartData: [
      { name: 'China', labels: EVSALES_LBLS, values: [0.0, 0.0, 0.1, 0.2, 0.3, 0.6, 1.1, 1.1, 1.1, 3.3, 6.0, 8.1, 10.1] },
      { name: 'Europe', labels: EVSALES_LBLS, values: [0.0, 0.1, 0.1, 0.2, 0.2, 0.3, 0.4, 0.6, 1.4, 2.3, 2.7, 3.2, 3.4] },
      { name: 'United States', labels: EVSALES_LBLS, values: [0.1, 0.1, 0.1, 0.1, 0.2, 0.2, 0.4, 0.3, 0.3, 0.6, 1.0, 1.4, 1.7] },
      { name: 'Rest of the world', labels: EVSALES_LBLS, values: [0.0, 0.0, 0.0, 0.0, 0.0, 0.1, 0.2, 0.2, 0.2, 0.3, 0.6, 1.0, 1.4] },
    ],
  },
  EvSales_Pct: {
    sourceUrl: 'https://www.iea.org/data-and-statistics/charts/global-sales-and-sales-market-share-of-electric-cars-2010-2021',
    chartTitle: 'Electric Vehicle Sales and Market Share',
    chartData: [
      { name: 'Global Market Share (%)', labels: EVSALES_LBLS, values: [0.17, 0.27, 0.41, 0.67, 0.89, 1.36, 2.3, 2.49, 4.11, 8.57, 12, 15, 19] },
    ],
  },
  MinWageByCountry: {
    sourceUrl: 'https://ilostat.ilo.org/topics/wages/',
    chartTitle: 'Monthly Minimum Wage (USD)',
    chartData: [
      {
        name: 'US $',
        labels: ['Australia', 'Germany', 'United Kingdom', 'France', 'Canada', 'Japan', 'United States', 'Brazil', 'Thailand', 'China', 'Viet Nam', 'Ukraine', 'Indonesia', 'India'],
        values: [2229.86, 1743.02, 1736.13, 1702.97, 1456.9, 1359.98, 1256.67, 253.01, 220.33, 217.13, 181.34, 161.46, 111.04, 51.03],
      },
    ],
  },
  CeoPayRatio_Comp: {
    sourceUrl: 'https://www.epi.org/publication/ceo-pay-in-2020/',
    chartTitle: 'CEO-to-worker compensation ratio',
    chartData: [
      {
        name: 'Realized CEO compensation',
        labels: CEOPAY_LBLS,
        values: [21.1, 22.3, 23.5, 24.8, 24.5, 24.3, 24, 23.7, 23.4, 24.9, 26.4, 27.9, 29.6, 31.4, 33.4, 35.5, 37.7, 40.1, 42.6, 45.3, 48.1, 51.1, 54.4, 57.8, 61.4, 74.3, 90, 109, 108.6, 87.4, 117.6, 150.6, 223.4, 297.4, 266.1, 365.7, 210.6, 186.8, 228.8, 265.7, 318.4, 328.2, 330.9, 206.7, 177.6, 213.1, 242.4, 371.7, 318.5, 326.6, 318.8, 271.6, 302.1, 293.3, 306.9, 351.1],
      },
    ],
  },
}

module.exports = {
  CHART_DATA,
  COLORS_ACCENT,
  COLORS_CHART,
  COLORS_RYGU,
  COLORS_SPECTRUM,
  COLORS_VIVID,
  COLOR_GRN,
  COLOR_YLW,
  LETTERS,
  MONS,
  arrDataLineStat,
  dataChartBar3Series,
  dataChartBar8Series,
  dataChartPieLocs,
  dataChartPieStat,
}


