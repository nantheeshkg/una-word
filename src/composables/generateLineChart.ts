export function useChartGenerator() {

  const generateCategories = (categories: string[]) => {
    return `
      <c:ptCount val="${categories.length}"/>
      ${categories.map((c, i) => `
        <c:pt idx="${i}">
          <c:v>${c}</c:v>
        </c:pt>
      `).join('')}
    `
  }

  const generateValues = (values: number[]) => {
    return `
      <c:formatCode>General</c:formatCode>
      <c:ptCount val="${values.length}"/>
      ${values.map((v, i) => `
        <c:pt idx="${i}">
          <c:v>${v}</c:v>
        </c:pt>
      `).join('')}
    `
  }

  const generateSeriesBlocks = (data: any) => {
    const categoriesXML = generateCategories(data.categories)

    return data.series.map((series: any, index: number) => `
      <c:ser>
        <c:idx val="${index}"/>
        <c:order val="${index}"/>

        <c:tx>
          <c:v>${series.name}</c:v>
        </c:tx>

        <c:cat>
          <c:strCache>
            ${categoriesXML}
          </c:strCache>
        </c:cat>

        <c:val>
          <c:numCache>
            ${generateValues(series.data)}
          </c:numCache>
        </c:val>

        <c:smooth val="0"/>
      </c:ser>
    `).join('')
  }

  const generateXML = (template: string, data: any) => {
    return template
      .replace('{{TITLE}}', data.title)
      .replace('{{SERIES_BLOCKS}}', generateSeriesBlocks(data))
  }

  const insertChart = async (xml: string) => {
    await (window as any).Word.run(async (context: any) => {
      context.document.body.insertOoxml(xml, (window as any).Word.InsertLocation.end)
      await context.sync()
    })
  }

  return { generateXML, insertChart }
}