export const convertToHighlightContent = (
    longParagraph = '',
    keywordList = [],
    colorHashmap = {}
) => {
    // Sort keywords by length in descending order to handle longer phrases first
    const sortedKeywords = [...keywordList].sort((a, b) => b.length - a.length)

    let result = [{ Text: longParagraph }]

    // Process each keyword
    for (const keyword of sortedKeywords) {
        // Create a new result array for this iteration
        let newResult = []

        // Get the highlight color for this keyword
        const highlightColor = colorHashmap[keyword]

        // Process each existing text segment
        for (const segment of result) {
            // Skip segments that are already highlighted
            if (segment.Style) {
                newResult.push(segment)
                continue
            }

            const text = segment.Text
            let lastIndex = 0
            let index

            // Find all occurrences of the keyword in this text segment
            while ((index = text.indexOf(keyword, lastIndex)) !== -1) {
                // Add text before the keyword
                if (index > lastIndex) {
                    newResult.push({
                        Text: text.substring(lastIndex, index),
                    })
                }

                // Add the highlighted keyword
                newResult.push({
                    Text: keyword,
                    Style: { HighLightColor: highlightColor },
                })

                lastIndex = index + keyword.length
            }

            // Add any remaining text after the last keyword
            if (lastIndex < text.length) {
                newResult.push({
                    Text: text.substring(lastIndex),
                })
            }
        }

        result = newResult
    }

    return result
}
