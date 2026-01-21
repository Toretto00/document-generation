function pluralize(word) {
    // List of common irregular plurals
    const irregularPlurals = {
        child: 'children',
        man: 'men',
        woman: 'women',
        person: 'people',
        mouse: 'mice',
        goose: 'geese',
        tooth: 'teeth',
        foot: 'feet',
        fish: 'fish',
        sheep: 'sheep',
        deer: 'deer',
    }

    // Helper function to check if a word is already plural
    function isPlural(word) {
        // Check against irregular plurals
        if (Object.values(irregularPlurals).includes(word)) {
            return true
        }

        // Basic rule-based checks for common plural endings
        return (
            word.endsWith('s') && !word.endsWith('ss') && !word.endsWith('us')
        )
    }

    // Helper function to check if all characters are uppercase
    // function isAllUpperCase(word) {
    //     return word === word.toUpperCase();
    // }

    // If the word is in all uppercase, return it as-is
    // if (isAllUpperCase(word)) {
    //     return word;
    // }

    // If the word is already plural, return it as-is
    if (isPlural(word)) {
        return word
    }

    // Check for irregular plural forms
    if (irregularPlurals[word]) {
        return irregularPlurals[word]
    }

    // General rules for pluralization
    if (word.endsWith('y') && !/[aeiou]y$/i.test(word)) {
        return word.slice(0, -1) + 'ies'
    } else if (
        word.endsWith('s') ||
        word.endsWith('x') ||
        word.endsWith('z') ||
        word.endsWith('ch') ||
        word.endsWith('sh')
    ) {
        return word + 'es'
    } else if (word.endsWith('f')) {
        return word.slice(0, -1) + 'ves'
    } else if (word.endsWith('fe')) {
        return word.slice(0, -2) + 'ves'
    } else {
        return word + 's'
    }
}

module.exports = { pluralize }
