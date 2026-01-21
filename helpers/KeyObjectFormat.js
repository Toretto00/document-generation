function compileKeyObject(obj) {
    let newObject = {};
    for (let key in obj) {
        const newKey = key.replace(/([A-Z])/g, " $1").trim();

        newObject[newKey] = obj[key];
    }
    return newObject;
}

function compileAllKeyObject(arr){
    let newArr = [];

    arr.forEach(item => {
        newArr.push(compileKeyObject(item));
    })

    return newArr;
}

module.exports = {compileKeyObject, compileAllKeyObject};