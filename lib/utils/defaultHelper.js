// src/utils/defaultHelper.ts
export const applyDefaults = (properties, defaults) => {
    Object.entries(defaults).forEach(([key, value]) => {
        if (properties[key] === undefined ||
            properties[key] === null ||
            properties[key] === "") {
            properties[key] = value;
        }
    });
};
//# sourceMappingURL=defaultHelper.js.map