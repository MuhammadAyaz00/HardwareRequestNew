const isAr = window.location.pathname.includes("/ar/") ||
    window.location.search.includes("lang=ar");
export const HardWareTypeOptions = [
    {
        key: "",
        text: isAr
            ? "حدد نوع الأجهزة..."
            : "Select Hardware Type...",
        disabled: true,
    },
    { key: "1CC71344B18740F5A2280E3E8D1D2946", text: isAr ? "الفأر" : "Mouse" },
    {
        key: "C5739903393340A1B20E6C1ECC0FF7D1",
        text: isAr ? "لوحة المفاتيح" : "Keyboard",
    },
    { key: "C412AF67345B43548AA06D5343B84073", text: isAr ? "شاشة" : "Monitor" },
    { key: "2B5F4D248397443A9168D461C70E1146", text: isAr ? "كمبيوتر محمول" : "Laptop" },
    { key: "8DF7FF10D6644C6696E38CA210EEA9CF", text: isAr ? "ماك" : "MAC" },
    { key: "DB5616B3557A4792B689A12125F757F1", text: isAr ? "آي باد" : "iPad" },
    { key: "C5EB2849DB1342A595B95ED3A290A964", text: isAr ? "قرص" : "Tablet" },
    {
        key: "19670C42ED0C4754A1C2F0931DBD2742",
        text: isAr ? "محطة قفص الاتهام" : "Dock Station",
    },
    { key: "CDF1CF482DA14CC4910C91E6F04E390B", text: isAr ? "هاتف آي بي" : "IP Phone" },
    { key: "B29E3B123DE24D8B83574262D38094EB", text: isAr ? "شاحن" : "Charger" },
    { key: "288AF23F54F643D7B9E402E6DCCB92D3", text: isAr ? "طابعة" : "Printer" },
    { key: "E3C8A534344A47679B913BFA0CEA08AC", text: isAr ? "سماعة الرأس" : "Headset" },
    {
        key: "5D8C83E8F6B648C1AEB45564F1C923F5",
        text: isAr ? "استبدال الأجهزة" : "Hardware Replacement",
    },
    { key: "AB40269968AD43748674DBE9C766A376", text: isAr ? "آحرون" : "Others" },
];
export const requiredFeaturesOptions = [
    {
        key: "",
        text: isAr ? "حدد الميزات..." : "Select Features...",
        disabled: true,
    },
    {
        key: "BFCD4E5C693347D9B6B6538364B255D0",
        text: isAr ? "البريد الصوتي" : "Voicemail",
    },
    {
        key: "62B58BEB33B24AEC8BE86BB30E399A3F",
        text: isAr ? "تحويل المكالمات" : "Call Forwarding",
    },
    {
        key: "516BFFDDDF0D4965B44E1D448602F604",
        text: isAr ? "قفل الهاتف بواسطة OIN" : "Lock Phone by OIN",
    },
];
//# sourceMappingURL=DropdownOptions.js.map