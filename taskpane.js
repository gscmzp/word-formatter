Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("formatButton").onclick = formatDocument;
  }
});

async function formatDocument() {
  await Word.run(async (context) => {
    const body = context.document.body;

    // 1. पहले पूरे डॉक्यूमेंट को खाली करें
    body.clear();

    // 2. केस समरी का पैटर्न डालें
    const template = [
      "Kindly draft your Case summary with pattern given below",
      "1. Name of the case and case number",
      "2. Fact of the case",
      "3. Why matter before SC or Issues",
      "4. Trial court findings",
      "5. High court findings",
      "6. Supreme court findings",
      "7. Any observation or guidelines if any"
    ];
    template.forEach(line => {
      body.insertParagraph(line, Word.InsertLocation.end);
    });

    // 3. पूरे डॉक्यूमेंट पर बेसिक फॉर्मेटिंग लागू करें
    const fullRange = body.getRange();
    fullRange.font.name = "Noto Sans";
    fullRange.font.size = 10;
    fullRange.paragraphFormat.alignment = "Justified";
    fullRange.paragraphFormat.spaceBefore = 0;
    fullRange.paragraphFormat.spaceAfter = 0;

    // 4. हेडिंग्स की खास फॉर्मेटिंग करें
    const paragraphs = body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    // मुख्य हेडिंग
    const mainHeading = paragraphs.items[0];
    mainHeading.font.size = 15;
    mainHeading.font.bold = true;

    // सब-हेडिंग्स
    for (let i = 1; i < paragraphs.items.length; i++) {
      paragraphs.items[i].font.size = 14;
      paragraphs.items[i].font.bold = true;
    }

    await context.sync();
  }).catch(function (error) {
    console.log("Error: " + error);
    if (error instanceof OfficeExtension.Error) {
      console.log("Debug info: " + JSON.stringify(error.debugInfo));
    }
  });
}
