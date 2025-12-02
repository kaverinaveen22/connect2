const ss = SpreadsheetApp.getActiveSpreadsheet();
const regSheet = ss.getSheetByName("Registrations");
const slotSheet = ss.getSheetByName("PhotoSlots");

function doGet(e) {
  if (e.parameter.action === "slots") {
    // Return all slots with their status
    const slots = slotSheet.getRange("A2:B9").getValues();
    const slotData = slots.map(row => ({
      time: row[0],
      status: row[1] || "Available"
    }));
    return ContentService.createTextOutput(JSON.stringify(slotData))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  if (e.parameter.action === "check") {
    const phone = e.parameter.phone;
    const data = regSheet.getDataRange().getValues();
    const matches = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === phone) matches.push(data[i]);
    }
    return ContentService.createTextOutput(JSON.stringify({
      found: matches.length > 0,
      rows: matches
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.action !== "save") return ContentService.createTextOutput("no");
    
    const phone = payload.phone.trim();
    const type = payload.type;
    const photoInterest = payload.photoInterest || "Not Interested";
    const photoSlot = payload.photoSlot || "";
    const cooking = payload.cooking || "";
    
    const common = {
      phone: phone,
      travel: payload.travel,
      photoInterest: photoInterest,
      photoSlot: photoSlot,
      cooking: cooking
    };
    
    // Person 1
    savePerson({
      ...common,
      name: payload.name1,
      gender: payload.gender1,
      type: type,
      partnerName: type === "Couple" ? payload.name2 : "",
      partnerGender: type === "Couple" ? payload.gender2 : "",
      treasure: payload.treasure1 || "",
      game: payload.game1 || "",
      board: payload.board1 ? payload.board1.join(", ") : "",
      cards: payload.cards1 ? payload.cards1.join(", ") : "",
      person: "Person 1"
    });
    
    // Person 2 (only for couples)
    if (type === "Couple") {
      savePerson({
        ...common,
        name: payload.name2,
        gender: payload.gender2,
        type: type,
        partnerName: payload.name1,
        partnerGender: payload.gender1,
        treasure: payload.treasure2 || payload.treasure1 || "",
        game: payload.game2 || payload.game1 || "",
        board: payload.board2 && payload.board2.length ? payload.board2.join(", ") : (payload.board1 ? payload.board1.join(", ") : ""),
        cards: payload.cards2 && payload.cards2.length ? payload.cards2.join(", ") : (payload.cards1 ? payload.cards1.join(", ") : ""),
        person: "Person 2"
      });
    }
    
    // Book photo slot if interested
    if (photoInterest === "Interested" && photoSlot) {
      const slots = slotSheet.getRange("A2:A9").getValues().flat();
      const idx = slots.indexOf(photoSlot);
      if (idx > -1) {
        const row = idx + 2;
        const currentStatus = slotSheet.getRange(row, 2).getValue();
        
        // Only book if not already booked
        if (currentStatus !== "Booked") {
          slotSheet.getRange(row, 2).setValue("Booked");
          const names = type === "Couple" ? 
            `${payload.name1} & ${payload.name2}` : 
            payload.name1;
          slotSheet.getRange(row, 3).setValue(names);
          slotSheet.getRange(row, 4).setValue(phone);
        }
      }
    }
    
    return ContentService.createTextOutput("success");
  } catch (err) {
    return ContentService.createTextOutput("error: " + err.toString());
  }
}

function savePerson(d) {
  const sheet = regSheet;
  const data = sheet.getDataRange().getValues();
  let foundRow = -1;
  
  // Check if this person already exists
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === d.phone && data[i][17] === d.person) {
      foundRow = i + 1;
      break;
    }
  }
  
  const row = [
    d.phone,              // A: Phone
    d.name,               // B: Name
    d.gender,             // C: Gender
    d.type,               // D: Type (Single/Couple)
    d.partnerName || "",  // E: Partner Name
    d.partnerGender || "",// F: Partner Gender
    d.treasure,           // G: Treasure Hunt
    d.game,               // H: Game
    d.board,              // I: Board Games
    d.cards,              // J: Card Games
    d.travel,             // K: Travel
    d.photoInterest,      // L: Photo Interest
    d.photoSlot,          // M: Photo Slot
    d.cooking,            // N: Cooking
    "",                   // O: Spare1
    "",                   // P: Spare2
    "",                   // Q: Spare3
    d.person,             // R: Person (Person 1 / Person 2)
    new Date()            // S: Timestamp
  ];
  
  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, row.length).setValues([row]);
  } else {
    sheet.appendRow(row);
  }
}

// Helper function to initialize PhotoSlots sheet (run this once to setup)
function initializePhotoSlots() {
  const slots = [
    "6:00 AM to 6:30 AM",
    "6:30 AM to 7:00 AM",
    "7:00 AM to 7:30 AM",
    "7:30 AM to 8:00 AM",
    "8:00 AM to 8:30 AM",
    "8:30 AM to 9:00 AM",
    "9:00 AM to 9:30 AM",
    "9:30 AM to 10:00 AM"
  ];
  
  // Set headers
  slotSheet.getRange("A1").setValue("Time Slot");
  slotSheet.getRange("B1").setValue("Status");
  slotSheet.getRange("C1").setValue("Booked By");
  slotSheet.getRange("D1").setValue("Phone");
  
  // Add slots
  for (let i = 0; i < slots.length; i++) {
    slotSheet.getRange(i + 2, 1).setValue(slots[i]);
    slotSheet.getRange(i + 2, 2).setValue("Available");
  }
  
  SpreadsheetApp.getUi().alert("Photo slots initialized successfully!");
}
