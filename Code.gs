const ss = SpreadsheetApp.getActiveSpreadsheet();
const regSheet = ss.getSheetByName("Registrations");
const slotSheet = ss.getSheetByName("PhotoSlots");

function doGet(e) {
  if (e.parameter.action === "slots") {
    // Return all slots with their status
    const slots = slotSheet.getRange("A2:B9").getValues();
    const slotData = slots.map(row => ({
      time: row[0],
      status: row[1] ? row[1].toString().trim() : "Available"
    }));
    
    // Add cache control headers
    const output = ContentService.createTextOutput(JSON.stringify(slotData))
      .setMimeType(ContentService.MimeType.JSON);
    
    return output;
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
      const slots = slotSheet.getRange("A2:B9").getValues();
      let slotRow = -1;
      
      // Find the slot row
      for (let i = 0; i < slots.length; i++) {
        if (slots[i][0] === photoSlot) {
          slotRow = i + 2; // +2 because array is 0-indexed and we start from row 2
          break;
        }
      }
      
      if (slotRow > 0) {
        const currentStatus = slotSheet.getRange(slotRow, 2).getValue();
        const statusStr = currentStatus ? currentStatus.toString().trim() : "";
        
        // Only book if not already booked
        if (statusStr !== "Booked") {
          slotSheet.getRange(slotRow, 2).setValue("Booked");
          const names = type === "Couple" ? 
            `${payload.name1} & ${payload.name2}` : 
            payload.name1;
          slotSheet.getRange(slotRow, 3).setValue(names);
          slotSheet.getRange(slotRow, 4).setValue(phone);
        }
      }
    }
    
    // Flush the spreadsheet to ensure changes are saved
    SpreadsheetApp.flush();
    
    return ContentService.createTextOutput("success");
  } catch (err) {
    Logger.log("Error: " + err.toString());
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
    slotSheet.getRange(i + 2, 3).setValue(""); // Clear any previous bookings
    slotSheet.getRange(i + 2, 4).setValue(""); // Clear any previous phone numbers
  }
  
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert("Photo slots initialized successfully!");
}

// Helper function to reset all slots to Available (use this to clear stale data)
function resetAllSlots() {
  const lastRow = slotSheet.getLastRow();
  
  if (lastRow > 1) {
    // Clear status, names, and phone numbers for all slots
    slotSheet.getRange(2, 2, lastRow - 1, 1).setValue("Available"); // Column B: Status
    slotSheet.getRange(2, 3, lastRow - 1, 1).setValue("");          // Column C: Booked By
    slotSheet.getRange(2, 4, lastRow - 1, 1).setValue("");          // Column D: Phone
  }
  
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert("All slots have been reset to Available!");
}

// Helper function to check slot status (for debugging)
function checkSlotStatus() {
  const slots = slotSheet.getRange("A2:D9").getValues();
  let report = "Current Slot Status:\n\n";
  
  slots.forEach((row, index) => {
    const time = row[0];
    const status = row[1] ? row[1].toString().trim() : "Empty";
    const bookedBy = row[2] || "None";
    const phone = row[3] || "None";
    report += `Slot ${index + 1}: ${time}\n`;
    report += `  Status: "${status}"\n`;
    report += `  Booked By: ${bookedBy}\n`;
    report += `  Phone: ${phone}\n\n`;
  });
  
  Logger.log(report);
  SpreadsheetApp.getUi().alert(report);
}
