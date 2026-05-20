/**
 * Entry point for serving the web application.
 */
function doGet() {
  try {
    return HtmlService.createTemplateFromFile('Index')
        .evaluate()
        .setTitle('Salt Stayz Rate Calculator')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (e) {
    return HtmlService.createHtmlOutput("<h2>Critical Initialization Error:</h2><p>" + e.toString() + "</p>");
  }
}

/**
 * Validates credentials against 'User ID and Passwords' tab.
 */
function authenticateUser(userId, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("User ID and Passwords") || ss.getSheetByName("User ID and Passwrads");
    
    if (!sheet) {
      return { success: false, message: "Error: Tab 'User ID and Passwords' missing in active sheet." };
    }
    
    const data = sheet.getDataRange().getValues();
    const cleanId = String(userId).trim();
    const cleanPass = String(password).trim();
    
    for (let i = 1; i < data.length; i++) {
      if (!data[i][1] || !data[i][2]) continue; 
      
      let sheetUser = String(data[i][1]).trim(); 
      let sheetPass = String(data[i][2]).trim();
      
      if (sheetUser === cleanId && sheetPass === cleanPass) {
        return { success: true, propertyName: data[i][0] }; 
      }
    }
    return { success: false, message: "Authentication failed: Invalid credentials." };
  } catch (error) {
    return { success: false, message: "Internal Engine Exception: " + error.toString() };
  }
}

/**
 * Calculates live pricing completely tied to dynamic sheet layers.
 * Loops through EACH night of stay to accumulate daily room prices dynamically.
 * Meal plans are calculated on a per-pax, per-night basis.
 */
function calculateRates(inputs) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const property = inputs.property;
    const arrivalDateStr = inputs.arrivalDate; // "YYYY-MM-DD"
    const ratePlan = inputs.ratePlan;
    const noOfRooms = parseInt(inputs.noOfRooms) || 1; 
    const extraBeds = parseInt(inputs.extraBeds) || 0;
    const lengthOfStay = parseInt(inputs.lengthOfStay) || 1;
    const totalPax = parseInt(inputs.pax) || 1;

    // A. Fetch Room Price sheet maps
    const priceSheet = ss.getSheetByName("Room Price");
    if (!priceSheet) return { error: "Missing 'Room Price' sheet layer." };
    const priceRawData = priceSheet.getDataRange().getValues();
    
    let dateColumnMap = {};
    for (let col = 2; col < priceRawData[0].length; col++) {
      let cellVal = priceRawData[0][col];
      if (cellVal instanceof Date) {
        let dateStr = Utilities.formatDate(cellVal, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
        dateColumnMap[dateStr] = col;
      }
    }

    let parts = arrivalDateStr.split('-');
    let baseDate = new Date(parts[0], parts[1] - 1, parts[2]); 
    
    let totalBaseRoomPriceForStay = 0;
    let propertyRowIndex = -1;
    
    for(let i = 1; i < priceRawData.length; i++) {
      if(String(priceRawData[i][1]).trim() === String(property).trim()) {
        propertyRowIndex = i;
        break;
      }
    }

    if (propertyRowIndex === -1) {
      return { error: "Property matching '" + property + "' not found in Room Price tab." };
    }

    // Accumulate base price across each night of stay dynamically
    for (let d = 0; d < lengthOfStay; d++) {
      let currentNightDate = new Date(baseDate.getTime());
      currentNightDate.setDate(baseDate.getDate() + d);
      let currentNightStr = Utilities.formatDate(currentNightDate, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
      
      let colIdx = dateColumnMap[currentNightStr];
      if (colIdx !== undefined) {
        totalBaseRoomPriceForStay += parseFloat(priceRawData[propertyRowIndex][colIdx]) || 0;
      } else {
        totalBaseRoomPriceForStay += parseFloat(priceRawData[propertyRowIndex][2]) || 0;
      }
    }

    // B. Query Plan Additions & Ancillary Base Surcharges
    const mealSheet = ss.getSheetByName("Rate plan & extra bed charges");
    if (!mealSheet) return { error: "Missing 'Rate plan & extra bed charges' sheet layer." };
    const mealData = mealSheet.getDataRange().getValues();
    let mealChargePerPax = 0;
    let extraBedBaseCharge = 0;
    
    for(let i = 1; i < mealData.length; i++) {
      if(String(mealData[i][0]).trim() === String(property).trim()) {
        if(ratePlan === "EP") mealChargePerPax = parseFloat(mealData[i][1]) || 0;
        if(ratePlan === "CP") mealChargePerPax = parseFloat(mealData[i][2]) || 0;
        if(ratePlan === "MAP") mealChargePerPax = parseFloat(mealData[i][3]) || 0;
        extraBedBaseCharge = parseFloat(mealData[i][4]) || 0;
        break;
      }
    }

    // C. Query Structural Target Property Room Variant Definitions
    const typeSheet = ss.getSheetByName("Room Type Differential");
    if (!typeSheet) return { error: "Missing 'Room Type Differential' sheet layer." };
    const typeData = typeSheet.getDataRange().getValues();
    let propertyRooms = [];
    
    for(let i = 1; i < typeData.length; i++) {
      if(String(typeData[i][1]).trim() === String(property).trim()) {
        propertyRooms.push({
          roomType: typeData[i][2],
          addition: parseFloat(typeData[i][3]) || 0
        });
      }
    }

    // D. Extract Active Metrics Matrix matching Discount Configuration Rules Live
    const discountSheet = ss.getSheetByName("Discount details");
    if (!discountSheet) return { error: "Missing 'Discount details' sheet layer." };
    const discountData = discountSheet.getDataRange().getValues();
    
    let discountWalkin = 0, discountWebsite = 0, discountOTA = 0;
    let discountTypeApplied = "Standard Pricing"; 
    
    let today = new Date();
    today.setHours(0,0,0,0);
    let daysToArrival = Math.round((baseDate - today) / (1000 * 60 * 60 * 24));
    
    let matchedRowIndex = -1;

    for(let i = 1; i < discountData.length; i++) {
      let cond1 = String(discountData[i][0]).trim();
      if(lengthOfStay >= 5 && cond1 === ">=5") { matchedRowIndex = i; break; }
      if((lengthOfStay === 3 || lengthOfStay === 4) && cond1 === "3-4") { matchedRowIndex = i; break; }
      if(lengthOfStay === 2 && cond1 === "2") { matchedRowIndex = i; break; }
    }

    if (matchedRowIndex === -1) {
      for(let i = 1; i < discountData.length; i++) {
        let cond2 = String(discountData[i][1]).trim();
        if(daysToArrival === 0 && cond2 === "Today") { matchedRowIndex = i; break; }
        if((daysToArrival === 1 || daysToArrival === 2) && cond2 === "Today+1 to Today+2") { matchedRowIndex = i; break; }
        if((daysToArrival === 3 || daysToArrival === 4) && cond2 === "Today+3 to Today+4") { matchedRowIndex = i; break; }
        if(daysToArrival > 4 && cond2 === "After Today+4") { matchedRowIndex = i; break; }
      }
    }

    if(matchedRowIndex === -1) matchedRowIndex = 1; 

    discountTypeApplied = String(discountData[matchedRowIndex][2]).trim();
    discountOTA = parseFloat(discountData[matchedRowIndex][3]) || 0;
    discountWebsite = parseFloat(discountData[matchedRowIndex][4]) || 0;
    discountWalkin = parseFloat(discountData[matchedRowIndex][5]) || 0;

    // UPDATED LOGIC: Format percentages precisely to 2 decimal places using .toFixed(2)
    let detailedDiscountType = discountTypeApplied + "  (Walk-in: " + (discountWalkin * 100).toFixed(2) + "% | Website: " + (discountWebsite * 100).toFixed(2) + "% | OTA: " + (discountOTA * 100).toFixed(2) + "%)";

    // E. Evaluate Output Data (Discounts apply strictly to Room Component)
    let results = [];
    propertyRooms.forEach(room => {
      let totalDifferentialForStay = room.addition * noOfRooms * lengthOfStay;
      let totalRoomPrice = (totalBaseRoomPriceForStay * noOfRooms) + totalDifferentialForStay;
      
      let totalMealCharge = mealChargePerPax * totalPax * lengthOfStay;
      let totalExtraBedCharge = extraBedBaseCharge * extraBeds * lengthOfStay; 
      
      let walkinDiscountAmt = totalRoomPrice * discountWalkin;
      let websiteDiscountAmt = totalRoomPrice * discountWebsite;
      let otaDiscountAmt = totalRoomPrice * discountOTA;
      
      let finalWalkin = (totalRoomPrice - walkinDiscountAmt) + totalMealCharge + totalExtraBedCharge;
      let finalWebsite = (totalRoomPrice - websiteDiscountAmt) + totalMealCharge + totalExtraBedCharge;
      let finalOTA = (totalRoomPrice - otaDiscountAmt) + totalMealCharge + totalExtraBedCharge;

      results.push({
        roomType: room.roomType,
        roomPrice: totalRoomPrice,
        mealAddition: totalMealCharge,
        extraBedTotal: totalExtraBedCharge,
        walkin: { discount: walkinDiscountAmt, final: finalWalkin, daily: finalWalkin / lengthOfStay },
        website: { discount: websiteDiscountAmt, final: finalWebsite, daily: finalWebsite / lengthOfStay },
        ota: { discount: otaDiscountAmt, final: finalOTA, daily: finalOTA / lengthOfStay }
      });
    });

    // Pass the precisely formatted string containing 2-decimal percentages to the UI
    return { success: true, calculations: results, discountType: detailedDiscountType };
  } catch (globalError) {
    return { success: false, error: globalError.toString() };
  }
}