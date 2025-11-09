# 💹 Crypto Portfolio Tracker (Google Sheets + CoinGecko API)

## 🧾 Overview
This project is a **live crypto portfolio tracker** built using **Google Sheets** and **Google Apps Script**.  
It automatically fetches live cryptocurrency prices (Bitcoin, Ethereum, Polygon) using the **CoinGecko API**, updates the portfolio values in real time, and calculates the total worth of your holdings.  

The system also features **error handling**, **auto timestamping**, and **time-based automation** so your sheet updates itself periodically without manual effort.

---

## ⚙️ Features
- 🔄 **Live price updates** using the CoinGecko API  
- 💰 **Auto calculation** of total portfolio value  
- 🕒 **Automatic refresh** via Apps Script trigger (time-based)  
- ⚠️ **API limit handling** (graceful error message when CoinGecko rate limit is hit)  
- 📊 **Conditional formatting** for visual clarity (green = profit, red = loss)  
- 🧠 **Timestamp logging** for the last successful update  

---

## 🧠 Skills Gained
- API Integration and JSON parsing  
- Frontend automation using Google Apps Script  
- Data manipulation in Google Sheets  
- Error handling and performance optimization  
- Automation using time-based triggers  

---

## 🛠️ Tools & Technologies
- [Google Sheets](https://www.google.com/sheets/about/)
- [Google Apps Script](https://developers.google.com/apps-script)
- [CoinGecko API](https://www.coingecko.com/en/api)
- JavaScript (for scripting logic)

---

## 🧩 Code (Apps Script)

```javascript
function updateCryptoPrices() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const apiUrl = "https://api.coingecko.com/api/v3/simple/price?ids=bitcoin,ethereum,polygon&vs_currencies=usd";
    const response = UrlFetchApp.fetch(apiUrl, { muteHttpExceptions: true });
    const statusCode = response.getResponseCode();

    if (statusCode !== 200) {
      sheet.getRange("F1").setValue("⚠️ API limit reached or error occurred. Try again later.");
      return;
    }

    const data = JSON.parse(response.getContentText());
    const tokens = ["bitcoin", "ethereum", "polygon"];

    tokens.forEach((token, i) => {
      const row = i + 2;
      const price = data[token].usd;
      sheet.getRange(row, 3).setValue(price);
      const holdings = sheet.getRange(row, 2).getValue();
      sheet.getRange(row, 4).setValue(price * holdings);
    });

    sheet.getRange("D5").setFormula("=SUM(D2:D4)");
    sheet.getRange("F2").setValue("✅ Last Updated: " + new Date().toLocaleString());
  } catch (error) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.getRange("F1").setValue("❌ Error: " + error.message);
  }
}
