function checkLinks() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();
  var startRow = 2; // Assuming headers in row 1
  
  for (var i = startRow; i <= lastRow; i++) {
    var pageUrl    = (sheet.getRange(i, 2).getValue() || "").toString().trim(); // col B
    var linkToFind = (sheet.getRange(i, 3).getValue() || "").toString().trim(); // col C
    // col I
    if (!pageUrl || !linkToFind) {
      sheet.getRange(i, 9).setValue("");
      continue;
    }
    
    try {
      var html = UrlFetchApp.fetch(pageUrl, {
        muteHttpExceptions: true,
        followRedirects: true,
        headers: { 'User-Agent': 'Mozilla/5.0' }
      }).getContentText();
      
      var hrefs = getAllHrefs(html, pageUrl);
      var found = hrefs.some(function(h) {
        return normalizeUrl(h) === normalizeUrl(linkToFind);
      });
      // col I
      sheet.getRange(i, 9).setValue(found ? "okay" : "lost");
      
    } catch (err) {
      sheet.getRange(i, 9).setValue("lost");
    }
    
    Utilities.sleep(200);
  }
}

function getAllHrefs(html, baseUrl) {
  var matches = [];
  var re = /<a\s[^>]*href\s*=\s*["']([^"']+)["']/gi;
  var match;
  var origin = baseUrl.match(/^https?:\/\/[^\/]+/i);
  origin = origin ? origin[0] : "";
  var proto = baseUrl.startsWith("https") ? "https:" : "http:";
  
  while ((match = re.exec(html)) !== null) {
    var href = match[1];
    if (!href) continue;
    
    if (href.startsWith("//")) {
      href = proto + href;
    } else if (href.startsWith("/")) {
      href = origin + href;
    } else if (!/^https?:\/\//i.test(href)) {
      href = origin + "/" + href;
    }
    matches.push(href);
  }
  return matches;
}

function normalizeUrl(u) {
  return u.toString()
    .trim()
    .toLowerCase()
    .replace(/^https?:\/\//, "")
    .replace(/^www\./, "")
    .replace(/\/$/, "");
}
