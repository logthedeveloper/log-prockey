function doGet(e) {
  var userEmail = Session.getActiveUser().getEmail();

  logAccess(userEmail);

  // Check if user is listed in the Blocked sheet
  var blockInfo = getBlockInfo(userEmail);
  if (blockInfo.blocked) {
    var safeReason = blockInfo.reason
      ? escapeHtml(blockInfo.reason)
      : "No reason provided.";

    var blockedHtml =
      '<style> body { margin: 0; padding: 0; } </style> <div style="font-family:Inter,system-ui,sans-serif;background:#0b0d0c;color:#e4e8e5;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px;margin:0;">' +
        '<div style="max-width:440px;width:100%;background:#111412;border:1px solid rgba(255,255,255,0.1);border-left:4px solid #ef4444;border-radius:10px;padding:22px;">' +
          '<h2 style="margin:0 0 8px;font-size:18px;color:#f87171;">You have been blocked</h2>' +
          '<p style="margin:0 0 14px;font-size:14px;color:#cbd5e1;">Please contact the owner if you think this is a mistake.</p>' +
          '<div style="background:#161a18;border:1px solid rgba(255,255,255,0.07);border-radius:8px;padding:12px;margin-bottom:14px;font-size:13.5px;">' +
            '<strong style="color:#9ba39e;display:block;margin-bottom:4px;font-size:11px;text-transform:uppercase;letter-spacing:0.04em;">Reason</strong>' +
            safeReason +
          '</div>' +
          '<a href="https://forms.gle/UhGkNg75WbUVxVVz8" target="_blank" style="color:#4ade80;font-size:13.5px;text-decoration:none;">Appeal / Contact Form &rarr;</a>' +
        '</div>' +
      '</div>';

    return HtmlService.createHtmlOutput(blockedHtml)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .setTitle("Blocked");
  }

  // Return index.html
  return HtmlService.createHtmlOutputFromFile('index.html')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .setTitle("New Tab")
      .setFaviconUrl("https://images.chesscomfiles.com/uploads/v1/images_users/tiny_mce/logsucksatchess/phpa3kfd7gthcsd9wUkCss.png");
}
function getOwnerEmail() {
  var v = PropertiesService.getScriptProperties().getProperty("OWNER_EMAIL");
  return (v || "").trim().toLowerCase();
}

function getAdminEmails() {
  var v = PropertiesService.getScriptProperties().getProperty("ADMIN_EMAILS");
  return (v || "")
    .split(",")
    .map(function (e) { return e.trim().toLowerCase(); })
    .filter(Boolean);
}

function isCreatorUser(email) {
  var owner = getOwnerEmail();
  var clean = (email || "").toString().trim().toLowerCase();
  return !!owner && clean === owner;
}

function isHighscoreAdmin(email) {
  var clean = (email || "").toString().trim().toLowerCase();
  if (!clean) return false;
  return clean === getOwnerEmail() || getAdminEmails().indexOf(clean) !== -1;
}
// Called from index.html when a game with logs: 'true' is clicked
function logGamePlay(gameName) {
  if (!gameName) return;
  gameName = String(gameName).replace(/\s+/g, " ").trim().slice(0, 300);
  var userEmail = Session.getActiveUser().getEmail();
  logAccess(userEmail, gameName);
}

function getBlockInfo(userEmail) {
  if (!userEmail) return { blocked: false, reason: "" };

  try {
    var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
    var blockedSheet = ss.getSheetByName("Blocked");

    if (!blockedSheet) return { blocked: false, reason: "" };

    var data = blockedSheet.getDataRange().getValues();
    var target = userEmail.trim().toLowerCase();

    for (var i = 0; i < data.length; i++) {
      for (var j = 0; j < data[i].length; j++) {
        if (data[i][j].toString().trim().toLowerCase() === target) {
          var nextColReason = (j + 1 < data[i].length) ? data[i][j + 1].toString().trim() : "";
          return { blocked: true, reason: nextColReason };
        }
      }
    }
  } catch (err) {
    Logger.log("Block check error: " + err.toString());
  }

  return { blocked: false, reason: "" };
}

function isUserBlocked(userEmail) {
  return getBlockInfo(userEmail).blocked;
}

function escapeHtml(str) {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function logAccess(userEmail, gameName) {
  try {
    var timestamp = new Date();
    var deploymentId = getDeploymentId();
    
    if (!userEmail) {
      userEmail = "Anonymous / External User";
    }

    // Logs "LOG - Game Name" when a game is opened, or "LOG" on initial page load
    var actionText = gameName ? "LOG - " + gameName : "LOG";
    
    var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
    var sheet = ss.getSheetByName("Logs");
    
    if (!sheet) {
      sheet = ss.insertSheet("Logs");
      sheet.appendRow(["Timestamp", "User Email", "Action", "Deployment ID", "Blocked"]);
    }
    
    sheet.appendRow([timestamp, userEmail, actionText, deploymentId, isUserBlocked(userEmail)]);
  } catch (err) {
    Logger.log("Logging error: " + err.toString());
  }
}

function getDeploymentId() {
  var url = ScriptApp.getService().getUrl();
  if (!url) return "Unpublished / Dev Mode";
  var match = url.match(/\/s\/([^\/]+)/);
  return match ? match[1] : "Unknown";
}
function getOrCreateMotdSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("motd");

  if (!sheet) {
    sheet = ss.insertSheet("motd");
    sheet.getRange("A1").setValue("Current MOTD:").setFontWeight("bold");
    sheet.getRange("B1").setValue("");
    sheet.getRange("A3:C3").setValues([["Timestamp", "User Email", "Response"]]).setFontWeight("bold");
  }

  return sheet;
}

// Fetches your live message from cell B1 in the "motd" tab
function getMotd() {
  try {
    var sheet = getOrCreateMotdSheet();
    return sheet.getRange("B1").getDisplayValue().trim();
  } catch (err) {
    Logger.log("getMotd error: " + err.toString());
    return "";
  }
}

// Saves a visitor's reply into the "motd" tab (only visible to you in the Sheet)
function submitMotdReply(replyText) {
  if (!replyText || !replyText.toString().trim()) {
    return { success: false };
  }

  var userEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(userEmail)) {
    return { success: false };
  }

  if (!userEmail) {
    userEmail = "Anonymous / External User";
  }

  try {
    var sheet = getOrCreateMotdSheet();
    var cleanReply = replyText.toString().trim().slice(0, 300);
    sheet.appendRow([new Date(), userEmail, cleanReply]);
    return { success: true };
  } catch (err) {
    Logger.log("submitMotdReply error: " + err.toString());
    return { success: false };
  }
}
function getOrCreateChatSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("Chat");

  if (!sheet) {
    sheet = ss.insertSheet("Chat");
    sheet.getRange("A1:D1")
      .setValues([["Timestamp", "User Email", "Sender", "Message"]])
      .setFontWeight("bold");
  }

  return sheet;
}



function isCreatorUser(email) {
  return (email || "").toString().trim().toLowerCase() === CREATOR_EMAIL;
}

function getChatData() {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim() : "Anonymous";
  var displayName = rawEmail ? rawEmail.split("@")[0] : "Guest";
  var isCreator = isCreatorUser(userEmail);
  var threeMinutesMs = 3 * 60 * 1000;
  var now = new Date();

  try {
    var sheet = getOrCreateChatSheet();
    var data = sheet.getDataRange().getValues();
    var messages = [];
    var threads = { "global": [] }; // Admin-only map of email -> messages
    var hasRecentMessage = false;

    for (var i = 1; i < data.length; i++) {
      var rawTime = data[i][0];
      var rowEmail = data[i][1] ? data[i][1].toString().trim() : "";
      var rowSender = data[i][2] ? data[i][2].toString().trim().toLowerCase() : "";
      var rowMsg = data[i][3] ? data[i][3].toString().trim() : "";

      if (!rowEmail || !rowMsg) continue;

      var msgDate = null;
      if (rawTime instanceof Date && !isNaN(rawTime.getTime())) {
        msgDate = rawTime;
      } else if (rawTime) {
        var parsed = new Date(rawTime);
        if (!isNaN(parsed.getTime())) msgDate = parsed;
      } else {
        msgDate = now;
        sheet.getRange(i + 1, 1).setValue(now);
      }

      var isGlobal = rowEmail.toLowerCase() === "global";
      var msgObj = {
        sender: isGlobal ? "global" : (rowSender === "user" ? "user" : "creator"),
        text: rowMsg
      };

      
      if (isCreator) {
        var key = isGlobal ? "global" : rowEmail.toLowerCase();
        if (!threads[key]) threads[key] = [];
        threads[key].push(msgObj);
      }

      // Standard user view (your own thread + Global messages)
      if (rowEmail.toLowerCase() === userEmail.toLowerCase() || isGlobal) {
        if (msgDate && (now.getTime() - msgDate.getTime() <= threeMinutesMs)) {
          hasRecentMessage = true;
        }
        messages.push(msgObj);
      }
    }

    return {
      userEmail: userEmail,
      displayName: displayName,
      isCreator: isCreator,
      messages: messages,
      threads: isCreator ? threads : null,
      hasRecentMessage: hasRecentMessage
    };
  } catch (err) {
    Logger.log("getChatData error: " + err.toString());
    return {
      userEmail: userEmail,
      displayName: displayName,
      isCreator: isCreator,
      messages: [],
      threads: isCreator ? { "global": [] } : null,
      hasRecentMessage: false
    };
  }
}

function sendChatMessage(messageText, targetThreadEmail) {
  if (!messageText || !messageText.toString().trim()) {
    return getChatData();
  }

  var rawEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(rawEmail)) {
    return getChatData();
  }

  var userEmail = rawEmail ? rawEmail.trim() : "Anonymous";
  var cleanMsg = messageText.toString().trim().slice(0, 400);

  try {
    var sheet = getOrCreateChatSheet();

    // If Logan is replying to a specific user tab or Global from the UI
    if (isCreatorUser(userEmail) && targetThreadEmail) {
      var target = targetThreadEmail.toString().trim();
      var senderLabel = target.toLowerCase() === "global" ? "Global" : "Creator";
      sheet.appendRow([new Date(), target, senderLabel, cleanMsg]);
    } else {
      // Normal user sending a message to the creator
      sheet.appendRow([new Date(), userEmail, "User", cleanMsg]);
    }

    SpreadsheetApp.flush();
  } catch (err) {
    Logger.log("sendChatMessage error: " + err.toString());
  }

  return getChatData();
}

function formatSessionDuration(totalSeconds) {
  var secs = Math.max(0, Math.floor(Number(totalSeconds) || 0));
  var hrs = Math.floor(secs / 3600);
  var mins = Math.floor((secs % 3600) / 60);
  var remSecs = secs % 60;

  if (hrs > 0) {
    return hrs + "h " + mins + "m " + remSecs + "s";
  }
  if (mins > 0) {
    return mins + "m " + remSecs + "s";
  }
  return remSecs + "s";
}

function updateActiveStatus(currentActivity, sessionSeconds) {
  var rawEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(rawEmail)) return;

  var userEmail = rawEmail ? rawEmail.trim() : "Anonymous / External User";
  var activity = (currentActivity || "Home").toString().trim();
  var formattedDuration = formatSessionDuration(sessionSeconds);
  var now = new Date();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    var sheet = getOrCreateActiveSheet();
    var data = sheet.getDataRange().getValues();
    var userRowIndex = -1;

    for (var i = 1; i < data.length; i++) {
      var rowUser = data[i][0] ? data[i][0].toString().trim() : "";
      if (rowUser.toLowerCase() === userEmail.toLowerCase()) {
        userRowIndex = i + 1;
      } else {
        // Flip other users to "No" if their last ping was over 45 seconds ago
        var rowLastSeen = data[i][3];
        if (rowLastSeen instanceof Date && (now.getTime() - rowLastSeen.getTime() > 45000)) {
          if (data[i][1] !== "No") {
            sheet.getRange(i + 1, 2).setValue("No");
          }
        }
      }
    }

    var rowValues = [[userEmail, "Yes", activity, now, formattedDuration]];
    if (userRowIndex !== -1) {
      sheet.getRange(userRowIndex, 1, 1, 5).setValues(rowValues);
    } else {
      sheet.appendRow(rowValues[0]);
    }
  } catch (err) {
    Logger.log("updateActiveStatus error: " + err.toString());
  } finally {
    lock.releaseLock();
  }
}

function refreshActiveStatuses() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    var sheet = getOrCreateActiveSheet();
    var data = sheet.getDataRange().getValues();
    var now = new Date().getTime();

    for (var i = 1; i < data.length; i++) {
      var rowLastSeen = data[i][3];
      if (rowLastSeen instanceof Date && (now - rowLastSeen.getTime() > 45000)) {
        if (data[i][1] !== "No") {
          sheet.getRange(i + 1, 2).setValue("No");
        }
      }
    }
  } catch (err) {
    Logger.log("refreshActiveStatuses error: " + err.toString());
  } finally {
    lock.releaseLock();
  }
}
function getOrCreateReviewsSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("Reviews");

  if (!sheet) {
    sheet = ss.insertSheet("Reviews");
    sheet.getRange("A1:E1")
      .setValues([["Timestamp", "User Email", "Username", "Rating", "Review"]])
      .setFontWeight("bold");
  }

  return sheet;
}

function getReviewsData() {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";

  try {
    var sheet = getOrCreateReviewsSheet();
    var data = sheet.getDataRange().getValues();
    var reviews = [];
    var userReview = null;

    for (var i = 1; i < data.length; i++) {
      var rowEmail = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
      var rowUsername = data[i][2] ? data[i][2].toString().trim() : "Anonymous";
      var rowRating = Number(data[i][3]) || 5;
      var rowText = data[i][4] ? data[i][4].toString().trim() : "";

      if (rowText) {
        reviews.push({
          username: rowUsername,
          rating: Math.min(5, Math.max(1, rowRating)),
          text: rowText
        });

        if (userEmail && rowEmail === userEmail) {
          userReview = {
            username: rowUsername,
            rating: Math.min(5, Math.max(1, rowRating)),
            text: rowText
          };
        }
      }
    }

    // Show newest reviews first
    reviews.reverse();

    return {
      reviews: reviews,
      userReview: userReview
    };
  } catch (err) {
    Logger.log("getReviewsData error: " + err.toString());
    return { reviews: [], userReview: null };
  }
}

function submitReview(username, rating, reviewText) {
  var rawEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(rawEmail)) {
    return { success: false, error: "You are blocked from submitting reviews." };
  }

  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail) {
    return { success: false, error: "Could not verify your email address." };
  }

  var cleanUsername = (username || "").toString().trim().slice(0, 32);
  var cleanText = (reviewText || "").toString().trim().slice(0, 240);
  var cleanRating = Math.min(5, Math.max(1, Math.floor(Number(rating) || 5)));

  if (!cleanUsername || !cleanText) {
    return { success: false, error: "Please enter both a username and a review." };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, error: "Server busy, try again." };
  }

  try {
    var sheet = getOrCreateReviewsSheet();
    var data = sheet.getDataRange().getValues();
    var existingRow = -1;

    // Enforce 1 review per email (updates existing row if found)
    for (var i = 1; i < data.length; i++) {
      var rowEmail = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
      if (rowEmail === userEmail) {
        existingRow = i + 1;
        break;
      }
    }

    var now = new Date();
    if (existingRow !== -1) {
      sheet.getRange(existingRow, 1, 1, 5).setValues([[now, userEmail, cleanUsername, cleanRating, cleanText]]);
    } else {
      sheet.appendRow([now, userEmail, cleanUsername, cleanRating, cleanText]);
    }

    return {
      success: true,
      updated: existingRow !== -1,
      data: getReviewsData()
    };
  } catch (err) {
    Logger.log("submitReview error: " + err.toString());
    return { success: false, error: "Failed to save review." };
  } finally {
    lock.releaseLock();
  }
}
function getOrCreateSettingsSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("Settings");

  if (!sheet) {
    sheet = ss.insertSheet("Settings");
    sheet.getRange("A1:C1")
      .setValues([["Last Updated", "User Email", "Theme Hue"]])
      .setFontWeight("bold");
  }

  return sheet;
}

function getUserThemeHue() {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail) return 145;

  try {
    var sheet = getOrCreateSettingsSheet();
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var rowEmail = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
      if (rowEmail === userEmail) {
        var val = Number(data[i][2]);
        return isNaN(val) ? 145 : Math.min(360, Math.max(0, val));
      }
    }
  } catch (err) {
    Logger.log("getUserThemeHue error: " + err.toString());
  }
  return 145;
}

function saveUserTheme(themeData) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail) || !themeData) return {success: false};

  var isHex = function(c) { return /^#[0-9a-f]{6}$/i.test(c || ""); };
  var allowedFonts = ["'Inter', sans-serif", "monospace", "'Comic Sans MS', 'Chalkboard SE', cursive", "Georgia, serif"];

  var clean = {
    name: (themeData.name || "Untitled").toString().trim().slice(0, 32) || "Untitled",
    accent: isHex(themeData.accent) ? themeData.accent : "#1b663e",
    accentBright: isHex(themeData.accentBright) ? themeData.accentBright : "#4ade80",
    bg: isHex(themeData.bg) ? themeData.bg : "#0b0d0c",
    sidebar: isHex(themeData.sidebar) ? themeData.sidebar : "#0f1210",
    card: isHex(themeData.card) ? themeData.card : "#111412",
    input: isHex(themeData.input) ? themeData.input : "#161a18",
    text: isHex(themeData.text) ? themeData.text : "#e4e8e5",
    muted: isHex(themeData.muted) ? themeData.muted : "#9ba39e",
    font: allowedFonts.indexOf(themeData.font) >= 0 ? themeData.font : "'Inter', sans-serif",
    radius: Math.min(24, Math.max(0, Math.round(Number(themeData.radius) || 10))),
    grid: themeData.grid === "0" ? "0" : "1",
    iconStyle: ["original", "emoji", "text"].indexOf(themeData.iconStyle) >= 0 ? themeData.iconStyle : "original",
    icons: Array.isArray(themeData.icons) ? themeData.icons.slice(0, 4).map(function(v) { return String(v).slice(0, 5); }) : ["⌂", "▣", "✣", "⚙"],
    sayings: Array.isArray(themeData.sayings) ? themeData.sayings.slice(0, 40).map(function(v) { return String(v).slice(0, 100); }) : [],
    bgUrl: /^https:\/\//i.test(String(themeData.bgUrl || "")) ? String(themeData.bgUrl).slice(0, 500) : ""
  };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return {success: false};
  try {
    var sheet = getOrCreateThemesSheet();
    var id = Utilities.getUuid();
    sheet.appendRow([id, new Date(), userEmail, clean.name, JSON.stringify(clean), false]);
    return {success: true, id: id};
  } catch (err) {
    Logger.log("saveUserTheme error: " + err);
    return {success: false};
  } finally {
    lock.releaseLock();
  }
}// User-created themes are stored separately from the Settings hue row.



function getOrCreateThemesSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("Themes");
  if (!sheet) sheet = ss.insertSheet("Themes");
  if (sheet.getLastRow() === 0) {
    sheet.getRange("A1:F1")
      .setValues([["Theme ID", "Last Updated", "User Email", "Theme Name", "Theme JSON", "Public"]])
      .setFontWeight("bold");
  } else if (sheet.getLastColumn() < 6) {
    sheet.getRange(1, 6).setValue("Public").setFontWeight("bold");
  }
  return sheet;
}

function getUserThemes() {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail)) return [];

  try {
    var sheet = getOrCreateThemesSheet();
    var rows = sheet.getDataRange().getValues();
    var themes = [];

    for (var i = 1; i < rows.length; i++) {
      var rowEmail = (rows[i][2] || "").toString().trim().toLowerCase();
      if (rowEmail !== userEmail) continue;

      try {
        var rawJson = rows[i][4] ? rows[i][4].toString() : "{}";
        var theme = JSON.parse(rawJson);
        theme.id = rows[i][0].toString();
        theme.name = rows[i][3] ? rows[i][3].toString() : (theme.name || "Untitled");
        theme.isPublic = String(rows[i][5]).toLowerCase() === "true";
        themes.push(theme);
      } catch (parseErr) {
        Logger.log("Theme parse error on row " + (i + 1) + ": " + parseErr);
      }
    }
    return themes.reverse(); // Newest first
  } catch (err) {
    Logger.log("getUserThemes error: " + err);
    return [];
  }
}

function getPublicThemes() {
  var rawEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(rawEmail)) return [];

  try {
    var sheet = getOrCreateThemesSheet();
    var rows = sheet.getDataRange().getValues();
    var themes = [];

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][5]).toLowerCase() !== "true") continue;

      try {
        var rawJson = rows[i][4] ? rows[i][4].toString() : "{}";
        var theme = JSON.parse(rawJson);
        theme.id = rows[i][0].toString();
        theme.name = rows[i][3] ? rows[i][3].toString() : (theme.name || "Untitled");
        theme.creator = "Community member";
        themes.push(theme);
      } catch (parseErr) {}
    }
    return themes.reverse();
  } catch (err) {
    Logger.log("getPublicThemes error: " + err);
    return [];
  }
}

function saveUserTheme(themeData) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail) || !themeData) {
    return { success: false, error: "Unauthorized or invalid data." };
  }

  var isHex = function(c) { return /^#[0-9a-f]{6}$/i.test((c || "").toString().trim()); };
  var cleanFont = (themeData.font || "'Inter', sans-serif").toString().replace(/[{};<>]/g, "").trim().slice(0, 80);
  if (!cleanFont) cleanFont = "'Inter', sans-serif";

  var clean = {
    name: (themeData.name || "Untitled").toString().trim().slice(0, 32) || "Untitled",
    accent: isHex(themeData.accent) ? themeData.accent : "#1b663e",
    accentBright: isHex(themeData.accentBright) ? themeData.accentBright : "#4ade80",
    bg: isHex(themeData.bg) ? themeData.bg : "#0b0d0c",
    sidebar: isHex(themeData.sidebar) ? themeData.sidebar : "#0f1210",
    card: isHex(themeData.card) ? themeData.card : "#111412",
    input: isHex(themeData.input) ? themeData.input : "#161a18",
    text: isHex(themeData.text) ? themeData.text : "#e4e8e5",
    muted: isHex(themeData.muted) ? themeData.muted : "#9ba39e",
    font: cleanFont,
    radius: Math.min(24, Math.max(0, Math.round(Number(themeData.radius) || 10))),
    grid: String(themeData.grid) === "0" ? "0" : "1",
    iconStyle: ["original", "emoji", "text"].indexOf(themeData.iconStyle) >= 0 ? themeData.iconStyle : "original",
    icons: Array.isArray(themeData.icons)
      ? themeData.icons.slice(0, 4).map(function(v) { return String(v).slice(0, 8); })
      : ["⌂", "▣", "✣", "⚙"],
    sayings: Array.isArray(themeData.sayings)
      ? themeData.sayings.slice(0, 40).map(function(v) { return String(v).slice(0, 100); })
      : [],
    bgUrl: /^https:\/\//i.test(String(themeData.bgUrl || "")) ? String(themeData.bgUrl).slice(0, 500) : ""
  };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, error: "Server busy." };

  try {
    var sheet = getOrCreateThemesSheet();
    var id = Utilities.getUuid();
    sheet.appendRow([id, new Date(), userEmail, clean.name, JSON.stringify(clean), false]);
    SpreadsheetApp.flush(); // Forces immediate write to Google Sheets
    return { success: true, id: id, theme: clean };
  } catch (err) {
    Logger.log("saveUserTheme error: " + err);
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}

function setThemePublic(themeId, makePublic) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail) || !themeId) return { success: false };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false };

  try {
    var sheet = getOrCreateThemesSheet();
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(themeId) && String(rows[i][2]).trim().toLowerCase() === userEmail) {
        sheet.getRange(i + 1, 6).setValue(Boolean(makePublic));
        sheet.getRange(i + 1, 2).setValue(new Date());
        SpreadsheetApp.flush();
        return { success: true, isPublic: Boolean(makePublic) };
      }
    }
    return { success: false };
  } catch (err) {
    Logger.log("setThemePublic error: " + err);
    return { success: false };
  } finally {
    lock.releaseLock();
  }
}

function deleteUserTheme(themeId) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail) || !themeId) return { success: false };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false };

  try {
    var sheet = getOrCreateThemesSheet();
    var data = sheet.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]) === String(themeId) && String(data[i][2]).trim().toLowerCase() === userEmail) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true };
      }
    }
    return { success: false };
  } catch (err) {
    Logger.log("deleteUserTheme error: " + err);
    return { success: false };
  } finally {
    lock.releaseLock();
  }
}


function isHighscoreAdmin(email) {
  var clean = (email || "").toString().trim().toLowerCase();
  return ADMIN_EMAILS.indexOf(clean) !== -1;
}

function getOrCreateHighscoresSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("Highscores");
  if (!sheet) {
    sheet = ss.insertSheet("Highscores");
    sheet.getRange("A1:K1")
      .setValues([[
        "Post ID", "Timestamp", "User Email", "Display Name",
        "Game Name", "Title", "Description", "Score",
        "Screenshot", "Status", "Likes"
      ]])
      .setFontWeight("bold");
  }
  return sheet;
}

function getHighscoresData() {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  var admin = isHighscoreAdmin(userEmail);

  try {
    var sheet = getOrCreateHighscoresSheet();
    var rows = sheet.getDataRange().getValues();
    var approved = [];
    var pending = [];

    for (var i = 1; i < rows.length; i++) {
      var id = (rows[i][0] || "").toString();
      if (!id) continue;

      var status = (rows[i][9] || "Pending").toString().trim();
      var likedBy = [];
      try {
        likedBy = JSON.parse(rows[i][10] || "[]");
        if (!Array.isArray(likedBy)) likedBy = [];
      } catch (e) {
        likedBy = [];
      }

      var post = {
        id: id,
        timestamp: rows[i][1] instanceof Date ? rows[i][1].toLocaleDateString() : String(rows[i][1] || ""),
        author: (rows[i][3] || "Anonymous").toString(),
        game: (rows[i][4] || "").toString(),
        title: (rows[i][5] || "").toString(),
        description: (rows[i][6] || "").toString(),
        score: (rows[i][7] || "").toString(),
        screenshot: (rows[i][8] || "").toString(),
        status: status,
        likeCount: likedBy.length,
        userLiked: userEmail ? likedBy.indexOf(userEmail) !== -1 : false
      };

      // Only attach real submitter email if the viewer is the admin
      if (admin) {
        post.realEmail = (rows[i][2] || "Unknown").toString();
      }

      if (status === "Approved") {
        approved.push(post);
      } else if (admin) {
        pending.push(post);
      }
    }

    return {
      isAdmin: admin,
      approved: approved.reverse(),
      pending: pending.reverse()
    };
  } catch (err) {
    Logger.log("getHighscoresData error: " + err);
    return { isAdmin: admin, approved: [], pending: [] };
  }
}

function submitHighscore(payload) {
  var rawEmail = Session.getActiveUser().getEmail();
  if (isUserBlocked(rawEmail)) {
    return { success: false, error: "You are blocked from posting." };
  }

  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "anonymous";
  var isAnon = Boolean(payload && payload.anonymous);
  var defaultName = rawEmail ? rawEmail.split("@")[0] : "Guest";
  var displayName = isAnon
    ? "Anonymous"
    : ((payload.displayName || defaultName).toString().trim().slice(0, 32) || defaultName);

  var game = (payload.game || "").toString().trim().slice(0, 60);
  var title = (payload.title || "").toString().trim().slice(0, 60);
  var desc = (payload.description || "").toString().trim().slice(0, 240);
  var score = (payload.score || "").toString().trim().slice(0, 40);
  var screenshot = (payload.screenshot || "").toString().trim();

  if (!game || !title || !score) {
    return { success: false, error: "Game name, title, and score are required." };
  }

  // Allow safe HTTPS links or resized base64 data images under 45,000 chars (Google Sheets cell limit is 50k)
  var validShot = "";
  if (/^https:\/\//i.test(screenshot) && screenshot.length <= 500) {
    validShot = screenshot;
  } else if (/^data:image\/(png|jpeg|jpg|webp);base64,/i.test(screenshot) && screenshot.length <= 45000) {
    validShot = screenshot;
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, error: "Server busy." };

  try {
    var sheet = getOrCreateHighscoresSheet();
    var id = Utilities.getUuid();
    // Auto-approve if posted by admin, otherwise set to Pending
    var initialStatus = isHighscoreAdmin(userEmail) ? "Approved" : "Pending";

    sheet.appendRow([
      id, new Date(), userEmail, displayName,
      game, title, desc, score,
      validShot, initialStatus, "[]"
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      autoApproved: initialStatus === "Approved",
      data: getHighscoresData()
    };
  } catch (err) {
    Logger.log("submitHighscore error: " + err);
    return { success: false, error: "Failed to submit post." };
  } finally {
    lock.releaseLock();
  }
}

function toggleHighscoreLike(postId) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail) || !postId) return getHighscoresData();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return getHighscoresData();

  try {
    var sheet = getOrCreateHighscoresSheet();
    var rows = sheet.getDataRange().getValues();

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(postId)) {
        var likedBy = [];
        try { likedBy = JSON.parse(rows[i][10] || "[]"); } catch (e) { likedBy = []; }
        if (!Array.isArray(likedBy)) likedBy = [];

        var idx = likedBy.indexOf(userEmail);
        if (idx === -1) {
          likedBy.push(userEmail);
        } else {
          likedBy.splice(idx, 1);
        }

        sheet.getRange(i + 1, 11).setValue(JSON.stringify(likedBy));
        SpreadsheetApp.flush();
        break;
      }
    }
  } catch (err) {
    Logger.log("toggleHighscoreLike error: " + err);
  } finally {
    lock.releaseLock();
  }

  return getHighscoresData();
}

// Admin-only: Approve, Unapprove (Pending), Edit, or Delete a post
function adminManageHighscore(action, postId, updates) {
  var rawEmail = Session.getActiveUser().getEmail();
  if (!isHighscoreAdmin(rawEmail) || !postId) {
    return { success: false, error: "Unauthorized" };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, error: "Server busy." };

  try {
    var sheet = getOrCreateHighscoresSheet();
    var rows = sheet.getDataRange().getValues();

    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(postId)) {
        var rowNum = i + 1;

        if (action === "delete") {
          sheet.deleteRow(rowNum);
        } else if (action === "approve") {
          sheet.getRange(rowNum, 10).setValue("Approved");
        } else if (action === "pending") {
          sheet.getRange(rowNum, 10).setValue("Pending");
        } else if (action === "edit" && updates) {
          if (updates.author !== undefined) sheet.getRange(rowNum, 4).setValue(String(updates.author).trim().slice(0, 32));
          if (updates.game !== undefined) sheet.getRange(rowNum, 5).setValue(String(updates.game).trim().slice(0, 60));
          if (updates.title !== undefined) sheet.getRange(rowNum, 6).setValue(String(updates.title).trim().slice(0, 60));
          if (updates.description !== undefined) sheet.getRange(rowNum, 7).setValue(String(updates.description).trim().slice(0, 240));
          if (updates.score !== undefined) sheet.getRange(rowNum, 8).setValue(String(updates.score).trim().slice(0, 40));
          if (updates.status === "Approved" || updates.status === "Pending") {
            sheet.getRange(rowNum, 10).setValue(updates.status);
          }
        }

        SpreadsheetApp.flush();
        return { success: true, data: getHighscoresData() };
      }
    }
    return { success: false, error: "Post not found." };
  } catch (err) {
    Logger.log("adminManageHighscore error: " + err);
    return { success: false, error: err.toString() };
  } finally {
    lock.releaseLock();
  }
}
function getOrCreateBrowserTabsSheet() {
  var ss = SpreadsheetApp.openById("15k563CLR2Ocq7EaBj4rM3tpGlcBitnHm_UPne68dusc");
  var sheet = ss.getSheetByName("BrowserTabs");
  if (!sheet) sheet = ss.insertSheet("BrowserTabs");

  if (sheet.getMaxColumns() < 5) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 5 - sheet.getMaxColumns());
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange("D:D").setNumberFormat("@"); // keep the JSON as plain text
  }
  sheet.getRange("A1:E1")
    .setValues([["Last Updated", "User Email", "Active Tab ID", "Tabs JSON", "Client Updated At"]])
    .setFontWeight("bold");
  return sheet;
}

function getUserBrowserTabs() {
  var empty = { activeTabId: "", tabs: [], updatedAt: 0 };
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail || isUserBlocked(rawEmail)) return empty;

  try {
    var sheet = getOrCreateBrowserTabsSheet();
    var last = sheet.getLastRow();
    if (last < 2) return empty;

    var rows = sheet.getRange(2, 1, last - 1, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][1]).trim().toLowerCase() === userEmail) {
        var tabs = [];
        try { tabs = JSON.parse(rows[i][3] || "[]"); } catch (e) {}
        return {
          activeTabId: String(rows[i][2] || ""),
          tabs: Array.isArray(tabs) ? tabs : [],
          updatedAt: Number(rows[i][4]) || 0
        };
      }
    }
  } catch (err) {
    Logger.log("getUserBrowserTabs error: " + err);
  }
  return empty;
}

function saveUserBrowserTabs(payload) {
  var rawEmail = Session.getActiveUser().getEmail();
  var userEmail = rawEmail ? rawEmail.trim().toLowerCase() : "";
  if (!userEmail) return { success: false, error: "Could not verify your email." };
  if (!payload) return { success: false, error: "No data." };
  if (isUserBlocked(rawEmail)) return { success: false, error: "Blocked." };

  var rawTabs = Array.isArray(payload.tabs) ? payload.tabs.slice(0, 15) : [];
  var cleanTabs = rawTabs.map(function(t) {
    return {
      id: String(t.id || "").slice(0, 40),
      title: String(t.title || "New Tab").trim().slice(0, 60) || "New Tab",
      rawUrl: String(t.rawUrl || "").trim().slice(0, 1000)
    };
  });

  var activeTabId = String(payload.activeTabId || "").slice(0, 40);
  var clientUpdatedAt = Number(payload.updatedAt) || Date.now();
  var jsonStr = JSON.stringify(cleanTabs);
  if (jsonStr.length > 45000) return { success: false, error: "Too much tab data." };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: "Server busy." };

  try {
    var sheet = getOrCreateBrowserTabsSheet();
    var last = sheet.getLastRow();
    var existingRow = -1;

    if (last >= 2) {
      var emails = sheet.getRange(2, 2, last - 1, 1).getValues();
      for (var i = 0; i < emails.length; i++) {
        if (String(emails[i][0]).trim().toLowerCase() === userEmail) {
          existingRow = i + 2;
          break;
        }
      }
    }

    var rowValues = [[new Date(), userEmail, activeTabId, jsonStr, clientUpdatedAt]];
    if (existingRow !== -1) {
      sheet.getRange(existingRow, 1, 1, 5).setValues(rowValues);
    } else {
      sheet.appendRow(rowValues[0]);
    }
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    Logger.log("saveUserBrowserTabs error: " + err);
    return { success: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}
