/**
 * 團隊步數紀錄與 PK 看板系統 - Google Apps Script 後端 (V3.3)
 */

var SPREADSHEET_ID = "1d_e68s6r24FFxqfxI5MGZForI28nR731wxZg3FneEcc";
var DRIVE_FOLDER_ID = "1qtM8CM2vmyT1NLpyLXdL9E4Or1yiw18s";
var CURRENT_APP_VERSION = "V3.3";

var RELEASE_NOTES = {
  version: CURRENT_APP_VERSION,
  title: "系統改版更新通知 (V3.3)",
  date: "2026-12-12",
  items: [
    {
      tag: "帳號安全",
      title: "新增個人修改密碼與管理員重置密碼",
      desc: "每位成員可於右上角「個人設定」自行變更登入密碼；若忘記密碼，可聯繫管理員於後台協助重置為臨時密碼。"
    },
    {
      tag: "視覺升級",
      title: "手機版 PK 戰況卡片與完整數據指標",
      desc: "排行榜顯示「活動日均步數」、「達標天數 / 活動天數」與「名次差距」，手機瀏覽為前三名獎牌戰況卡片。"
    },
    {
      tag: "體驗優化",
      title: "跨活動共享打卡與自動跳回排行榜",
      desc: "每日僅需打卡一次即可同步所有已參加活動，送出後自動跳轉回排行榜查看最新名次。"
    }
  ]
};

function doGet(e) {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("團隊步數紀錄與 PK 看板系統")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function hashPassword(password) {
  var rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password));
  var txtHash = "";
  for (var i = 0; i < rawHash.length; i++) {
    var hashVal = rawHash[i];
    if (hashVal < 0) hashVal += 256;
    var hex = hashVal.toString(16);
    if (hex.length === 1) hex = "0" + hex;
    txtHash += hex;
  }
  return txtHash;
}

function formatDateStr(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "GMT+8", "yyyy-MM-dd");
  }
  return String(val).trim().substring(0, 10);
}

function formatTimeStr(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "GMT+8", "yyyy-MM-dd HH:mm:ss");
  }
  return String(val).trim();
}

function getLastDataRowIndex(sheet) {
  var values = sheet.getDataRange().getValues();
  for (var i = values.length - 1; i >= 0; i--) {
    var rowHasData = values[i].some(function(cell) {
      return cell !== "" && cell !== null && cell !== undefined;
    });
    if (rowHasData) {
      return i + 1;
    }
  }
  return 0;
}

function normalizeLoginInput(accountId) {
  var raw = String(accountId || "").trim();
  if (!raw) return "";
  return raw.split("@")[0].trim().toLowerCase();
}

function initSpreadsheetIfNeeded() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  var usersSheet = ss.getSheetByName("Users");
  if (!usersSheet) {
    usersSheet = ss.insertSheet("Users");
    usersSheet.getRange(1, 1, 1, 9).setValues([[
      "Account_ID", "Password_Hash", "User_Name", "Department",
      "Daily_Goal", "Role", "Status", "Created_At", "Last_Read_Version"
    ]]);
    usersSheet.getRange(2, 1, 1, 9).setValues([[
      "admin", hashPassword("123456"), "系統管理員", "管理部",
      10000, "ADMIN", "ACTIVE", new Date(), ""
    ]]);
  } else {
    if (usersSheet.getLastColumn() < 9) {
      usersSheet.getRange(1, 9).setValue("Last_Read_Version");
    }
  }

  var eventsSheet = ss.getSheetByName("Events");
  if (!eventsSheet) {
    eventsSheet = ss.insertSheet("Events");
    eventsSheet.getRange(1, 1, 1, 12).setValues([[
      "Event_ID", "Event_Name", "Event_Type", "Teams_List",
      "Start_Date", "End_Date", "Target_Steps", "Status",
      "Created_At", "Visibility", "Creator_ID", "Event_Note"
    ]]);
  } else {
    if (eventsSheet.getLastColumn() < 11) {
      eventsSheet.getRange(1, 10).setValue("Visibility");
      eventsSheet.getRange(1, 11).setValue("Creator_ID");
    }
    if (eventsSheet.getLastColumn() < 12) {
      eventsSheet.getRange(1, 12).setValue("Event_Note");
    }
  }

  var membersSheet = ss.getSheetByName("Event_Members");
  if (!membersSheet) {
    membersSheet = ss.insertSheet("Event_Members");
    membersSheet.getRange(1, 1, 1, 4).setValues([[
      "Event_ID", "Account_ID", "Team_Name", "Joined_At"
    ]]);
  }

  var logSheet = ss.getSheetByName("Step_Logs");
  if (!logSheet) {
    logSheet = ss.insertSheet("Step_Logs");
    logSheet.getRange(1, 1, 1, 9).setValues([[
      "Log_ID", "Event_ID", "Timestamp", "Account_ID",
      "User_Name", "Record_Date", "Steps", "Image_URL", "Note"
    ]]);
  }

  return ss;
}

function findUserRow(accountId) {
  var ss = initSpreadsheetIfNeeded();
  var sheet = ss.getSheetByName("Users");
  var data = sheet.getDataRange().getValues();
  var cleanInput = normalizeLoginInput(accountId);
  if (!cleanInput) return null;

  for (var i = 1; i < data.length; i++) {
    var storedId = String(data[i][0] || "").trim();
    if (!storedId) continue;
    var storedLower = storedId.toLowerCase();
    var storedPrefix = storedLower.split("@")[0];
    if (storedLower === cleanInput || storedPrefix === cleanInput) {
      return {
        rowIndex: i + 1,
        user: {
          accountId: storedId,
          passwordHash: String(data[i][1] || ""),
          userName: String(data[i][2] || ""),
          department: String(data[i][3] || ""),
          dailyGoal: Number(data[i][4] || 8000),
          role: String(data[i][5] || "USER").trim().toUpperCase(),
          status: String(data[i][6] || "ACTIVE").trim().toUpperCase(),
          lastReadVersion: String(data[i][8] || "").trim()
        }
      };
    }
  }
  return null;
}

function authenticateUser(accountId, password) {
  var found = findUserRow(accountId);
  if (!found) {
    return { valid: false, error: "找不到此帳號，請確認輸入是否正確。" };
  }
  if (found.user.status !== "ACTIVE") {
    return { valid: false, error: "此帳號目前為停用狀態，請聯繫管理員。" };
  }
  var inputHash = hashPassword(password);
  if (inputHash !== found.user.passwordHash) {
    return { valid: false, error: "密碼錯誤，請重新輸入。" };
  }
  return { valid: true, user: found.user, rowIndex: found.rowIndex };
}

function loginUser(accountId, password) {
  try {
    var auth = authenticateUser(accountId, password);
    if (!auth.valid) {
      return { success: false, error: auth.error };
    }
    return {
      success: true,
      user: {
        accountId: auth.user.accountId,
        userName: auth.user.userName,
        department: auth.user.department,
        dailyGoal: auth.user.dailyGoal,
        role: auth.user.role,
        lastReadVersion: auth.user.lastReadVersion
      }
    };
  } catch (err) {
    return { success: false, error: "登入系統異常：" + err.message };
  }
}

function registerUser(payload) {
  try {
    var rawId = String(payload.accountId || "").trim();
    if (!rawId) {
      return { success: false, error: "請輸入帳號 ID。" };
    }
    if (rawId.indexOf("@") !== -1) {
      return { success: false, error: "帳號請勿使用 Email 格式（勿含 @ 符號）。" };
    }
    if (!/^[A-Za-z0-9._-]{2,32}$/.test(rawId)) {
      return { success: false, error: "帳號僅能使用英文、數字、點(.)、底線(_)或連字號(-)，長度 2~32 字元。" };
    }
    var password = String(payload.password || "");
    if (password.length < 4) {
      return { success: false, error: "密碼長度至少需 4 個字元。" };
    }
    var userName = String(payload.userName || "").trim();
    if (!userName) {
      return { success: false, error: "請輸入姓名或暱稱。" };
    }
    var department = String(payload.department || "未分類").trim();
    var dailyGoal = Number(payload.dailyGoal || 8000);
    if (isNaN(dailyGoal) || dailyGoal < 1000) dailyGoal = 8000;

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    var existing = findUserRow(rawId);
    if (existing) {
      return { success: false, error: "此帳號名稱已被使用（或與現有帳號 @ 前綴重複），請換一個帳號。" };
    }

    var nextRow = getLastDataRowIndex(sheet) + 1;
    sheet.getRange(nextRow, 1, 1, 9).setValues([[
      rawId,
      hashPassword(password),
      userName,
      department,
      dailyGoal,
      "USER",
      "ACTIVE",
      new Date(),
      ""
    ]]);

    return {
      success: true,
      user: {
        accountId: rawId,
        userName: userName,
        department: department,
        dailyGoal: dailyGoal,
        role: "USER",
        lastReadVersion: ""
      }
    };
  } catch (err) {
    return { success: false, error: "註冊失敗：" + err.message };
  }
}

function markReleaseNoteRead(authPayload) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) {
      return { success: false, error: auth.error };
    }
    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    sheet.getRange(auth.rowIndex, 9).setValue(CURRENT_APP_VERSION);
    return { success: true, version: CURRENT_APP_VERSION };
  } catch (err) {
    return { success: false, error: "更新已讀狀態失敗：" + err.message };
  }
}

function getDashboardData(authPayload, requestedEventId) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) {
      return { success: false, error: auth.error };
    }
    var currentUser = auth.user;
    var isAdmin = currentUser.role === "ADMIN";
    var lowerMe = currentUser.accountId.toLowerCase();

    var ss = initSpreadsheetIfNeeded();
    var todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
    var todayMs = new Date(todayStr + "T00:00:00+08:00").getTime();

    var usersData = ss.getSheetByName("Users").getDataRange().getValues();
    var allUsersMap = {};
    var allUsersList = [];
    for (var u = 1; u < usersData.length; u++) {
      var uId = String(usersData[u][0] || "").trim();
      if (!uId) continue;
      var uObj = {
        accountId: uId,
        userName: String(usersData[u][2] || ""),
        department: String(usersData[u][3] || ""),
        dailyGoal: Number(usersData[u][4] || 8000),
        role: String(usersData[u][5] || "USER").trim().toUpperCase(),
        status: String(usersData[u][6] || "ACTIVE").trim().toUpperCase(),
        createdAt: formatTimeStr(usersData[u][7])
      };
      allUsersMap[uId.toLowerCase()] = uObj;
      allUsersList.push(uObj);
    }

    var membersData = ss.getSheetByName("Event_Members").getDataRange().getValues();
    var eventMembersMap = {};
    var myJoinedEventIds = {};
    for (var m = 1; m < membersData.length; m++) {
      var mEvId = String(membersData[m][0] || "").trim();
      var mAccId = String(membersData[m][1] || "").trim();
      if (!mEvId || !mAccId) continue;
      if (!eventMembersMap[mEvId]) eventMembersMap[mEvId] = [];
      eventMembersMap[mEvId].push({
        accountId: mAccId,
        teamName: String(membersData[m][2] || "個人").trim(),
        joinedAt: formatTimeStr(membersData[m][3])
      });
      if (mAccId.toLowerCase() === lowerMe) {
        myJoinedEventIds[mEvId] = String(membersData[m][2] || "個人").trim();
      }
    }

    var eventsData = ss.getSheetByName("Events").getDataRange().getValues();
    var visibleEvents = [];
    var pendingEvents = [];
    var adminAllEvents = [];

    for (var e = 1; e < eventsData.length; e++) {
      var evId = String(eventsData[e][0] || "").trim();
      if (!evId) continue;
      var evStatus = String(eventsData[e][7] || "Active").trim();
      var evVisibility = String(eventsData[e][9] || "PUBLIC").trim().toUpperCase();
      if (evVisibility !== "PRIVATE") evVisibility = "PUBLIC";
      var evCreator = String(eventsData[e][10] || "").trim();
      var evNote = String(eventsData[e][11] || "").trim();
      var startDateStr = formatDateStr(eventsData[e][4]);
      var endDateStr = formatDateStr(eventsData[e][5]);
      var teamsArr = String(eventsData[e][3] || "")
        .split(",")
        .map(function(t) { return t.trim(); })
        .filter(function(t) { return t.length > 0; });

      var evObj = {
        eventId: evId,
        eventName: String(eventsData[e][1] || "").trim(),
        eventType: String(eventsData[e][2] || "PERSONAL").trim().toUpperCase(),
        teamsList: teamsArr,
        startDate: startDateStr,
        endDate: endDateStr,
        targetSteps: Number(eventsData[e][6] || 10000),
        status: evStatus,
        createdAt: formatTimeStr(eventsData[e][8]),
        visibility: evVisibility,
        creatorId: evCreator,
        eventNote: evNote,
        isJoined: !!myJoinedEventIds[evId],
        myTeam: myJoinedEventIds[evId] || "",
        memberCount: (eventMembersMap[evId] || []).length
      };

      if (evStatus === "Pending") {
        if (isAdmin || evCreator.toLowerCase() === lowerMe) {
          pendingEvents.push(evObj);
        }
      }

      if (isAdmin) {
        adminAllEvents.push(evObj);
      }

      if (evStatus !== "Active" && evStatus !== "Ended") {
        continue;
      }

      var canSeePrivate = isAdmin || evCreator.toLowerCase() === lowerMe || evObj.isJoined;
      if (evVisibility === "PRIVATE" && !canSeePrivate) {
        continue;
      }

      var endMs = endDateStr ? new Date(endDateStr + "T00:00:00+08:00").getTime() : todayMs;
      var diffDays = Math.floor((todayMs - endMs) / 86400000);
      var isEnded = (evStatus === "Ended") || (endDateStr && todayStr > endDateStr);

      if (isEnded && diffDays > 10) {
        continue;
      }

      evObj.isEnded = isEnded;
      evObj.sortTier = isEnded ? 3 : (evObj.isJoined ? 1 : 2);
      evObj.dropdownLabel = (evObj.sortTier === 1 ? "[已參加] " : (evObj.sortTier === 2 ? "[未參加] " : "[已結束] ")) +
        evObj.eventName + (evVisibility === "PRIVATE" ? " (私人)" : "");

      visibleEvents.push(evObj);
    }

    visibleEvents.sort(function(a, b) {
      if (a.sortTier !== b.sortTier) return a.sortTier - b.sortTier;
      if (a.startDate !== b.startDate) return b.startDate.localeCompare(a.startDate);
      return a.eventName.localeCompare(b.eventName);
    });

    var activeEvent = null;
    if (requestedEventId) {
      for (var v = 0; v < visibleEvents.length; v++) {
        if (visibleEvents[v].eventId === requestedEventId) {
          activeEvent = visibleEvents[v];
          break;
        }
      }
    }
    if (!activeEvent && visibleEvents.length > 0) {
      activeEvent = visibleEvents[0];
    }

    var logsData = ss.getSheetByName("Step_Logs").getDataRange().getValues();
    var globalDailyLatestMap = {};

    for (var l = 1; l < logsData.length; l++) {
      var lId = String(logsData[l][0] || "").trim();
      var lAcc = String(logsData[l][3] || "").trim();
      var lDate = formatDateStr(logsData[l][5]);
      if (!lId || !lAcc || !lDate) continue;

      var key = lAcc.toLowerCase() + "|" + lDate;
      globalDailyLatestMap[key] = {
        logId: lId,
        eventId: String(logsData[l][1] || "GLOBAL").trim(),
        timestamp: formatTimeStr(logsData[l][2]),
        accountId: lAcc,
        userName: String(logsData[l][4] || "").trim(),
        date: lDate,
        steps: Number(logsData[l][6] || 0),
        imageUrl: String(logsData[l][7] || "").trim(),
        note: String(logsData[l][8] || "").trim()
      };
    }

    var myAllStepLogs = [];
    Object.keys(globalDailyLatestMap).forEach(function(k) {
      var item = globalDailyLatestMap[k];
      if (item.accountId.toLowerCase() === lowerMe) {
        myAllStepLogs.push(item);
      }
    });
    myAllStepLogs.sort(function(a, b) {
      return b.date.localeCompare(a.date);
    });

    var myTodayKey = lowerMe + "|" + todayStr;
    var myTodayRecord = globalDailyLatestMap[myTodayKey] || null;

    var eventSummary = null;
    var memberLeaderboard = [];
    var teamLeaderboard = [];
    var dailySnapshot = [];
    var myEventLogs = [];
    var activeEventRoster = [];

    if (activeEvent) {
      var rawMembers = eventMembersMap[activeEvent.eventId] || [];
      var memberInfoMap = {};
      rawMembers.forEach(function(rm) {
        var uInfo = allUsersMap[rm.accountId.toLowerCase()] || {
          accountId: rm.accountId,
          userName: rm.accountId,
          department: "未分類",
          dailyGoal: activeEvent.targetSteps
        };
        var mObj = {
          accountId: rm.accountId,
          userName: uInfo.userName || rm.accountId,
          department: uInfo.department || "未分類",
          teamName: rm.teamName || "個人",
          joinedAt: rm.joinedAt
        };
        memberInfoMap[rm.accountId.toLowerCase()] = mObj;
        activeEventRoster.push(mObj);
      });

      var eventMemberStats = {};
      Object.keys(memberInfoMap).forEach(function(mLower) {
        var info = memberInfoMap[mLower];
        eventMemberStats[mLower] = {
          accountId: info.accountId,
          userName: info.userName,
          department: info.department,
          teamName: info.teamName,
          totalSteps: 0,
          activeDays: 0,
          achievedDays: 0,
          todaySteps: 0,
          logs: []
        };
      });

      var eventTotalSteps = 0;
      var eventTotalCheckins = 0;
      var todayCheckedCount = 0;
      var todayAchievedCount = 0;
      var dailyLogsByDate = {};

      Object.keys(globalDailyLatestMap).forEach(function(k) {
        var rec = globalDailyLatestMap[k];
        var rLower = rec.accountId.toLowerCase();
        if (!eventMemberStats[rLower]) return;
        if (activeEvent.startDate && rec.date < activeEvent.startDate) return;
        if (activeEvent.endDate && rec.date > activeEvent.endDate) return;

        var st = eventMemberStats[rLower];
        st.totalSteps += rec.steps;
        st.activeDays += 1;
        if (rec.steps >= activeEvent.targetSteps) {
          st.achievedDays += 1;
        }
        if (rec.date === todayStr) {
          st.todaySteps = rec.steps;
          todayCheckedCount += 1;
          if (rec.steps >= activeEvent.targetSteps) {
            todayAchievedCount += 1;
          }
        }
        st.logs.push(rec);

        eventTotalSteps += rec.steps;
        eventTotalCheckins += 1;

        if (!dailyLogsByDate[rec.date]) dailyLogsByDate[rec.date] = [];
        dailyLogsByDate[rec.date].push({
          logId: rec.logId,
          accountId: st.accountId,
          userName: st.userName,
          teamName: st.teamName,
          date: rec.date,
          steps: rec.steps,
          achieved: rec.steps >= activeEvent.targetSteps,
          imageUrl: rec.imageUrl,
          note: rec.note
        });

        if (rLower === lowerMe) {
          myEventLogs.push(rec);
        }
      });

      var startMs = activeEvent.startDate ? new Date(activeEvent.startDate + "T00:00:00+08:00").getTime() : todayMs;
      var endBoundStr = (activeEvent.endDate && activeEvent.endDate < todayStr) ? activeEvent.endDate : todayStr;
      var endBoundMs = new Date(endBoundStr + "T00:00:00+08:00").getTime();
      var elapsedDays = Math.max(1, Math.floor((endBoundMs - startMs) / 86400000) + 1);
      var fullEndMs = activeEvent.endDate ? new Date(activeEvent.endDate + "T00:00:00+08:00").getTime() : endBoundMs;
      var totalEventDays = Math.max(1, Math.floor((fullEndMs - startMs) / 86400000) + 1);
      var eventGoalCumulative = activeEvent.targetSteps * totalEventDays;

      Object.keys(eventMemberStats).forEach(function(mLower) {
        var st = eventMemberStats[mLower];
        st.logs.sort(function(a, b) { return b.date.localeCompare(a.date); });
        var eventAvgSteps = Math.round(st.totalSteps / elapsedDays);
        var checkinAvgSteps = st.activeDays > 0 ? Math.round(st.totalSteps / st.activeDays) : 0;
        var achievementRate = Math.min(999, Math.round((st.totalSteps / Math.max(1, eventGoalCumulative)) * 100));
        var isCumulativeAchieved = st.totalSteps >= (activeEvent.targetSteps * elapsedDays);

        memberLeaderboard.push({
          accountId: st.accountId,
          userName: st.userName,
          department: st.department,
          teamName: st.teamName,
          totalSteps: st.totalSteps,
          activeDays: st.activeDays,
          achievedDays: st.achievedDays,
          elapsedDays: elapsedDays,
          totalEventDays: totalEventDays,
          todaySteps: st.todaySteps,
          todayAchieved: st.todaySteps >= activeEvent.targetSteps,
          eventAvgSteps: eventAvgSteps,
          checkinAvgSteps: checkinAvgSteps,
          achievementRate: achievementRate,
          isCumulativeAchieved: isCumulativeAchieved,
          logs: st.logs
        });
      });

      memberLeaderboard.sort(function(a, b) {
        if (b.totalSteps !== a.totalSteps) return b.totalSteps - a.totalSteps;
        return b.todaySteps - a.todaySteps;
      });
      for (var r = 0; r < memberLeaderboard.length; r++) {
        memberLeaderboard[r].rank = r + 1;
        if (r === 0) {
          if (memberLeaderboard.length > 1) {
            var lead = memberLeaderboard[0].totalSteps - memberLeaderboard[1].totalSteps;
            memberLeaderboard[r].rankGapText = lead > 0 ? ("領先第 2 名 " + lead.toLocaleString() + " 步") : "與第 2 名並列領先";
          } else {
            memberLeaderboard[r].rankGapText = "目前暫居榜首";
          }
        } else {
          var gap = memberLeaderboard[r - 1].totalSteps - memberLeaderboard[r].totalSteps;
          memberLeaderboard[r].rankGapText = gap > 0 ? ("距前一名差 " + gap.toLocaleString() + " 步") : "與前一名同分";
        }
      }

      var teamMap = {};
      memberLeaderboard.forEach(function(mItem) {
        var tName = mItem.teamName || "個人";
        if (!teamMap[tName]) {
          teamMap[tName] = {
            teamName: tName,
            memberCount: 0,
            totalSteps: 0,
            todaySteps: 0,
            achievedMembersToday: 0
          };
        }
        teamMap[tName].memberCount += 1;
        teamMap[tName].totalSteps += mItem.totalSteps;
        teamMap[tName].todaySteps += mItem.todaySteps;
        if (mItem.todayAchieved) teamMap[tName].achievedMembersToday += 1;
      });

      Object.keys(teamMap).forEach(function(tKey) {
        var tm = teamMap[tKey];
        tm.avgStepsPerMember = tm.memberCount > 0 ? Math.round(tm.totalSteps / tm.memberCount) : 0;
        teamLeaderboard.push(tm);
      });
      teamLeaderboard.sort(function(a, b) {
        return b.totalSteps - a.totalSteps;
      });
      for (var tr = 0; tr < teamLeaderboard.length; tr++) {
        teamLeaderboard[tr].rank = tr + 1;
      }

      Object.keys(dailyLogsByDate).sort(function(a, b) {
        return b.localeCompare(a);
      }).forEach(function(dKey) {
        var list = dailyLogsByDate[dKey];
        list.sort(function(a, b) { return b.steps - a.steps; });
        dailySnapshot.push({
          date: dKey,
          entries: list
        });
      });

      myEventLogs.sort(function(a, b) { return a.date.localeCompare(b.date); });

      var totalMembers = memberLeaderboard.length;
      eventSummary = {
        totalSteps: eventTotalSteps,
        totalMembers: totalMembers,
        totalCheckins: eventTotalCheckins,
        todayCheckedCount: todayCheckedCount,
        todayAchievedCount: todayAchievedCount,
        elapsedDays: elapsedDays,
        totalEventDays: totalEventDays,
        eventGoalCumulative: eventGoalCumulative,
        todayCompletionRate: totalMembers > 0 ? Math.round((todayAchievedCount / totalMembers) * 100) : 0
      };
    }

    var unreadReleaseNote = (currentUser.lastReadVersion !== CURRENT_APP_VERSION) ? RELEASE_NOTES : null;
    var isAnyCreator = visibleEvents.some(function(ev) { return ev.creatorId.toLowerCase() === lowerMe; });

    var responsePayload = {
      success: true,
      todayStr: todayStr,
      currentAppVersion: CURRENT_APP_VERSION,
      releaseNotes: RELEASE_NOTES,
      unreadReleaseNote: unreadReleaseNote,
      currentUser: {
        accountId: currentUser.accountId,
        userName: currentUser.userName,
        department: currentUser.department,
        dailyGoal: currentUser.dailyGoal,
        role: currentUser.role,
        lastReadVersion: currentUser.lastReadVersion
      },
      events: visibleEvents,
      pendingEvents: pendingEvents,
      adminAllEvents: isAdmin ? adminAllEvents : [],
      activeEvent: activeEvent,
      activeEventRoster: activeEventRoster,
      eventSummary: eventSummary,
      memberLeaderboard: memberLeaderboard,
      teamLeaderboard: teamLeaderboard,
      dailySnapshot: dailySnapshot,
      myEventLogs: myEventLogs,
      myAllStepLogs: myAllStepLogs,
      myTodayRecord: myTodayRecord,
      allUsers: (isAdmin || isAnyCreator)
        ? allUsersList.map(function(u) {
            return {
              accountId: u.accountId,
              userName: u.userName,
              department: u.department,
              dailyGoal: u.dailyGoal,
              role: u.role,
              status: u.status,
              createdAt: u.createdAt
            };
          })
        : []
    };

    return JSON.parse(JSON.stringify(responsePayload));
  } catch (err) {
    return { success: false, error: "載入看板資料失敗：" + err.message };
  }
}

function joinEvent(authPayload, eventId, teamName) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) {
      return { success: false, error: auth.error };
    }
    var user = auth.user;
    var ss = initSpreadsheetIfNeeded();
    var eventsData = ss.getSheetByName("Events").getDataRange().getValues();
    var targetEv = null;

    for (var e = 1; e < eventsData.length; e++) {
      if (String(eventsData[e][0] || "").trim() === String(eventId || "").trim()) {
        targetEv = {
          status: String(eventsData[e][7] || "").trim(),
          visibility: String(eventsData[e][9] || "PUBLIC").trim().toUpperCase(),
          creatorId: String(eventsData[e][10] || "").trim()
        };
        break;
      }
    }
    if (!targetEv) {
      return { success: false, error: "找不到指定的活動。" };
    }
    if (targetEv.status !== "Active") {
      return { success: false, error: "此活動目前非進行中狀態，無法自由加入。" };
    }
    if (targetEv.visibility === "PRIVATE" && user.role !== "ADMIN" && targetEv.creatorId.toLowerCase() !== user.accountId.toLowerCase()) {
      return { success: false, error: "此為私人活動，僅限建立者或管理員新增參與名單。" };
    }

    var membersSheet = ss.getSheetByName("Event_Members");
    var membersData = membersSheet.getDataRange().getValues();
    var lowerAcc = user.accountId.toLowerCase();
    var finalTeam = String(teamName || "個人").trim() || "個人";

    for (var m = 1; m < membersData.length; m++) {
      if (String(membersData[m][0] || "").trim() === eventId &&
          String(membersData[m][1] || "").trim().toLowerCase() === lowerAcc) {
        membersSheet.getRange(m + 1, 3).setValue(finalTeam);
        return { success: true, message: "已更新您的活動組別設定。" };
      }
    }

    var nextRow = getLastDataRowIndex(membersSheet) + 1;
    membersSheet.getRange(nextRow, 1, 1, 4).setValues([[
      eventId, user.accountId, finalTeam, new Date()
    ]]);

    return { success: true, message: "成功加入活動！" };
  } catch (err) {
    return { success: false, error: "加入活動失敗：" + err.message };
  }
}

function createUserEvent(authPayload, eventData) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) {
      return { success: false, error: auth.error };
    }
    var user = auth.user;
    var eventName = String(eventData.eventName || "").trim();
    if (!eventName) return { success: false, error: "請輸入活動名稱。" };

    var startDate = formatDateStr(eventData.startDate);
    var endDate = formatDateStr(eventData.endDate);
    if (!startDate || !endDate) return { success: false, error: "請選擇完整的起訖日期。" };
    if (endDate < startDate) return { success: false, error: "結束日期不可早於開始日期。" };

    var eventType = String(eventData.eventType || "PERSONAL").trim().toUpperCase();
    if (eventType !== "TEAM" && eventType !== "PERSONAL") eventType = "PERSONAL";

    var visibility = String(eventData.visibility || "PUBLIC").trim().toUpperCase();
    if (visibility !== "PRIVATE") visibility = "PUBLIC";

    var teamsList = String(eventData.teamsList || "").trim();
    var targetSteps = Number(eventData.targetSteps || 10000);
    if (isNaN(targetSteps) || targetSteps < 1000) targetSteps = 10000;
    var eventNote = String(eventData.eventNote || "").trim();

    var ss = initSpreadsheetIfNeeded();
    var eventsSheet = ss.getSheetByName("Events");
    var newEventId = "EV_" + Utilities.formatDate(new Date(), "GMT+8", "yyyyMMddHHmmss") + "_" + Math.floor(Math.random() * 900 + 100);
    var initialStatus = (user.role === "ADMIN") ? "Active" : "Pending";

    var nextRow = getLastDataRowIndex(eventsSheet) + 1;
    eventsSheet.getRange(nextRow, 1, 1, 12).setValues([[
      newEventId,
      eventName,
      eventType,
      teamsList,
      startDate,
      endDate,
      targetSteps,
      initialStatus,
      new Date(),
      visibility,
      user.accountId,
      eventNote
    ]]);

    var membersSheet = ss.getSheetByName("Event_Members");
    var mNextRow = getLastDataRowIndex(membersSheet) + 1;
    var defaultTeam = (eventType === "TEAM" && teamsList) ? teamsList.split(",")[0].trim() : "個人";
    membersSheet.getRange(mNextRow, 1, 1, 4).setValues([[
      newEventId, user.accountId, defaultTeam, new Date()
    ]]);

    return {
      success: true,
      eventId: newEventId,
      status: initialStatus,
      message: (initialStatus === "Active") ? "活動已建立並立即啟用！" : "活動已送出，等待管理員審批後即可開放。"
    };
  } catch (err) {
    return { success: false, error: "建立活動失敗：" + err.message };
  }
}

function updateEventDetails(authPayload, eventId, updates) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    var user = auth.user;

    var ss = initSpreadsheetIfNeeded();
    var eventsSheet = ss.getSheetByName("Events");
    var data = eventsSheet.getDataRange().getValues();
    var targetRowIdx = -1;
    var evCreator = "";

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === String(eventId || "").trim()) {
        targetRowIdx = i + 1;
        evCreator = String(data[i][10] || "").trim();
        break;
      }
    }
    if (targetRowIdx === -1) return { success: false, error: "找不到指定活動。" };

    var isAuthorized = (user.role === "ADMIN") || (evCreator.toLowerCase() === user.accountId.toLowerCase());
    if (!isAuthorized) {
      return { success: false, error: "僅活動建立者或管理員可修改活動設定。" };
    }

    var newName = String(updates.eventName || "").trim();
    if (!newName) return { success: false, error: "活動名稱不可為空。" };

    var newTarget = Number(updates.targetSteps);
    if (isNaN(newTarget) || newTarget < 1000 || newTarget > 100000) {
      return { success: false, error: "每日達標步數請設定於 1,000 ~ 100,000 之間。" };
    }

    var newNote = String(updates.eventNote || "").trim();

    eventsSheet.getRange(targetRowIdx, 2).setValue(newName);
    eventsSheet.getRange(targetRowIdx, 7).setValue(newTarget);
    eventsSheet.getRange(targetRowIdx, 12).setValue(newNote);

    return { success: true, message: "已更新活動名稱、目標與備註設定！" };
  } catch (err) {
    return { success: false, error: "更新活動設定失敗：" + err.message };
  }
}

function adminApproveEvent(authPayload, eventId, action) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    if (auth.user.role !== "ADMIN") return { success: false, error: "僅管理員可執行審批操作。" };

    var ss = initSpreadsheetIfNeeded();
    var eventsSheet = ss.getSheetByName("Events");
    var data = eventsSheet.getDataRange().getValues();
    var newStatus = (String(action).toUpperCase() === "APPROVE") ? "Active" : "Rejected";

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === String(eventId || "").trim()) {
        eventsSheet.getRange(i + 1, 8).setValue(newStatus);
        return {
          success: true,
          message: newStatus === "Active" ? "已核准活動並啟用。" : "已退回此活動申請。"
        };
      }
    }
    return { success: false, error: "找不到該活動。" };
  } catch (err) {
    return { success: false, error: "審批失敗：" + err.message };
  }
}

function manageEventMembers(authPayload, eventId, action, targetAccountId, teamName) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    var user = auth.user;

    var ss = initSpreadsheetIfNeeded();
    var eventsData = ss.getSheetByName("Events").getDataRange().getValues();
    var evCreator = "";
    var evFound = false;

    for (var e = 1; e < eventsData.length; e++) {
      if (String(eventsData[e][0] || "").trim() === String(eventId || "").trim()) {
        evCreator = String(eventsData[e][10] || "").trim();
        evFound = true;
        break;
      }
    }
    if (!evFound) return { success: false, error: "找不到指定活動。" };

    var isAuthorized = (user.role === "ADMIN") || (evCreator.toLowerCase() === user.accountId.toLowerCase());
    if (!isAuthorized) {
      return { success: false, error: "僅活動建立者或管理員可調整參與名單。" };
    }

    var targetFound = findUserRow(targetAccountId);
    if (!targetFound && String(action).toUpperCase() === "ADD") {
      return { success: false, error: "找不到目標使用者帳號：" + targetAccountId };
    }
    var canonicalTargetId = targetFound ? targetFound.user.accountId : String(targetAccountId || "").trim();
    var lowerTarget = canonicalTargetId.toLowerCase();

    var membersSheet = ss.getSheetByName("Event_Members");
    var mData = membersSheet.getDataRange().getValues();
    var act = String(action || "").toUpperCase();

    if (act === "REMOVE") {
      var removed = false;
      for (var i = mData.length - 1; i >= 1; i--) {
        if (String(mData[i][0] || "").trim() === eventId &&
            String(mData[i][1] || "").trim().toLowerCase() === lowerTarget) {
          membersSheet.deleteRow(i + 1);
          removed = true;
        }
      }
      return removed
        ? { success: true, message: "已將 " + canonicalTargetId + " 移出活動名單。" }
        : { success: false, error: "該使用者不在此活動名單中。" };
    }

    if (act === "ADD" || act === "SET_TEAM") {
      var finalTeam = String(teamName || "個人").trim() || "個人";
      for (var j = 1; j < mData.length; j++) {
        if (String(mData[j][0] || "").trim() === eventId &&
            String(mData[j][1] || "").trim().toLowerCase() === lowerTarget) {
          membersSheet.getRange(j + 1, 3).setValue(finalTeam);
          return { success: true, message: "已更新 " + canonicalTargetId + " 的組別為「" + finalTeam + "」。" };
        }
      }
      var nextRow = getLastDataRowIndex(membersSheet) + 1;
      membersSheet.getRange(nextRow, 1, 1, 4).setValues([[
        eventId, canonicalTargetId, finalTeam, new Date()
      ]]);
      return { success: true, message: "已將 " + canonicalTargetId + " 加入活動名單。" };
    }

    return { success: false, error: "未知的名單操作類型。" };
  } catch (err) {
    return { success: false, error: "調整名單失敗：" + err.message };
  }
}

function submitStepRecord(authPayload, recordData) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    var user = auth.user;

    var recordDate = formatDateStr(recordData.recordDate);
    if (!recordDate) return { success: false, error: "請選擇有效的打卡日期。" };

    var steps = Number(recordData.steps);
    if (isNaN(steps) || steps < 0 || steps > 200000) {
      return { success: false, error: "請輸入有效的步數（0 ~ 200,000）。" };
    }
    var note = String(recordData.note || "").trim();

    var imageUrl = "";
    if (recordData.imageBase64 && recordData.imageMimeType) {
      var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      var bytes = Utilities.base64Decode(recordData.imageBase64);
      var fileName = user.accountId + "_" + recordDate + "_" + Date.now() + ".jpg";
      var blob = Utilities.newBlob(bytes, recordData.imageMimeType, fileName);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      imageUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
    }

    var ss = initSpreadsheetIfNeeded();
    var logSheet = ss.getSheetByName("Step_Logs");
    var data = logSheet.getDataRange().getValues();
    var lowerAcc = user.accountId.toLowerCase();

    var existingRowIndex = -1;
    var existingImageUrl = "";
    for (var i = data.length - 1; i >= 1; i--) {
      var rAcc = String(data[i][3] || "").trim().toLowerCase();
      var rDate = formatDateStr(data[i][5]);
      if (rAcc === lowerAcc && rDate === recordDate) {
        existingRowIndex = i + 1;
        existingImageUrl = String(data[i][7] || "").trim();
        break;
      }
    }

    var now = new Date();
    if (existingRowIndex !== -1) {
      var finalImg = imageUrl || existingImageUrl;
      logSheet.getRange(existingRowIndex, 2).setValue("GLOBAL");
      logSheet.getRange(existingRowIndex, 3).setValue(now);
      logSheet.getRange(existingRowIndex, 5).setValue(user.userName);
      logSheet.getRange(existingRowIndex, 7).setValue(steps);
      logSheet.getRange(existingRowIndex, 8).setValue(finalImg);
      logSheet.getRange(existingRowIndex, 9).setValue(note);

      return JSON.parse(JSON.stringify({
        success: true,
        updated: true,
        message: "已更新 " + recordDate + " 的每日共享步數（" + steps.toLocaleString() + " 步），並同步套用至所有已參加活動！"
      }));
    } else {
      var logId = "LOG_" + Utilities.formatDate(now, "GMT+8", "yyyyMMddHHmmss") + "_" + Math.floor(Math.random() * 900 + 100);
      var nextRow = getLastDataRowIndex(logSheet) + 1;
      logSheet.getRange(nextRow, 1, 1, 9).setValues([[
        logId,
        "GLOBAL",
        now,
        user.accountId,
        user.userName,
        recordDate,
        steps,
        imageUrl,
        note
      ]]);

      return JSON.parse(JSON.stringify({
        success: true,
        updated: false,
        message: "已完成 " + recordDate + " 步數打卡（" + steps.toLocaleString() + " 步），並同步套用至所有已參加活動！"
      }));
    }
  } catch (err) {
    return { success: false, error: "步數上傳失敗：" + err.message };
  }
}

function manageMyStepLog(authPayload, action, logId) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    var user = auth.user;
    var lowerMe = user.accountId.toLowerCase();

    var act = String(action || "").toUpperCase();
    if (act !== "DELETE") {
      return { success: false, error: "已關閉自行修改步數功能，若需修正請先刪除該筆紀錄再重新打卡。" };
    }

    var ss = initSpreadsheetIfNeeded();
    var logSheet = ss.getSheetByName("Step_Logs");
    var data = logSheet.getDataRange().getValues();

    var targetDate = "";
    var found = false;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === String(logId || "").trim()) {
        var rowOwner = String(data[i][3] || "").trim().toLowerCase();
        if (rowOwner !== lowerMe) {
          return { success: false, error: "權限不足：您只能刪除自己的步數紀錄。" };
        }
        targetDate = formatDateStr(data[i][5]);
        found = true;
        break;
      }
    }

    if (!found) {
      return { success: false, error: "找不到該筆打卡紀錄，可能已被刪除。" };
    }

    for (var d = data.length - 1; d >= 1; d--) {
      var rAcc = String(data[d][3] || "").trim().toLowerCase();
      var rDate = formatDateStr(data[d][5]);
      if (rAcc === lowerMe && rDate === targetDate) {
        logSheet.deleteRow(d + 1);
      }
    }

    return {
      success: true,
      message: "已刪除 " + targetDate + " 的步數打卡紀錄。"
    };
  } catch (err) {
    return { success: false, error: "刪除打卡紀錄失敗：" + err.message };
  }
}

function adminUpdateEventStatus(authPayload, eventId, newStatus) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    if (auth.user.role !== "ADMIN") return { success: false, error: "僅管理員可變更活動狀態。" };

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Events");
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === String(eventId || "").trim()) {
        sheet.getRange(i + 1, 8).setValue(newStatus);
        return { success: true, message: "活動狀態已更新為：" + newStatus };
      }
    }
    return { success: false, error: "找不到指定活動。" };
  } catch (err) {
    return { success: false, error: "更新活動狀態失敗：" + err.message };
  }
}

function adminUpdateUser(authPayload, targetAccountId, updates) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    if (auth.user.role !== "ADMIN") return { success: false, error: "僅管理員可變更帳號設定。" };

    var target = findUserRow(targetAccountId);
    if (!target) return { success: false, error: "找不到目標使用者。" };

    if (target.user.accountId.toLowerCase() === auth.user.accountId.toLowerCase() &&
        updates.status && String(updates.status).toUpperCase() !== "ACTIVE") {
      return { success: false, error: "無法停用目前正在登入的管理員帳號。" };
    }

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    if (updates.role) {
      sheet.getRange(target.rowIndex, 6).setValue(String(updates.role).toUpperCase());
    }
    if (updates.status) {
      sheet.getRange(target.rowIndex, 7).setValue(String(updates.status).toUpperCase());
    }
    return { success: true, message: "已更新使用者「" + target.user.userName + " (" + target.user.accountId + ")」設定。" };
  } catch (err) {
    return { success: false, error: "更新使用者失敗：" + err.message };
  }
}

function adminResetPassword(authPayload, targetAccountId, newPassword) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };
    if (auth.user.role !== "ADMIN") return { success: false, error: "僅管理員可執行重置密碼。" };

    var pwd = String(newPassword || "");
    if (pwd.length < 4) {
      return { success: false, error: "新密碼長度至少需 4 個字元。" };
    }

    var target = findUserRow(targetAccountId);
    if (!target) return { success: false, error: "找不到目標使用者。" };

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    sheet.getRange(target.rowIndex, 2).setValue(hashPassword(pwd));

    return {
      success: true,
      message: "已將「" + target.user.userName + " (" + target.user.accountId + ")」的密碼重置成功，請通知對方登入後儘速修改密碼。"
    };
  } catch (err) {
    return { success: false, error: "重置密碼失敗：" + err.message };
  }
}

function changeMyPassword(authPayload, oldPassword, newPassword) {
  try {
    var auth = authenticateUser(authPayload.accountId, oldPassword);
    if (!auth.valid) {
      return { success: false, error: "舊密碼驗證失敗：" + auth.error };
    }
    var pwd = String(newPassword || "");
    if (pwd.length < 4) {
      return { success: false, error: "新密碼長度至少需 4 個字元。" };
    }

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    sheet.getRange(auth.rowIndex, 2).setValue(hashPassword(pwd));

    return { success: true, message: "登入密碼已更新！" };
  } catch (err) {
    return { success: false, error: "修改密碼失敗：" + err.message };
  }
}

function updateMyProfile(authPayload, newGoal, newName, newDept) {
  try {
    var auth = authenticateUser(authPayload.accountId, authPayload.password);
    if (!auth.valid) return { success: false, error: auth.error };

    var cleanName = String(newName || "").trim();
    if (!cleanName) return { success: false, error: "姓名 / 暱稱不可為空白。" };

    var cleanDept = String(newDept || "").trim() || "未分類";
    var goal = Number(newGoal);
    if (isNaN(goal) || goal < 1000 || goal > 100000) {
      return { success: false, error: "預設每日目標請設定於 1,000 ~ 100,000 之間。" };
    }

    var ss = initSpreadsheetIfNeeded();
    var sheet = ss.getSheetByName("Users");
    sheet.getRange(auth.rowIndex, 3).setValue(cleanName);
    sheet.getRange(auth.rowIndex, 4).setValue(cleanDept);
    sheet.getRange(auth.rowIndex, 5).setValue(goal);

    return {
      success: true,
      message: "個人資料已更新！",
      user: {
        accountId: auth.user.accountId,
        userName: cleanName,
        department: cleanDept,
        dailyGoal: goal,
        role: auth.user.role
      }
    };
  } catch (err) {
    return { success: false, error: "更新失敗：" + err.message };
  }
}
