/**
 * 連線吹牛骰子 — Apps Script 後端（綁定「吹牛骰子資料庫」試算表）
 *
 * 分頁：
 *   房間：房號｜狀態｜更新時間｜房間資料JSON（每房一列，整份房間狀態 JSON 存 D 欄）
 *   成績：姓名｜場次｜勝場｜敗場｜積分｜抓到吹牛｜最後遊玩
 *   對局紀錄：時間｜房號｜局數｜喊價者｜喊價｜實際數量｜結果｜勝者/敗者
 *
 * 前端用 text/plain POST JSON（避免 CORS preflight）。
 * 骰子由後端擲、只存在房間 JSON；getState 只回傳請求者自己的骰子，
 * 開牌（revealed）後才全部公開。每位玩家的 token 只存 SHA-256 hash。
 */

var SHEET_ROOMS = '房間';
var SHEET_SCORES = '成績';
var SHEET_RECORDS = '對局紀錄';

var HEADERS = {
  '房間': ['房號', '狀態', '更新時間', '房間資料JSON'],
  '成績': ['姓名', '場次', '勝場', '敗場', '積分', '抓到吹牛', '最後遊玩'],
  '對局紀錄': ['時間', '房號', '局數', '喊價者', '喊價', '實際數量', '結果', '勝者/敗者']
};

var MAX_PLAYERS = 8;
var MIN_PLAYERS = 2;
var MAX_HISTORY = 30; // 喊價／事件紀錄只留最近 30 筆，控制房間 JSON 大小
var ROOM_CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // 去掉易混淆的 I、O、0、1

// ---------------------------------------------------------------- 入口

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'ping';
    if (action === 'ping') {
      return jsonOut_({ ok: true, service: 'liars-dice', message: '吹牛骰子後端正常運作' });
    }
    if (action === 'leaderboard') {
      return withLock_(function () {
        return jsonOut_({ ok: true, leaderboard: readLeaderboard_(ensureSheets_().scores) });
      });
    }
    return jsonOut_({ ok: false, error: '不支援的動作：' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: errorMessage_(err) });
  }
}

function doPost(e) {
  var data;
  try {
    data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return jsonOut_({ ok: false, error: '請求格式錯誤，請重新整理再試' });
  }
  try {
    return withLock_(function () {
      var sheets = ensureSheets_();
      var action = data.action;
      var result;
      switch (action) {
        case 'ping': result = { ok: true, service: 'liars-dice', message: '吹牛骰子後端正常運作' }; break;
        case 'createRoom': result = createRoom_(data, sheets); break;
        case 'joinRoom': result = joinRoom_(data, sheets); break;
        case 'getState': result = getState_(data, sheets); break;
        case 'startRound': result = startRoundAction_(data, sheets, false); break;
        case 'nextRound': result = startRoundAction_(data, sheets, true); break;
        case 'bid': result = bid_(data, sheets); break;
        case 'challenge': result = challenge_(data, sheets); break;
        case 'leaveRoom': result = leaveRoom_(data, sheets); break;
        case 'kickPlayer': result = kickPlayer_(data, sheets); break;
        case 'closeRoom': result = closeRoom_(data, sheets); break;
        case 'leaderboard': result = { ok: true, leaderboard: readLeaderboard_(sheets.scores) }; break;
        default: throw new Error('不支援的動作：' + action);
      }
      return jsonOut_(result);
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: errorMessage_(err) });
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    throw new Error('現在同時操作的人很多，請稍後再試');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function errorMessage_(err) {
  return (err && err.message) ? String(err.message) : '發生未知錯誤，請稍後再試';
}

// ---------------------------------------------------------------- 試算表

function ensureSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    rooms: ensureSheet_(ss, SHEET_ROOMS),
    scores: ensureSheet_(ss, SHEET_SCORES),
    records: ensureSheet_(ss, SHEET_RECORDS)
  };
}

function ensureSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(HEADERS[name]);
  }
  return sheet;
}

function sheetValues_(sheet) {
  var values = sheet.getDataRange().getValues();
  return values || [];
}

/** 找房間列，回傳 { room, row }（row 為 1-based 列號）；找不到丟錯。 */
function loadRoom_(sheets, roomId) {
  var id = normalizeRoomId_(roomId);
  if (!id) throw new Error('請輸入房號');
  var values = sheetValues_(sheets.rooms);
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim().toUpperCase() === id) {
      var room;
      try {
        room = JSON.parse(values[i][3]);
      } catch (err) {
        throw new Error('房間資料損壞，請重新開房');
      }
      return { room: room, row: i + 1 };
    }
  }
  throw new Error('找不到這個房間，請確認房號是否正確');
}

function roomExists_(sheets, roomId) {
  var values = sheetValues_(sheets.rooms);
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim().toUpperCase() === roomId) return true;
  }
  return false;
}

function saveRoom_(sheets, loaded) {
  var room = loaded.room;
  room.updatedAt = new Date().toISOString();
  room.version = (room.version || 0) + 1;
  // 控制 JSON 大小：歷史紀錄只留最近 MAX_HISTORY 筆
  room.bids = (room.bids || []).slice(-MAX_HISTORY);
  room.events = (room.events || []).slice(-MAX_HISTORY);
  sheets.rooms.getRange(loaded.row, 2, 1, 3)
    .setValues([[room.status, new Date(), JSON.stringify(room)]]);
}

function appendRoom_(sheets, room) {
  room.updatedAt = new Date().toISOString();
  room.version = 1;
  sheets.rooms.appendRow([room.roomId, room.status, new Date(), JSON.stringify(room)]);
  return { room: room, row: sheets.rooms.getLastRow() };
}

// ---------------------------------------------------------------- 工具

function normalizeRoomId_(roomId) {
  return String(roomId || '').trim().toUpperCase();
}

function validateName_(name) {
  var n = String(name || '').trim().replace(/\s+/g, ' ');
  if (!n) throw new Error('請輸入暱稱');
  if (n.length > 12) throw new Error('暱稱最多 12 個字');
  return n;
}

function newToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

function hashToken_(token) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(token), Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = (bytes[i] + 256) % 256;
    hex += (b < 16 ? '0' : '') + b.toString(16);
  }
  return hex;
}

function newPlayer_(name) {
  var token = newToken_();
  return {
    player: {
      id: Utilities.getUuid(),
      name: name,
      tokenHash: hashToken_(token),
      score: 0,
      wins: 0,
      losses: 0,
      caught: 0,
      joinedAt: new Date().toISOString()
    },
    token: token
  };
}

function findPlayer_(room, playerId) {
  for (var i = 0; i < room.players.length; i++) {
    if (room.players[i].id === playerId) return room.players[i];
  }
  return null;
}

/** 驗證 playerId + token，回傳玩家物件；失敗丟中文錯誤。 */
function auth_(room, data) {
  var player = findPlayer_(room, data.playerId);
  if (!player) throw new Error('你不在這個房間裡（可能已被請出或房間已重開）');
  if (!data.token || hashToken_(data.token) !== player.tokenHash) {
    throw new Error('身分驗證失敗，請重新加入房間');
  }
  return player;
}

function requireHost_(room, player) {
  if (room.hostId !== player.id) throw new Error('只有房主可以做這個操作');
}

function addEvent_(room, text) {
  room.events = room.events || [];
  room.events.push({ text: text, at: new Date().toISOString() });
  room.events = room.events.slice(-MAX_HISTORY);
  room.message = text;
}

function rollDice_(count) {
  var dice = [];
  for (var i = 0; i < count; i++) dice.push(Math.floor(Math.random() * 6) + 1);
  return dice;
}

function nextPlayerId_(room, fromPlayerId) {
  var idx = -1;
  for (var i = 0; i < room.players.length; i++) {
    if (room.players[i].id === fromPlayerId) idx = i;
  }
  if (idx < 0) return room.players.length ? room.players[0].id : null;
  return room.players[(idx + 1) % room.players.length].id;
}

// ---------------------------------------------------------------- 對外狀態（去敏）

/**
 * 組裝回傳給前端的狀態：
 * - 不含任何 token / tokenHash
 * - 其他玩家的骰子不回傳（只給顆數），開牌後（revealed）才公開全部
 * - 請求者自己的骰子放在 myDice
 */
function publicState_(room, playerId) {
  var revealed = room.status === 'revealed' && !!room.lastResult;
  var players = room.players.map(function (p) {
    var out = {
      id: p.id,
      name: p.name,
      score: p.score,
      wins: p.wins,
      losses: p.losses,
      caught: p.caught,
      isHost: p.id === room.hostId,
      diceCount: (room.dice && room.dice[p.id]) ? room.dice[p.id].length : 0
    };
    if (revealed && room.dice && room.dice[p.id]) out.dice = room.dice[p.id].slice();
    return out;
  });

  var me = findPlayer_(room, playerId);
  var turnPlayer = room.turnPlayerId ? findPlayer_(room, room.turnPlayerId) : null;

  return {
    roomId: room.roomId,
    status: room.status,
    hostId: room.hostId,
    settings: {
      dicePerPlayer: room.settings.dicePerPlayer,
      wildOnes: room.settings.wildOnes
    },
    players: players,
    me: me ? { id: me.id, name: me.name, isHost: me.id === room.hostId } : null,
    myDice: (me && room.dice && room.dice[me.id] &&
      (room.status === 'playing' || room.status === 'revealed'))
      ? room.dice[me.id].slice() : [],
    round: room.round || 0,
    turnPlayerId: room.turnPlayerId || null,
    turnPlayerName: turnPlayer ? turnPlayer.name : null,
    currentBid: room.currentBid || null,
    bids: (room.bids || []).slice(-MAX_HISTORY),
    events: (room.events || []).slice(-MAX_HISTORY),
    zhai: !!room.zhai,
    wildEffective: !!room.settings.wildOnes && !room.zhai,
    totalDice: room.players.length * room.settings.dicePerPlayer,
    message: room.message || '',
    lastResult: revealed ? room.lastResult : null,
    version: room.version || 0,
    updatedAt: room.updatedAt || null
  };
}

// ---------------------------------------------------------------- 動作：開房 / 加入 / 查詢

function createRoom_(data, sheets) {
  var name = validateName_(data.name);
  var dicePerPlayer = (data.dicePerPlayer === undefined || data.dicePerPlayer === null)
    ? 5 : Number(data.dicePerPlayer);
  if (dicePerPlayer !== 3 && dicePerPlayer !== 5) {
    throw new Error('每人骰子只能選 3 顆或 5 顆');
  }
  var wildOnes = data.wildOnes === undefined ? true : !!data.wildOnes;

  var roomId = null;
  for (var attempt = 0; attempt < 30 && !roomId; attempt++) {
    var code = '';
    for (var i = 0; i < 6; i++) {
      code += ROOM_CODE_CHARS.charAt(Math.floor(Math.random() * ROOM_CODE_CHARS.length));
    }
    if (!roomExists_(sheets, code)) roomId = code;
  }
  if (!roomId) throw new Error('房號產生失敗，請再試一次');

  var created = newPlayer_(name);
  var room = {
    roomId: roomId,
    status: 'lobby',
    hostId: created.player.id,
    settings: { dicePerPlayer: dicePerPlayer, wildOnes: wildOnes },
    players: [created.player],
    round: 0,
    turnPlayerId: null,
    currentBid: null,
    bids: [],
    events: [],
    zhai: false,
    dice: {},
    lastResult: null,
    lastLoserId: null,
    message: '',
    createdAt: new Date().toISOString(),
    updatedAt: null,
    version: 0
  };
  addEvent_(room, name + ' 開了房間，把房號 ' + roomId + ' 分享給朋友加入吧');
  appendRoom_(sheets, room);

  return {
    ok: true,
    roomId: roomId,
    playerId: created.player.id,
    token: created.token,
    state: publicState_(room, created.player.id)
  };
}

function joinRoom_(data, sheets) {
  var name = validateName_(data.name);
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;

  if (room.status === 'closed') throw new Error('這個房間已經關閉了');
  if (room.status === 'playing') throw new Error('這一局正在進行中，等開牌後再加入');
  if (room.players.length >= MAX_PLAYERS) throw new Error('房間已滿（最多 ' + MAX_PLAYERS + ' 人）');
  for (var i = 0; i < room.players.length; i++) {
    if (room.players[i].name.toLowerCase() === name.toLowerCase()) {
      throw new Error('房間裡已經有人叫「' + name + '」，換個暱稱吧');
    }
  }

  var created = newPlayer_(name);
  room.players.push(created.player);
  addEvent_(room, name + ' 加入了房間');
  saveRoom_(sheets, loaded);

  return {
    ok: true,
    roomId: room.roomId,
    playerId: created.player.id,
    token: created.token,
    state: publicState_(room, created.player.id)
  };
}

function getState_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var player = auth_(loaded.room, data);
  return { ok: true, state: publicState_(loaded.room, player.id) };
}

// ---------------------------------------------------------------- 動作：開局 / 下一局

function startRoundAction_(data, sheets, isNext) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);
  requireHost_(room, player);

  if (room.status === 'closed') throw new Error('這個房間已經關閉了');
  if (isNext) {
    if (room.status !== 'revealed') throw new Error('要等這一局開牌後才能開始下一局');
  } else {
    if (room.status === 'playing') throw new Error('這一局正在進行中');
    if (room.status === 'revealed') throw new Error('請按「下一局」開始新的一局');
  }
  if (room.players.length < MIN_PLAYERS) {
    throw new Error('至少要 ' + MIN_PLAYERS + ' 人才能開局，先邀朋友加入');
  }

  var firstId;
  if (isNext && room.lastLoserId && findPlayer_(room, room.lastLoserId)) {
    firstId = room.lastLoserId; // 上一局敗者先喊
  } else if (isNext) {
    firstId = room.hostId;
  } else {
    firstId = room.hostId;
  }

  room.round = (room.round || 0) + 1;
  room.status = 'playing';
  room.zhai = false;
  room.currentBid = null;
  room.bids = [];
  room.lastResult = null;
  room.dice = {};
  room.players.forEach(function (p) {
    room.dice[p.id] = rollDice_(room.settings.dicePerPlayer);
  });
  room.turnPlayerId = firstId;
  var first = findPlayer_(room, firstId);
  addEvent_(room, '第 ' + room.round + ' 局開始！由 ' + (first ? first.name : '') + ' 先喊');
  saveRoom_(sheets, loaded);

  return { ok: true, state: publicState_(room, player.id) };
}

// ---------------------------------------------------------------- 動作：喊價

function bid_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);

  if (room.status !== 'playing') throw new Error('現在不是喊價的時候');
  if (room.turnPlayerId !== player.id) throw new Error('還沒輪到你喊價');

  var qty = Number(data.qty);
  var face = Number(data.face);
  if (!isFinite(qty) || Math.floor(qty) !== qty) throw new Error('數量要是整數');
  if (!isFinite(face) || Math.floor(face) !== face || face < 1 || face > 6) {
    throw new Error('點數要是 1 到 6');
  }

  var totalDice = room.players.length * room.settings.dicePerPlayer;
  var prev = room.currentBid;
  if (!prev) {
    if (qty < 2) throw new Error('第一喊數量至少要 2 個');
  } else {
    var legal = (qty > prev.qty) || (qty === prev.qty && face > prev.face);
    if (!legal) {
      throw new Error('喊價要比上一手大：數量增加，或數量相同點數加大（上一手 ' +
        prev.qty + ' 個 ' + prev.face + '）');
    }
  }
  if (qty > totalDice) throw new Error('數量不能超過全場骰子總數 ' + totalDice + ' 個');

  var bid = {
    playerId: player.id,
    name: player.name,
    qty: qty,
    face: face,
    at: new Date().toISOString()
  };
  room.currentBid = bid;
  room.bids = (room.bids || []).concat([bid]).slice(-MAX_HISTORY);

  // 有人喊 1 點 → 本局改為「齋」，1 點不再萬用
  var becameZhai = false;
  if (face === 1 && room.settings.wildOnes && !room.zhai) {
    room.zhai = true;
    becameZhai = true;
  }

  room.turnPlayerId = nextPlayerId_(room, player.id);
  var next = findPlayer_(room, room.turnPlayerId);
  addEvent_(room, player.name + ' 喊 ' + qty + ' 個 ' + face +
    (becameZhai ? '（齋！1 點不再萬用）' : '') +
    '，輪到 ' + (next ? next.name : ''));
  saveRoom_(sheets, loaded);

  return { ok: true, state: publicState_(room, player.id) };
}

// ---------------------------------------------------------------- 動作：開（抓吹牛）

function countActual_(room, face) {
  var wild = !!room.settings.wildOnes && !room.zhai && face !== 1;
  var count = 0;
  room.players.forEach(function (p) {
    var dice = (room.dice && room.dice[p.id]) || [];
    dice.forEach(function (d) {
      if (d === face || (wild && d === 1)) count++;
    });
  });
  return count;
}

function challenge_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);

  if (room.status !== 'playing') throw new Error('現在不能開牌');
  if (!room.currentBid) throw new Error('還沒有人喊價，不能開');
  if (room.turnPlayerId !== player.id) throw new Error('還沒輪到你，不能開上一手');

  var bid = room.currentBid;
  var bidder = findPlayer_(room, bid.playerId);
  if (!bidder) throw new Error('喊價的人已經不在房間了，本局作廢');
  if (bidder.id === player.id) throw new Error('不能開自己喊的價');

  var actual = countActual_(room, bid.face);
  var bidderWins = actual >= bid.qty;
  var winner = bidderWins ? bidder : player;
  var loser = bidderWins ? player : bidder;
  var caught = !bidderWins; // 開的人抓到吹牛

  winner.score += 2;
  winner.wins += 1;
  loser.score -= 1;
  loser.losses += 1;
  if (caught) player.caught += 1;

  var diceByPlayer = room.players.map(function (p) {
    return {
      id: p.id,
      name: p.name,
      dice: ((room.dice && room.dice[p.id]) || []).slice()
    };
  });

  var message = caught
    ? player.name + ' 開！實際只有 ' + actual + ' 個 ' + bid.face +
      '，抓到 ' + bidder.name + ' 吹牛！' + winner.name + ' +2 分，' + loser.name + ' -1 分'
    : player.name + ' 開！實際有 ' + actual + ' 個 ' + bid.face +
      '，' + bidder.name + ' 沒吹牛！' + winner.name + ' +2 分，' + loser.name + ' -1 分';

  room.status = 'revealed';
  room.turnPlayerId = null;
  room.lastLoserId = loser.id;
  room.lastResult = {
    round: room.round,
    bid: { playerId: bid.playerId, name: bid.name, qty: bid.qty, face: bid.face },
    actual: actual,
    zhai: !!room.zhai,
    wildEffective: !!room.settings.wildOnes && !room.zhai,
    bidderId: bidder.id,
    bidderName: bidder.name,
    challengerId: player.id,
    challengerName: player.name,
    winnerId: winner.id,
    winnerName: winner.name,
    loserId: loser.id,
    loserName: loser.name,
    caught: caught,
    diceByPlayer: diceByPlayer,
    message: message,
    at: new Date().toISOString()
  };
  addEvent_(room, message);
  saveRoom_(sheets, loaded);

  // 全域累積成績（依姓名跨房累積）＋對局紀錄
  updateScore_(sheets.scores, winner.name, true, 2, caught ? 1 : 0);
  updateScore_(sheets.scores, loser.name, false, -1, 0);
  sheets.records.appendRow([
    new Date(),
    room.roomId,
    room.round,
    bidder.name,
    bid.qty + '個' + bid.face,
    actual,
    caught ? '抓到吹牛' : '喊價成立',
    '勝：' + winner.name + '／敗：' + loser.name
  ]);

  return { ok: true, state: publicState_(room, player.id) };
}

function updateScore_(sheet, name, won, pointsDelta, caughtDelta) {
  var values = sheetValues_(sheet);
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === name) {
      var row = i + 1;
      sheet.getRange(row, 2, 1, 6).setValues([[
        (Number(values[i][1]) || 0) + 1,          // 場次
        (Number(values[i][2]) || 0) + (won ? 1 : 0), // 勝場
        (Number(values[i][3]) || 0) + (won ? 0 : 1), // 敗場
        (Number(values[i][4]) || 0) + pointsDelta,   // 積分
        (Number(values[i][5]) || 0) + caughtDelta,   // 抓到吹牛
        new Date()                                    // 最後遊玩
      ]]);
      return;
    }
  }
  sheet.appendRow([name, 1, won ? 1 : 0, won ? 0 : 1, pointsDelta, caughtDelta, new Date()]);
}

function readLeaderboard_(sheet) {
  var values = sheetValues_(sheet);
  var list = [];
  for (var i = 1; i < values.length; i++) {
    var name = String(values[i][0] || '').trim();
    if (!name) continue;
    list.push({
      name: name,
      games: Number(values[i][1]) || 0,
      wins: Number(values[i][2]) || 0,
      losses: Number(values[i][3]) || 0,
      score: Number(values[i][4]) || 0,
      caught: Number(values[i][5]) || 0,
      lastPlayed: values[i][6] instanceof Date
        ? values[i][6].toISOString() : String(values[i][6] || '')
    });
  }
  list.sort(function (a, b) {
    if (b.score !== a.score) return b.score - a.score;
    if (b.wins !== a.wins) return b.wins - a.wins;
    return b.caught - a.caught;
  });
  return list.slice(0, 50);
}

// ---------------------------------------------------------------- 動作：離開 / 踢人 / 關房

/** 遊戲中有人離開 → 該局作廢回大廳，避免卡死。 */
function voidRound_(room, reason) {
  room.status = 'lobby';
  room.turnPlayerId = null;
  room.currentBid = null;
  room.bids = [];
  room.zhai = false;
  room.dice = {};
  room.lastResult = null;
  addEvent_(room, reason + '，本局作廢，回到大廳');
}

/**
 * 從房間移除一位玩家，處理房主轉移與作廢邏輯。
 * 回傳 true 表示房間已空（呼叫端要刪列）。
 */
function removePlayer_(room, targetId, reasonText) {
  var wasPlaying = room.status === 'playing';
  var wasHost = room.hostId === targetId;
  room.players = room.players.filter(function (p) { return p.id !== targetId; });
  if (room.dice) delete room.dice[targetId];

  if (room.players.length === 0) return true;

  if (wasHost) {
    room.hostId = room.players[0].id;
    addEvent_(room, '房主換成 ' + room.players[0].name);
  }
  if (wasPlaying) {
    voidRound_(room, reasonText);
  } else if (room.status === 'revealed' && room.players.length < MIN_PLAYERS) {
    room.status = 'lobby';
    room.turnPlayerId = null;
    room.currentBid = null;
    room.dice = {};
    room.lastResult = null;
    addEvent_(room, reasonText + '，人數不足，回到大廳');
  } else {
    addEvent_(room, reasonText);
  }
  return false;
}

function leaveRoom_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);

  var empty = removePlayer_(room, player.id, player.name + ' 離開了房間');
  if (empty) {
    sheets.rooms.deleteRow(loaded.row);
    return { ok: true, left: true, roomClosed: true, message: '你已離開，房間已關閉' };
  }
  saveRoom_(sheets, loaded);
  return { ok: true, left: true, message: '你已離開房間' };
}

function kickPlayer_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);
  requireHost_(room, player);

  var target = findPlayer_(room, data.targetId);
  if (!target) throw new Error('找不到這位玩家');
  if (target.id === player.id) throw new Error('不能把自己請出房間，請用「離開房間」');

  removePlayer_(room, target.id, target.name + ' 被房主請出房間');
  saveRoom_(sheets, loaded);
  return { ok: true, state: publicState_(room, player.id) };
}

function closeRoom_(data, sheets) {
  var loaded = loadRoom_(sheets, data.roomId);
  var room = loaded.room;
  var player = auth_(room, data);
  requireHost_(room, player);

  room.status = 'closed';
  room.turnPlayerId = null;
  addEvent_(room, '房主已關閉房間，謝謝大家來玩！');
  saveRoom_(sheets, loaded);
  return { ok: true, state: publicState_(room, player.id) };
}
