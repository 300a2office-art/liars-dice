// 連線吹牛骰子 — 後端完整流程測試
// 用 vm 載入 apps-script/Code.gs，mock SpreadsheetApp / LockService /
// ContentService / Utilities，模擬開房、加入、喊價、開牌、計分、
// 齋、萬用 1、離開作廢、踢人、關房、成績累積等完整流程。
// 執行：node tests/full-test.mjs

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import vm from 'node:vm';
import crypto from 'node:crypto';

const here = dirname(fileURLToPath(import.meta.url));
const code = readFileSync(join(here, '..', 'apps-script', 'Code.gs'), 'utf8');

// ------------------------------------------------------------ mock 試算表

class MockSheet {
  constructor(name, headers) {
    this.name = name;
    this.rows = headers ? [headers.slice()] : [];
  }
  getDataRange() {
    const rows = this.rows;
    return { getValues: () => rows.map(r => r.slice()) };
  }
  appendRow(row) { this.rows.push(row.slice()); }
  getLastRow() { return this.rows.length; }
  deleteRow(row) { this.rows.splice(row - 1, 1); }
  getRange(row, col, numRows = 1, numCols = 1) {
    const sheet = this;
    return {
      setValues(values) {
        for (let r = 0; r < numRows; r++) {
          while (sheet.rows.length < row + r) sheet.rows.push([]);
          for (let c = 0; c < numCols; c++) {
            sheet.rows[row + r - 1][col + c - 1] = values[r][c];
          }
        }
      },
      setValue(v) { this.setValues([[v]]); },
      getValues() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            line.push((sheet.rows[row + r - 1] || [])[col + c - 1]);
          }
          out.push(line);
        }
        return out;
      }
    };
  }
}

const sheets = {
  '房間': new MockSheet('房間', ['房號', '狀態', '更新時間', '房間資料JSON']),
  '成績': new MockSheet('成績', ['姓名', '場次', '勝場', '敗場', '積分', '抓到吹牛', '最後遊玩']),
  '對局紀錄': new MockSheet('對局紀錄', ['時間', '房號', '局數', '喊價者', '喊價', '實際數量', '結果', '勝者/敗者'])
};

const SpreadsheetApp = {
  getActiveSpreadsheet: () => ({
    getSheetByName: name => sheets[name] || null,
    insertSheet: name => (sheets[name] = new MockSheet(name))
  })
};

let lockDepth = 0;
const LockService = {
  getScriptLock: () => ({
    waitLock() { lockDepth++; },
    releaseLock() { lockDepth--; }
  })
};

const ContentService = {
  MimeType: { JSON: 'application/json' },
  createTextOutput: text => ({
    _text: text,
    setMimeType() { return this; },
    getContent() { return this._text; }
  })
};

let uuidCounter = 0;
const Utilities = {
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  Charset: { UTF_8: 'UTF-8' },
  getUuid: () => `00000000-0000-4000-8000-${String(++uuidCounter).padStart(12, '0')}`,
  computeDigest(algo, value) {
    const buf = crypto.createHash('sha256').update(String(value), 'utf8').digest();
    return Array.from(buf).map(b => (b > 127 ? b - 256 : b)); // Apps Script 回傳 signed bytes
  }
};

// 可控的 Math.random：佇列裡放 0~1 的值，依序取用；用完回 0.5
const randomQueue = [];
const seededMath = Object.create(Math);
seededMath.random = () => (randomQueue.length ? randomQueue.shift() : 0.5);
// 讓下一顆骰子擲出指定點數
const queueDice = faces => faces.forEach(f => randomQueue.push((f - 0.5) / 6));
// 讓房號產生用掉 6 個 random（0 → 字元表第一個字元 'A'，但要避開重複房號，給不同值）
let roomSeed = 0;
const queueRoomCode = () => {
  roomSeed += 1;
  for (let i = 0; i < 6; i++) randomQueue.push(((roomSeed * 7 + i * 3) % 32 + 0.5) / 32);
};

const sandbox = { SpreadsheetApp, LockService, ContentService, Utilities, Math: seededMath, Date, console };
vm.createContext(sandbox);
vm.runInContext(code, sandbox, { filename: 'Code.gs' });

const post = data => JSON.parse(sandbox.doPost({ postData: { contents: JSON.stringify(data) } }).getContent());
const get = params => JSON.parse(sandbox.doGet({ parameter: params }).getContent());
const rawPost = contents => JSON.parse(sandbox.doPost({ postData: { contents } }).getContent());

// ------------------------------------------------------------ 斷言工具

let passed = 0;
const failures = [];
function check(label, cond, extra) {
  if (cond) { passed++; }
  else { failures.push(label + (extra !== undefined ? `（實際：${JSON.stringify(extra)}）` : '')); }
}
function eq(label, actual, expected) {
  check(label, JSON.stringify(actual) === JSON.stringify(expected), actual);
}
function expectError(label, res, keyword) {
  check(label, res.ok === false && typeof res.error === 'string' &&
    (!keyword || res.error.includes(keyword)), res);
}
const auth = p => ({ roomId: p.roomId, playerId: p.playerId, token: p.token });
const scoreRow = name => sheets['成績'].rows.find(r => r[0] === name);
const roomJson = roomId => {
  const row = sheets['房間'].rows.find(r => r[0] === roomId);
  return row ? JSON.parse(row[3]) : null;
};

// ------------------------------------------------------------ 基本：ping / 錯誤格式

check('doGet ping', get({ action: 'ping' }).ok === true);
check('doGet 無參數預設 ping', get({}).ok === true);
check('doPost ping', post({ action: 'ping' }).ok === true);
expectError('未知動作回中文錯誤', post({ action: 'nope' }), '不支援');
expectError('壞 JSON 回錯誤不丟例外', rawPost('{bad json'), '格式錯誤');
eq('空成績榜', get({ action: 'leaderboard' }).leaderboard, []);
check('lock 有正確釋放', lockDepth === 0, lockDepth);

// ------------------------------------------------------------ 開房 / 加入驗證

expectError('暱稱空白不能開房', post({ action: 'createRoom', name: '  ' }), '暱稱');
expectError('暱稱太長不能開房', post({ action: 'createRoom', name: '一二三四五六七八九十甲乙丙' }), '12');
expectError('骰子顆數只能 3 或 5', post({ action: 'createRoom', name: '阿明', dicePerPlayer: 4 }), '3 顆或 5 顆');
expectError('加入不存在的房間', post({ action: 'joinRoom', roomId: 'ZZZZZZ', name: '小華' }), '找不到');

// 主房間：阿明（房主）＋小華，5 顆、1 點萬用
queueRoomCode();
const a = post({ action: 'createRoom', name: '阿明' });
check('開房成功', a.ok === true, a);
check('房號 6 碼', /^[A-Z2-9]{6}$/.test(a.roomId), a.roomId);
check('開房回傳 token', typeof a.token === 'string' && a.token.length >= 16);
eq('預設 5 顆骰子', a.state.settings.dicePerPlayer, 5);
eq('預設 1 點萬用開', a.state.settings.wildOnes, true);
eq('開房者在 lobby 且是房主', [a.state.status, a.state.me.isHost], ['lobby', true]);

// token 只存 hash、明文不進試算表
const storedA = roomJson(a.roomId);
check('試算表存 tokenHash', typeof storedA.players[0].tokenHash === 'string' &&
  storedA.players[0].tokenHash.length === 64);
check('試算表不存 token 明文', !JSON.stringify(storedA).includes(a.token));
check('回傳狀態不含 tokenHash', !JSON.stringify(a.state).includes('tokenHash') &&
  !JSON.stringify(a.state).includes(storedA.players[0].tokenHash));

expectError('同房重複暱稱不能加入', post({ action: 'joinRoom', roomId: a.roomId, name: '阿明' }), '已經有人');
const b = post({ action: 'joinRoom', roomId: a.roomId.toLowerCase(), name: '小華' });
check('小寫房號也能加入', b.ok === true && b.roomId === a.roomId, b);
eq('加入後房內 2 人', b.state.players.length, 2);

// 身分驗證
expectError('錯誤 token 不能看狀態',
  post({ action: 'getState', roomId: a.roomId, playerId: a.playerId, token: 'wrong' }), '驗證失敗');
expectError('不在房間的人不能看狀態',
  post({ action: 'getState', roomId: a.roomId, playerId: 'nobody', token: 'x' }), '不在這個房間');
check('正確 token 可看狀態', post({ action: 'getState', ...auth(a) }).ok === true);

// ------------------------------------------------------------ 開局權限與人數

expectError('非房主不能開始', post({ action: 'startRound', ...auth(b) }), '房主');
expectError('lobby 不能按下一局', post({ action: 'nextRound', ...auth(a) }), '開牌後');

queueRoomCode();
const solo = post({ action: 'createRoom', name: '獨行俠' });
expectError('1 人不能開局', post({ action: 'startRound', ...auth(solo) }), '至少要 2 人');
const soloLeave = post({ action: 'leaveRoom', ...auth(solo) });
check('最後一人離開房間關閉', soloLeave.ok && soloLeave.roomClosed === true, soloLeave);
expectError('空房已刪除', post({ action: 'getState', ...auth(solo) }), '找不到');

// ------------------------------------------------------------ 第一局：萬用 1、喊價成立
// 阿明 [6,6,1,2,3]、小華 [6,1,4,5,2] → 6 的數量 3 + 萬用 1 共 2 = 5
queueDice([6, 6, 1, 2, 3, 6, 1, 4, 5, 2]);
const started = post({ action: 'startRound', ...auth(a) });
check('房主開始第一局', started.ok && started.state.status === 'playing', started);
eq('局數 1', started.state.round, 1);
eq('房主先喊', started.state.turnPlayerId, a.playerId);
eq('全場 10 顆骰子', started.state.totalDice, 10);
eq('自己看得到自己的骰子', started.state.myDice, [6, 6, 1, 2, 3]);
check('別人只給顆數不給骰子',
  started.state.players.every(p => p.dice === undefined && p.diceCount === 5),
  started.state.players);

const bView = post({ action: 'getState', ...auth(b) }).state;
eq('小華看到自己的骰子', bView.myDice, [6, 1, 4, 5, 2]);
check('小華看不到阿明的骰子', bView.players.every(p => p.dice === undefined));
check('狀態不洩漏任何 tokenHash', !JSON.stringify(bView).includes('tokenHash'));

expectError('遊戲中不能加入', post({ action: 'joinRoom', roomId: a.roomId, name: '路人' }), '進行中');
expectError('還沒喊價不能開', post({ action: 'challenge', ...auth(a) }), '還沒有人喊價');
expectError('沒輪到不能喊價', post({ action: 'bid', ...auth(b), qty: 3, face: 6 }), '還沒輪到');
expectError('第一喊至少 2 個', post({ action: 'bid', ...auth(a), qty: 1, face: 6 }), '至少要 2');
expectError('數量不能超過總骰數', post({ action: 'bid', ...auth(a), qty: 11, face: 6 }), '總數');
expectError('點數要是 1~6', post({ action: 'bid', ...auth(a), qty: 3, face: 7 }), '1 到 6');
expectError('數量要是整數', post({ action: 'bid', ...auth(a), qty: 2.5, face: 6 }), '整數');

const bid1 = post({ action: 'bid', ...auth(a), qty: 5, face: 6 });
check('阿明喊 5 個 6', bid1.ok && bid1.state.currentBid.qty === 5, bid1);
eq('喊完輪到小華', bid1.state.turnPlayerId, b.playerId);
eq('喊 6 不齋、1 仍萬用', [bid1.state.zhai, bid1.state.wildEffective], [false, true]);

expectError('同數量同點數不合法', post({ action: 'bid', ...auth(b), qty: 5, face: 6 }), '比上一手大');
expectError('數量減少不合法', post({ action: 'bid', ...auth(b), qty: 4, face: 6 }), '比上一手大');
expectError('喊價者不能自己開（沒輪到）', post({ action: 'challenge', ...auth(a) }), '還沒輪到');

// 小華開：實際 5 >= 5，喊價成立，阿明勝 +2、小華敗 -1
const reveal1 = post({ action: 'challenge', ...auth(b) });
check('開牌成功進 revealed', reveal1.ok && reveal1.state.status === 'revealed', reveal1);
eq('實際數量計入萬用 1', reveal1.state.lastResult.actual, 5);
eq('喊價成立沒抓到', reveal1.state.lastResult.caught, false);
eq('勝者阿明敗者小華',
  [reveal1.state.lastResult.winnerName, reveal1.state.lastResult.loserName], ['阿明', '小華']);
check('開牌後公開所有骰子',
  reveal1.state.players.every(p => Array.isArray(p.dice) && p.dice.length === 5));
eq('開牌公開的骰子正確',
  reveal1.state.lastResult.diceByPlayer.map(p => p.dice),
  [[6, 6, 1, 2, 3], [6, 1, 4, 5, 2]]);
const scoreOf = (state, name) => state.players.find(p => p.name === name).score;
eq('房內積分 勝+2 敗-1', [scoreOf(reveal1.state, '阿明'), scoreOf(reveal1.state, '小華')], [2, -1]);

// 全域成績與對局紀錄
eq('成績 阿明 1場1勝0敗2分0抓', scoreRow('阿明').slice(0, 6), ['阿明', 1, 1, 0, 2, 0]);
eq('成績 小華 1場0勝1敗-1分0抓', scoreRow('小華').slice(0, 6), ['小華', 1, 0, 1, -1, 0]);
check('成績有最後遊玩時間', scoreRow('阿明')[6] instanceof Date);
const rec1 = sheets['對局紀錄'].rows[1];
eq('對局紀錄第 1 筆', rec1.slice(1), [a.roomId, 1, '阿明', '5個6', 5, '喊價成立', '勝：阿明／敗：小華']);

expectError('開牌後不能再喊價', post({ action: 'bid', ...auth(b), qty: 6, face: 6 }), '不是喊價');
expectError('非房主不能下一局', post({ action: 'nextRound', ...auth(b) }), '房主');
expectError('revealed 不能用 startRound', post({ action: 'startRound', ...auth(a) }), '下一局');

// ------------------------------------------------------------ 第二局：齋、抓到吹牛
// 上一局敗者小華先喊。阿明 [1,1,6,6,2]、小華 [1,3,4,5,6]
queueDice([1, 1, 6, 6, 2, 1, 3, 4, 5, 6]);
const round2 = post({ action: 'nextRound', ...auth(a) });
check('下一局開始', round2.ok && round2.state.round === 2, round2);
eq('上一局敗者先喊', round2.state.turnPlayerId, b.playerId);
eq('新局齋重置、1 萬用', [round2.state.zhai, round2.state.wildEffective], [false, true]);
eq('新局喊價紀錄清空', round2.state.bids, []);

const bidZhai = post({ action: 'bid', ...auth(b), qty: 3, face: 1 });
check('小華喊 3 個 1', bidZhai.ok, bidZhai);
eq('喊 1 後變齋、1 不再萬用', [bidZhai.state.zhai, bidZhai.state.wildEffective], [true, false]);
check('齋有事件提示', bidZhai.state.message.includes('齋'), bidZhai.state.message);

expectError('齋後同數量點數沒加大不合法',
  post({ action: 'bid', ...auth(a), qty: 3, face: 1 }), '比上一手大');
const bid2 = post({ action: 'bid', ...auth(a), qty: 4, face: 6 });
check('阿明加量喊 4 個 6', bid2.ok, bid2);

// 小華開：齋了，6 只有 3 個（1 不算）< 4，抓到吹牛
const reveal2 = post({ action: 'challenge', ...auth(b) });
eq('齋後實際數量不計 1', reveal2.state.lastResult.actual, 3);
eq('抓到吹牛', reveal2.state.lastResult.caught, true);
eq('勝者小華敗者阿明',
  [reveal2.state.lastResult.winnerName, reveal2.state.lastResult.loserName], ['小華', '阿明']);
eq('房內積分累積', [scoreOf(reveal2.state, '阿明'), scoreOf(reveal2.state, '小華')], [1, 1]);
eq('抓到吹牛次數累計',
  reveal2.state.players.find(p => p.name === '小華').caught, 1);
eq('成績跨局累積 阿明', scoreRow('阿明').slice(0, 6), ['阿明', 2, 1, 1, 1, 0]);
eq('成績跨局累積 小華', scoreRow('小華').slice(0, 6), ['小華', 2, 1, 1, 1, 1]);
eq('對局紀錄第 2 筆', sheets['對局紀錄'].rows[2].slice(1),
  [a.roomId, 2, '阿明', '4個6', 3, '抓到吹牛', '勝：小華／敗：阿明']);

// 成績榜：同分同勝，抓到吹牛多者排前
const board = get({ action: 'leaderboard' }).leaderboard;
eq('成績榜排序', board.map(p => p.name), ['小華', '阿明']);
eq('成績榜欄位', [board[0].games, board[0].wins, board[0].score, board[0].caught], [2, 1, 1, 1]);
check('doPost 也能拿成績榜', post({ action: 'leaderboard' }).leaderboard.length === 2);

// ------------------------------------------------------------ 第三局：遊戲中離開作廢
queueDice([2, 2, 3, 3, 4, 5, 5, 6, 6, 1]);
const round3 = post({ action: 'nextRound', ...auth(a) });
eq('第三局敗者阿明先喊', round3.state.turnPlayerId, a.playerId);
check('阿明先喊一手', post({ action: 'bid', ...auth(a), qty: 3, face: 5 }).ok);
const bLeave = post({ action: 'leaveRoom', ...auth(b) });
check('小華遊戲中離開', bLeave.ok && bLeave.left === true, bLeave);
const afterLeave = post({ action: 'getState', ...auth(a) }).state;
eq('有人離開本局作廢回大廳', afterLeave.status, 'lobby');
eq('作廢後喊價清空', afterLeave.currentBid, null);
eq('作廢後只剩 1 人', afterLeave.players.length, 1);
check('作廢有提示訊息', afterLeave.message.includes('作廢'), afterLeave.message);
eq('作廢不影響已累積積分', scoreOf(afterLeave, '阿明'), 1);
expectError('離開的人不能再看狀態', post({ action: 'getState', ...auth(b) }), '不在這個房間');

// ------------------------------------------------------------ 關 1 點萬用 + 3 顆骰子
queueRoomCode();
const c = post({ action: 'createRoom', name: '阿哲', dicePerPlayer: 3, wildOnes: false });
eq('開房設定 3 顆、關萬用', [c.state.settings.dicePerPlayer, c.state.settings.wildOnes], [3, false]);
const d = post({ action: 'joinRoom', roomId: c.roomId, name: '小芬' });
// 阿哲 [6,1,1]、小芬 [2,3,4]：關萬用，6 實際只有 1
queueDice([6, 1, 1, 2, 3, 4]);
const cStart = post({ action: 'startRound', ...auth(c) });
eq('3 顆骰子全場 6 顆', [cStart.state.myDice.length, cStart.state.totalDice], [3, 6]);
eq('關萬用時 wildEffective 為 false', cStart.state.wildEffective, false);
check('阿哲喊 2 個 6', post({ action: 'bid', ...auth(c), qty: 2, face: 6 }).ok);
const cReveal = post({ action: 'challenge', ...auth(d) });
eq('關萬用實際數量不計 1', cReveal.state.lastResult.actual, 1);
eq('小芬抓到吹牛', [cReveal.state.lastResult.caught, cReveal.state.lastResult.winnerName], [true, '小芬']);
eq('成績 阿哲', scoreRow('阿哲').slice(0, 6), ['阿哲', 1, 0, 1, -1, 0]);
eq('成績 小芬', scoreRow('小芬').slice(0, 6), ['小芬', 1, 1, 0, 2, 1]);

// 開牌後可加入新人
const e = post({ action: 'joinRoom', roomId: c.roomId, name: '新朋友' });
check('開牌後可加入', e.ok && e.state.players.length === 3, e);

// ------------------------------------------------------------ 房主轉移 / 踢人 / 關房
queueRoomCode();
const f = post({ action: 'createRoom', name: '房主甲' });
const g = post({ action: 'joinRoom', roomId: f.roomId, name: '房客乙' });
const h = post({ action: 'joinRoom', roomId: f.roomId, name: '房客丙' });
expectError('非房主不能踢人', post({ action: 'kickPlayer', ...auth(g), targetId: h.playerId }), '房主');
expectError('房主不能踢自己', post({ action: 'kickPlayer', ...auth(f), targetId: f.playerId }), '自己');
const kicked = post({ action: 'kickPlayer', ...auth(f), targetId: h.playerId });
check('房主踢人成功', kicked.ok && kicked.state.players.length === 2, kicked);
expectError('被踢的人不能看狀態', post({ action: 'getState', ...auth(h) }), '不在這個房間');

post({ action: 'leaveRoom', ...auth(f) });
const gView = post({ action: 'getState', ...auth(g) }).state;
eq('房主離開自動轉移', [gView.hostId, gView.me.isHost], [g.playerId, true]);

expectError('非房主不能關房（先加一位）',
  (() => {
    const i2 = post({ action: 'joinRoom', roomId: f.roomId, name: '房客丁' });
    return post({ action: 'closeRoom', ...auth(i2) });
  })(), '房主');
const closed = post({ action: 'closeRoom', ...auth(g) });
check('房主關房', closed.ok && closed.state.status === 'closed', closed);
expectError('關閉的房間不能加入', post({ action: 'joinRoom', roomId: f.roomId, name: '遲到者' }), '關閉');
eq('關房後成員看得到 closed 狀態',
  post({ action: 'getState', ...auth(g) }).state.status, 'closed');

// 遊戲中踢人也作廢
queueRoomCode();
const j = post({ action: 'createRoom', name: '主持人' });
const k = post({ action: 'joinRoom', roomId: j.roomId, name: '玩家一' });
post({ action: 'joinRoom', roomId: j.roomId, name: '玩家二' });
queueDice(Array(15).fill(3));
post({ action: 'startRound', ...auth(j) });
post({ action: 'bid', ...auth(j), qty: 4, face: 3 });
const kickMid = post({ action: 'kickPlayer', ...auth(j), targetId: k.playerId });
eq('遊戲中踢人本局作廢', kickMid.state.status, 'lobby');
check('作廢訊息提到請出', kickMid.state.message.includes('請出'), kickMid.state.message);

// ------------------------------------------------------------ 滿房 + 喊價紀錄上限 30
queueRoomCode();
const host8 = post({ action: 'createRoom', name: '隊長' });
const members = [host8];
for (let i = 1; i <= 7; i++) {
  members.push(post({ action: 'joinRoom', roomId: host8.roomId, name: '隊員' + i }));
}
check('8 人滿房加入成功', members.every(m => m.ok), members.map(m => m.ok));
expectError('第 9 人不能加入', post({ action: 'joinRoom', roomId: host8.roomId, name: '候補' }), '已滿');

queueDice(Array(40).fill(2));
post({ action: 'startRound', ...auth(host8) });
// 連續 31 手合法喊價：(2,2..6) (3,1..6) (4,1..6) (5,1..6) (6,1..6) (7,1) (7,2)
const bidSeq = [];
for (let face = 2; face <= 6; face++) bidSeq.push([2, face]);
for (let qty = 3; qty <= 6; qty++) for (let face = 1; face <= 6; face++) bidSeq.push([qty, face]);
bidSeq.push([7, 1], [7, 2]);
let lastBidRes = null;
bidSeq.forEach(([qty, face], idx) => {
  const who = members[idx % 8];
  lastBidRes = post({ action: 'bid', ...auth(who), qty, face });
  if (!lastBidRes.ok) failures.push(`第 ${idx + 1} 手喊價 ${qty}個${face} 失敗：${lastBidRes.error}`);
});
passed += bidSeq.length;
check('31 手喊價全部合法', lastBidRes.ok === true, lastBidRes);
eq('喊價紀錄只留最近 30 筆', lastBidRes.state.bids.length, 30);
eq('保留的是最新 30 筆', [lastBidRes.state.bids[0].qty, lastBidRes.state.bids[0].face], [2, 3]);
check('事件紀錄也只留 30 筆', lastBidRes.state.events.length <= 30, lastBidRes.state.events.length);
const storedBig = roomJson(host8.roomId);
check('試算表內 JSON 歷史也已截斷',
  storedBig.bids.length === 30 && storedBig.events.length <= 30);
check('房間 JSON 大小受控（< 20KB）', JSON.stringify(storedBig).length < 20000,
  JSON.stringify(storedBig).length);

// 同數量加大點數的合法路徑（在滿房局驗證過 2,2→2,3），再驗數量增加任意點數
const nextWho = members[31 % 8];
check('數量增加可任意點數', post({ action: 'bid', ...auth(nextWho), qty: 8, face: 1 }).ok);

// ------------------------------------------------------------ 收尾檢查

check('全程 lock 都正確釋放', lockDepth === 0, lockDepth);
eq('對局紀錄共 3 局', sheets['對局紀錄'].rows.length - 1, 3);
eq('成績共 4 人', sheets['成績'].rows.length - 1, 4);
const finalBoard = get({ action: 'leaderboard' }).leaderboard;
eq('最終成績榜第一名小芬（2 分）', finalBoard[0].name, '小芬');

console.log(`\n吹牛骰子後端測試：${passed} 項通過，${failures.length} 項失敗`);
if (failures.length) {
  failures.forEach(f => console.log('  ✗ ' + f));
  process.exit(1);
}
console.log('全部通過 ✓');
