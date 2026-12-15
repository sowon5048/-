
// ====================================
// CODE 오락실 - 끝말잇기
// 게임 기본 설정
// ====================================

const INITIAL_TIME = 10;
const MIN_TIME = 3;
const DECREASE_EVERY = 5;

const LETTER_SCORE = 10;
const MAX_SPEED_BONUS = 50;

const ROOM_LIFETIME = 6 * 60 * 60 * 1000;


// ====================================
// 웹사이트 실행
// ====================================

function doGet() {

  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('CODE 오락실 - 끝말잇기')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );

}


// ====================================
// 초기 설정
// ====================================

function setup() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  PropertiesService.getScriptProperties()
    .setProperty('SHEET_ID', ss.getId());

  let rooms = ss.getSheetByName('Rooms');

  if (!rooms) {
    rooms = ss.insertSheet('Rooms');
  }

  if (rooms.getLastRow() === 0) {

    rooms.appendRow([
      '방 번호',
      '게임 데이터',
      '최종 수정'
    ]);

    rooms.getRange('A:A')
      .setNumberFormat('@');

    rooms.setFrozenRows(1);

    rooms.getRange('A1:C1')
      .setBackground('#254AC4')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');

  }

  let words = ss.getSheetByName('Words');

  if (!words) {
    words = ss.insertSheet('Words');
  }

  if (words.getLastRow() === 0) {

    words.getRange('A1').setValue('단어');

    words.setFrozenRows(1);

    words.getRange('A1')
      .setBackground('#254AC4')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');

    // 테스트용 단어 목록

    const sample = [...new Set((

      '사과 과자 자동차 차고 고양이 이불 ' +
      '불고기 기차 차표 표범 범인 인형 ' +
      '형제 제비 비행기 기린 린스 스포츠 ' +
      '학교 교실 실내 내복 복숭아 아기 ' +
      '기름 음식 식당 당근 근육 육지 지구 ' +
      '구름 음악 악기 바다 다리 리본 본부 ' +
      '부자 자전거 거울 울타리 나무 무지개 ' +
      '개미 미술 술래 래퍼 퍼즐 즐거움 ' +
      '운동 동물 물고기 기러기 컴퓨터 터널 ' +
      '널빤지 지갑 가방 방문 문구 구두 ' +
      '두부 부엉이 이름 음료 요리 이야기 ' +
      '기분 분수 수박 박수 수영 영화 ' +
      '화장품 품질 질문 문제 제목 목도리 ' +
      '리어카 카메라 라디오 오리 리모컨 ' +
      '컨디션 책상 상자 자물쇠 쇠고기 ' +
      '강아지 지우개 개구리 리듬 하늘 늘보 ' +
      '보리 이슬 슬리퍼 퍼레이드 드럼 럼주 ' +
      '주전자 전기자동차 전기 전자 반도체 ' +
      '체육 육상 상어 어항 항공기 기계 ' +
      '계단 단어 어깨 깨소금 금요일 ' +
      '일기 기상청 청소 소방차 차례 예절 ' +
      '절구 구슬 슬픔 행복 복권 권리 ' +
      '이유 유리 이발 발자국 국수 수학 ' +
      '학습 습관 관광 광장 장난감 감자 ' +
      '자석 석탄 탄산수 수돗물 물병 병원 ' +
      '원숭이 이마 마늘 늘임표 표지판 ' +
      '판자 자리 리코더 더위 위성 성냥 ' +
      '성적 적금 금속 속도 도서관 ' +
      '관람차 차선 선물 물감 감기 ' +
      '기술 술잔 잔디 디지털 털실 ' +
      '실험 험담 담요 요리사 사진 ' +
      '진주 주머니 니트 트럭 럭비 ' +
      '비둘기 기념품 품종 종이 이모 ' +
      '모자 자두 두루미 미나리 리본 ' +
      '바나나 나비 비누 누나 나라 ' +
      '라면 면봉 봉투 투명 유리창 ' +
      '창문 문자 자판기 기차역 역전 ' +
      '전구 구두쇠 쇠망치 치마 마차 ' +
      '차량 양말 말벌 벌집 집게 게장 ' +
      '장미 미용실 실수 수건 건물 ' +
      '물통 통나무 무용 용기 기적 ' +
      '적도 도마 마법 법률 율동 동화 ' +
      '화분 분필 필통 통조림 임금 금붕어 ' +
      '어머니 니은 은행 행성 성격 격자 ' +
      '자연 연필 필기 기둥 둥지 지렁이 ' +
      '이산화탄소 소금 금요일 일요일 ' +
      '전자레인지 지하철 철도 도로 로봇 ' +
      '봇물 물방울 울음소리 리그 그네 ' +
      '네모 모래 래퍼 퍼즐 조개 개나리 ' +
      '나침반 반지 지구본 본보기 ' +
      '전기전자공학 공학 학문 문학 ' +
      '컴퓨터공학 소프트웨어 인공지능 ' +
      '능력 역사 사전 전기밥솥 ' +
      '수산물 생선 선풍기 기숙사 ' +
      '사탕 탕수육 육각형 형광등 ' +
      '등산 산책 책가방 방울토마토 ' +
      '토끼 끼니 니켈 켈빈 빈칸'

    ).trim().split(/\s+/))];

    words.getRange(2, 1, sample.length, 1)
      .setValues(sample.map(w => [w]));

  }

}


// ====================================
// 스프레드시트 연결
// ====================================

function spreadsheet_() {

  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SHEET_ID');

  if (!id) {
    throw new Error('setup을 먼저 실행하세요.');
  }

  return SpreadsheetApp.openById(id);

}


// ====================================
// 동시 실행 충돌 방지
// ====================================

function locked_(fn) {

  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    return fn();

  } finally {

    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }

  }

}


// ====================================
// 게임방 검색 및 저장
// ====================================

function findRoom_(code) {

  const sh = spreadsheet_()
    .getSheetByName('Rooms');

  const last = sh.getLastRow();

  if (last < 2) return null;

  const cell = sh
    .getRange(2, 1, last - 1, 1)
    .createTextFinder(String(code))
    .matchEntireCell(true)
    .findNext();

  if (!cell) return null;

  const row = cell.getRow();

  const room = JSON.parse(
    sh.getRange(row, 2).getValue()
  );

  return { row, room };

}


function saveRoom_(row, room) {

  room.updatedAt = Date.now();

  spreadsheet_()
    .getSheetByName('Rooms')
    .getRange(row, 2, 1, 2)
    .setValues([[
      JSON.stringify(room),
      new Date()
    ]]);

}


function requireRoom_(code) {

  const found = findRoom_(code);

  if (!found) {
    throw new Error('존재하지 않는 게임방입니다.');
  }

  return found;

}


// ====================================
// 오래된 게임방 정리
// ====================================

function cleanupRooms_() {

  const sh = spreadsheet_()
    .getSheetByName('Rooms');

  const data = sh.getDataRange().getValues();

  for (let i = data.length - 1; i >= 1; i--) {

    const updated = new Date(data[i][2])
      .getTime();

    if (
      Number.isFinite(updated) &&
      Date.now() - updated > ROOM_LIFETIME
    ) {

      sh.deleteRow(i + 1);

    }

  }

}


// ====================================
// 접근 권한 확인
// ====================================

function authorize_(room, token) {

  if (!token) {
    throw new Error('접근 권한이 없습니다.');
  }

  if (token === room.hostToken) return;

  if (room.players.some(p => p.token === token)) {
    return;
  }

  throw new Error('접근 권한이 없습니다.');

}


// ====================================
// 공개할 게임 정보
// ====================================

function publicRoom_(room, token, message) {

  const me = room.players.find(
    p => p.token === token
  );

  const maxScore = Math.max(
    0,
    ...room.players.map(p => p.score)
  );

  const highScorers = room.players
    .filter(p => p.score === maxScore)
    .map(p => p.name);

  return {

    code: room.code,

    maxPlayers: room.maxPlayers,

    status: room.status,

    players: room.players.map(p => ({

      id: p.id,

      name: p.name,

      alive: p.alive,

      score: p.score

    })),

    currentWord: room.currentWord,

    allowedLetters: room.currentWord
      ? allowedLetters_(room.currentWord.slice(-1))
      : [],

    usedWords: room.usedWords,

    turn: room.turn,

    turnId: room.turnId,

    deadline: room.deadline,

    duration: room.duration,

    count: room.count,

    firstRound:
      room.turnsTaken < room.maxPlayers,

    notice: room.notice,

    lastGain: room.lastGain,

    winner: room.winner,

    highScorers: highScorers,

    maxScore: maxScore,

    serverTime: Date.now(),

    isHost: token === room.hostToken,

    myId: me ? me.id : null,

    message: message || ''

  };

}


// ====================================
// 게임방 생성
// ====================================

function createRoom(maxPlayers) {

  maxPlayers = Number(maxPlayers);

  if (![2, 3, 4].includes(maxPlayers)) {
    throw new Error('인원수를 확인하세요.');
  }

  return locked_(() => {

    cleanupRooms_();

    let code = '';

    for (let i = 0; i < 100; i++) {

      const candidate = String(
        Math.floor(1000 + Math.random() * 9000)
      );

      if (!findRoom_(candidate)) {

        code = candidate;

        break;

      }

    }

    if (!code) {
      throw new Error('게임방 생성에 실패했습니다.');
    }

    const hostToken = Utilities.getUuid();

    const room = {

      code,

      hostToken,

      maxPlayers,

      status: 'waiting',

      players: [],

      currentWord: '',

      usedWords: [],

      turn: 0,

      turnId: 0,

      turnsTaken: 0,

      count: 0,

      deadline: 0,

      duration: INITIAL_TIME,

      notice: '참가자를 기다리고 있습니다.',

      lastGain: null,

      winner: '',

      updatedAt: Date.now()

    };

    spreadsheet_()
      .getSheetByName('Rooms')
      .appendRow([
        code,
        JSON.stringify(room),
        new Date()
      ]);

    return {

      token: hostToken,

      room: publicRoom_(room, hostToken)

    };

  });

}


// ====================================
// 게임방 참가
// ====================================

function joinRoom(code, name) {

  code = String(code).trim();

  name = String(name).trim();

  if (!/^\d{4}$/.test(code)) {
    throw new Error('방 번호 4자리를 입력하세요.');
  }

  if (!/^[가-힣a-zA-Z0-9 ]{1,12}$/.test(name)) {
    throw new Error('닉네임은 1~12자로 입력하세요.');
  }

  return locked_(() => {

    const found = requireRoom_(code);

    const room = found.room;

    if (room.status !== 'waiting') {
      throw new Error('이미 시작된 게임입니다.');
    }

    if (room.players.length >= room.maxPlayers) {
      throw new Error('게임방 인원이 가득 찼습니다.');
    }

    if (room.players.some(p => p.name === name)) {
      throw new Error('이미 사용 중인 닉네임입니다.');
    }

    const token = Utilities.getUuid();

    room.players.push({

      id: Utilities.getUuid(),

      token,

      name,

      alive: true,

      score: 0

    });

    saveRoom_(found.row, room);

    return {

      token,

      room: publicRoom_(room, token)

    };

  });

}


// ====================================
// 단어 사전
// ====================================

function dictionaryRange_() {

  const sh = spreadsheet_()
    .getSheetByName('Words');

  const last = sh.getLastRow();

  if (last < 2) {
    throw new Error('Words 시트에 단어가 없습니다.');
  }

  return sh.getRange(2, 1, last - 1, 1);

}


function existsWord_(word) {

  const cache = CacheService.getScriptCache();

  const key = 'word:' + word;

  const saved = cache.get(key);

  if (saved !== null) {
    return saved === '1';
  }

  const exists = dictionaryRange_()

    .createTextFinder(word)

    .matchEntireCell(true)

    .findNext() !== null;

  cache.put(
    key,
    exists ? '1' : '0',
    60
  );

  return exists;

}


// ====================================
// 두음법칙
// ====================================

function allowedLetters_(letter) {

  const result = [letter];

  const n = letter.charCodeAt(0) - 44032;

  if (n < 0 || n > 11171) {
    return result;
  }

  const first = Math.floor(n / 588);

  const vowel = Math.floor(
    (n % 588) / 28
  );

  const final = n % 28;

  const make = initial =>
    String.fromCharCode(
      44032 + initial * 588 + vowel * 28 + final
    );

  // ㄹ → ㅇ

  if (
    first === 5 &&
    [2, 6, 7, 12, 17, 20].includes(vowel)
  ) {

    result.push(make(11));

  }

  // ㄹ → ㄴ

  if (
    first === 5 &&
    [0, 1, 8, 11, 13, 18].includes(vowel)
  ) {

    result.push(make(2));

  }

  // ㄴ → ㅇ

  if (
    first === 2 &&
    [6, 12, 17, 20].includes(vowel)
  ) {

    result.push(make(11));

  }

  return [...new Set(result)];

}


// ====================================
// 한방 단어 검사
// ====================================

function hasNextWord_(word, usedWords) {

  const letters = allowedLetters_(
    word.slice(-1)
  );

  const used = new Set([
    ...usedWords,
    word
  ]);

  const pattern =
    '^[' + letters.join('') + '][가-힣]{1,29}$';

  const finder = dictionaryRange_()

    .createTextFinder(pattern)

    .useRegularExpression(true)

    .matchEntireCell(true);

  const first = finder.findNext();

  if (!first) return false;

  let cell = first;

  const firstRow = first.getRow();

  do {

    const candidate = String(
      cell.getValue()
    ).trim();

    if (!used.has(candidate)) {
      return true;
    }

    cell = finder.findNext();

  } while (
    cell &&
    cell.getRow() !== firstRow
  );

  return false;

}


// ====================================
// 제한 시간 계산
// ====================================

function duration_(count) {

  return Math.max(

    MIN_TIME,

    INITIAL_TIME -
      Math.floor(count / DECREASE_EVERY)

  );

}


// ====================================
// 점수 계산
// ====================================

function calculateScore_(word, room, receivedAt) {

  const base =
    word.length * LETTER_SCORE;

  const remaining = Math.max(

    0,

    room.deadline - receivedAt

  );

  const ratio = Math.min(

    1,

    remaining / (room.duration * 1000)

  );

  const bonus = Math.round(

    ratio * MAX_SPEED_BONUS

  );

  return {

    base,

    bonus,

    total: base + bonus

  };

}


// ====================================
// 다음 참가자 차례
// ====================================

function nextTurn_(room) {

  for (let i = 1; i <= room.players.length; i++) {

    const next =
      (room.turn + i) % room.players.length;

    if (room.players[next].alive) {

      room.turn = next;

      room.turnId++;

      room.duration = duration_(room.count);

      room.deadline =
        Date.now() + room.duration * 1000;

      return;

    }

  }

}


// ====================================
// 승리자 확인
// ====================================

function checkWinner_(room) {

  const alive = room.players.filter(
    p => p.alive
  );

  if (alive.length <= 1) {

    room.status = 'finished';

    room.winner = alive.length

      ? alive[0].name

      : '승리자 없음';

    room.deadline = 0;

    room.turnId++;

    return true;

  }

  return false;

}


// ====================================
// 시간 초과 및 탈락
// ====================================

function expire_(room, now = Date.now()) {

  if (room.status !== 'playing') return false;

  if (now < room.deadline) return false;

  const player = room.players[room.turn];

  player.alive = false;

  room.turnsTaken++;

  room.lastGain = null;

  room.notice =
    player.name + '님 시간 초과로 탈락!';

  if (!checkWinner_(room)) {

    nextTurn_(room);

  }

  return true;

}


// ====================================
// 게임 시작
// ====================================

function startGame(code, token) {

  return locked_(() => {

    const found = requireRoom_(code);

    const room = found.room;

    if (room.hostToken !== token) {
      throw new Error('운영자만 시작할 수 있습니다.');
    }

    if (room.status !== 'waiting') {
      throw new Error('이미 시작된 게임입니다.');
    }

    if (room.players.length !== room.maxPlayers) {
      throw new Error('모든 참가자가 접속해야 합니다.');
    }

    const starters = [

      '사과',
      '학교',
      '자동차',
      '바다',
      '나무',
      '운동',
      '하늘',
      '수박',
      '가방',
      '기차'

    ];

    // 시작 단어 후보를 무작위로 섞기

    for (let i = starters.length - 1; i > 0; i--) {

      const j = Math.floor(
        Math.random() * (i + 1)
      );

      [starters[i], starters[j]] =
        [starters[j], starters[i]];

    }

    const starter = starters.find(
      w => existsWord_(w) && hasNextWord_(w, [])
    );

    if (!starter) {
      throw new Error('시작 가능한 단어가 없습니다.');
    }

    room.status = 'playing';

    room.currentWord = starter;

    room.usedWords = [starter];

    room.count = 0;

    room.turnsTaken = 0;

    room.turnId = 1;

    room.turn = Math.floor(
      Math.random() * room.players.length
    );

    room.players.forEach(p => {

      p.alive = true;

      p.score = 0;

    });

    room.duration = INITIAL_TIME;

    room.deadline =
      Date.now() + INITIAL_TIME * 1000;

    room.notice = '게임 시작!';

    room.lastGain = null;

    saveRoom_(found.row, room);

    return publicRoom_(room, token);

  });

}


// ====================================
// 단어 제출 및 점수 부여
// ====================================

function submitWord(code, token, word, turnId) {

  // 서버에 요청이 도착한 시간 기록

  const receivedAt = Date.now();

  word = String(word).trim();

  return locked_(() => {

    const found = requireRoom_(code);

    const room = found.room;

    authorize_(room, token);

    if (room.status !== 'playing') {

      return publicRoom_(
        room,
        token,
        '게임이 종료되었습니다.'
      );

    }

    if (room.turnId !== turnId) {

      return publicRoom_(
        room,
        token,
        '이미 차례가 변경되었습니다.'
      );

    }

    if (expire_(room, receivedAt)) {

      saveRoom_(found.row, room);

      return publicRoom_(
        room,
        token,
        '제한 시간이 초과되었습니다.'
      );

    }

    const player = room.players[room.turn];

    if (player.token !== token || !player.alive) {

      return publicRoom_(
        room,
        token,
        '자신의 차례가 아닙니다.'
      );

    }

    // 단어 길이와 한글 검사

    if (!/^[가-힣]{2,30}$/.test(word)) {

      return publicRoom_(
        room,
        token,
        '2~30글자의 한글 단어를 입력하세요.'
      );

    }

    // 끝말잇기 규칙 검사

    const letters = allowedLetters_(
      room.currentWord.slice(-1)
    );

    if (!letters.includes(word[0])) {

      return publicRoom_(
        room,
        token,
        '앞 단어와 연결되지 않습니다.'
      );

    }

    // 중복 검사

    if (room.usedWords.includes(word)) {

      return publicRoom_(
        room,
        token,
        '이미 사용한 단어입니다.'
      );

    }

    // 사전 검사

    if (!existsWord_(word)) {

      return publicRoom_(
        room,
        token,
        '사전에 등록되지 않은 단어입니다.'
      );

    }

    // 첫 바퀴 한방 단어 검사

    if (
      room.turnsTaken < room.maxPlayers &&
      !hasNextWord_(word, room.usedWords)
    ) {

      return publicRoom_(
        room,
        token,
        '첫 바퀴에는 한방 단어를 사용할 수 없습니다.'
      );

    }

    // 점수 계산

    const gain = calculateScore_(
      word,
      room,
      receivedAt
    );

    player.score += gain.total;

    room.lastGain = {

      player: player.name,

      word: word,

      base: gain.base,

      bonus: gain.bonus,

      total: gain.total

    };

    // 유효한 단어 저장

    room.currentWord = word;

    room.usedWords.push(word);

    room.count++;

    room.turnsTaken++;

    room.notice =

      player.name +

      ' : ' +

      word +

      ' (+' +

      gain.total +

      '점)';

    nextTurn_(room);

    saveRoom_(found.row, room);

    return publicRoom_(
      room,
      token,
      '+' + gain.total + '점 획득!'
    );

  });

}


// ====================================
// 현재 게임 상태 조회
// ====================================

function getRoom(code, token) {

  return locked_(() => {

    const found = requireRoom_(code);

    const room = found.room;

    authorize_(room, token);

    if (expire_(room)) {

      saveRoom_(found.row, room);

    }

    return publicRoom_(room, token);

  });

}


// ====================================
// 참가자가 대기실에서 나가기
// ====================================

function leaveRoom(code, token) {

  return locked_(() => {

    const found = requireRoom_(code);

    const room = found.room;

    authorize_(room, token);

    if (room.status !== 'waiting') {

      throw new Error(
        '게임이 시작된 후에는 나갈 수 없습니다.'
      );

    }

    room.players = room.players.filter(
      p => p.token !== token
    );

    saveRoom_(found.row, room);

    return true;

  });

}


// ====================================
// 운영자가 게임방 종료
// ====================================

function closeRoom(code, token) {

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) return true;

    if (found.room.hostToken !== token) {

      throw new Error(
        '운영자만 게임방을 종료할 수 있습니다.'
      );

    }

    spreadsheet_()

      .getSheetByName('Rooms')

      .deleteRow(found.row);

    return true;

  });

}
