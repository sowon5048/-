
const INITIAL_TIME = 10;
const MIN_TIME = 3;
const DECREASE_EVERY = 5;


// 웹사이트 실행
function doGet() {

  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('CODE 오락실 - 끝말잇기')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );

}


// 스프레드시트 초기 설정
function setup() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  PropertiesService
    .getScriptProperties()
    .setProperty('SHEET_ID', ss.getId());

  let rooms = ss.getSheetByName('Rooms');

  if (!rooms) {

    rooms = ss.insertSheet('Rooms');

    rooms.appendRow([
      '방 번호',
      '게임 데이터',
      '최종 수정'
    ]);

    rooms.getRange('A:A')
      .setNumberFormat('@');

    rooms.setFrozenRows(1);

  }

  let words = ss.getSheetByName('Words');

  if (!words) {

    words = ss.insertSheet('Words');

    words.getRange('A1').setValue('단어');

    words.setFrozenRows(1);

    // 초기 테스트용 단어

    const sample = [

      '사과','과자','자동차','차고',
      '고양이','이불','불고기','기차',
      '차표','표범','범인','인형',
      '형제','제비','비행기','기린',
      '린스','스포츠','츠바이크',
      '학교','교실','실내','내복',
      '복숭아','아기','기름','음식',
      '식당','당근','근육','육지',
      '지구','구름','음악','악기',
      '바다','다리','리본','본부',
      '부자','자전거','거울','울타리',
      '나무','무지개','개미','미술',
      '술래','래퍼','퍼즐','즐거움',
      '운동','동물','물고기','기러기',
      '컴퓨터','터널','널빤지','지갑',
      '가방','방문','문구','구두',
      '두부','부엉이','이름','음료',
      '요리','이야기','기분','분수',
      '수박','박수','수영','영화',
      '화장품','품질','질문','문제',
      '제목','목도리','리어카','카메라',
      '라디오','오리','리모컨','컨디션',
      '책상','상자','자물쇠','쇠고기',
      '강아지','지우개','개구리','리듬',
      '하늘','늘보','보리','이슬',
      '슬리퍼','퍼레이드','드럼','럼주'

    ];

    words.getRange(2, 1, sample.length, 1)
      .setValues(sample.map(w => [w]));

  }

}


// 스프레드시트 연결
function spreadsheet_() {

  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SHEET_ID');

  if (!id) {

    throw new Error(
      'setup 함수를 먼저 실행하세요.'
    );

  }

  return SpreadsheetApp.openById(id);

}


// 동시 접속으로 인한 충돌 방지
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


// 게임방 찾기
function findRoom_(code) {

  const sheet = spreadsheet_()
    .getSheetByName('Rooms');

  const last = sheet.getLastRow();

  if (last < 2) return null;

  const cell = sheet
    .getRange(2, 1, last - 1, 1)
    .createTextFinder(String(code))
    .matchEntireCell(true)
    .findNext();

  if (!cell) return null;

  const row = cell.getRow();

  const value = sheet
    .getRange(row, 2)
    .getValue();

  return {

    row: row,

    room: JSON.parse(value)

  };

}


// 게임방 저장
function saveRoom_(row, room) {

  spreadsheet_()
    .getSheetByName('Rooms')
    .getRange(row, 2, 1, 2)
    .setValues([[
      JSON.stringify(room),
      new Date()
    ]]);

}


// 참가자에게 공개할 게임 정보
function publicRoom_(room, token, message) {

  const me = room.players.find(
    p => p.token === token
  );

  return {

    code: room.code,

    maxPlayers: room.maxPlayers,

    status: room.status,

    players: room.players.map(p => ({

      id: p.id,
      name: p.name,
      alive: p.alive

    })),

    currentWord: room.currentWord,

    turn: room.turn,

    usedWords: room.usedWords,

    deadline: room.deadline,

    duration: room.duration,

    winner: room.winner,

    count: room.count,

    notice: room.notice,

    serverTime: Date.now(),

    isHost: token === room.hostToken,

    myId: me ? me.id : null,

    message: message || ''

  };

}


// 게임방 생성
function createRoom(maxPlayers) {

  maxPlayers = Number(maxPlayers);

  if (![2, 3, 4].includes(maxPlayers)) {

    throw new Error('인원수를 확인하세요.');

  }

  return locked_(() => {

    let code;

    do {

      code = String(
        Math.floor(
          1000 + Math.random() * 9000
        )
      );

    } while (findRoom_(code));

    const hostToken = Utilities.getUuid();

    const room = {

      code: code,

      hostToken: hostToken,

      maxPlayers: maxPlayers,

      status: 'waiting',

      players: [],

      currentWord: '',

      turn: 0,

      usedWords: [],

      deadline: 0,

      duration: INITIAL_TIME,

      winner: '',

      count: 0,

      notice: '참가자를 기다리는 중입니다.'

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


// 게임방 참가
function joinRoom(code, name) {

  code = String(code).trim();

  name = String(name).trim();

  if (!/^\d{4}$/.test(code)) {

    throw new Error(
      '방 번호 4자리를 입력하세요.'
    );

  }

  if (!/^[가-힣a-zA-Z0-9 ]{1,12}$/.test(name)) {

    throw new Error(
      '닉네임은 1~12자로 입력하세요.'
    );

  }

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) {

      throw new Error(
        '존재하지 않는 게임방입니다.'
      );

    }

    const room = found.room;

    if (room.status !== 'waiting') {

      throw new Error(
        '이미 시작된 게임입니다.'
      );

    }

    if (room.players.length >= room.maxPlayers) {

      throw new Error(
        '게임방 인원이 가득 찼습니다.'
      );

    }

    if (room.players.some(p => p.name === name)) {

      throw new Error(
        '이미 사용 중인 닉네임입니다.'
      );

    }

    const token = Utilities.getUuid();

    room.players.push({

      id: Utilities.getUuid(),

      token: token,

      name: name,

      alive: true

    });

    saveRoom_(found.row, room);

    return {

      token: token,

      room: publicRoom_(room, token)

    };

  });

}


// 현재 사용자의 접근 권한 확인
function authorize_(room, token) {

  if (room.hostToken === token) return;

  if (room.players.some(p => p.token === token)) {

    return;

  }

  throw new Error('접근 권한이 없습니다.');

}


// 국어사전 가져오기
function dictionaryRange_() {

  const sheet = spreadsheet_()
    .getSheetByName('Words');

  const last = sheet.getLastRow();

  if (last < 2) {

    throw new Error(
      'Words 시트에 단어가 없습니다.'
    );

  }

  return sheet.getRange(2, 1, last - 1, 1);

}


// 사전에 존재하는 단어인지 확인
function existsWord_(word) {

  return dictionaryRange_()
    .createTextFinder(word)
    .matchEntireCell(true)
    .findNext() !== null;

}


// 두음법칙 적용
function allowedLetters_(letter) {

  const result = [letter];

  const code = letter.charCodeAt(0) - 44032;

  if (code < 0 || code > 11171) {

    return result;

  }

  const first = Math.floor(code / 588);

  const vowel = Math.floor(
    (code % 588) / 28
  );

  const final = code % 28;

  function make(initial) {

    return String.fromCharCode(

      44032 +

      initial * 588 +

      vowel * 28 +

      final

    );

  }

  // ㄹ 초성이 ㅇ 또는 ㄴ으로 변경

  if (first === 5) {

    if ([2, 6, 7, 12, 17, 20].includes(vowel)) {

      result.push(make(11));

    }

    if ([0, 1, 8, 11, 13, 18].includes(vowel)) {

      result.push(make(2));

    }

  }

  // ㄴ 초성이 ㅇ으로 변경

  if (
    first === 2 &&
    [6, 12, 17, 20].includes(vowel)
  ) {

    result.push(make(11));

  }

  return [...new Set(result)];

}


// 이어갈 수 있는 단어가 있는지 확인
function hasNextWord_(word, usedWords) {

  const letters = allowedLetters_(
    word.slice(-1)
  );

  const used = new Set([
    ...usedWords,
    word
  ]);

  const pattern =
    '^[' + letters.join('') + '][가-힣]+$';

  const matches = dictionaryRange_()

    .createTextFinder(pattern)

    .useRegularExpression(true)

    .matchEntireCell(true)

    .findAll();

  return matches.some(cell => {

    const candidate = String(
      cell.getValue()
    ).trim();

    return !used.has(candidate);

  });

}


// 제한 시간 계산
function duration_(count) {

  return Math.max(

    MIN_TIME,

    INITIAL_TIME -
      Math.floor(count / DECREASE_EVERY)

  );

}


// 다음 살아 있는 참가자로 변경
function nextTurn_(room) {

  for (let i = 1; i <= room.players.length; i++) {

    const next =
      (room.turn + i) % room.players.length;

    if (room.players[next].alive) {

      room.turn = next;

      room.duration = duration_(room.count);

      room.deadline =
        Date.now() + room.duration * 1000;

      return;

    }

  }

}


// 승리자 확인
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

    return true;

  }

  return false;

}


// 시간 초과 처리
function expire_(room) {

  if (room.status !== 'playing') {

    return false;

  }

  if (Date.now() < room.deadline) {

    return false;

  }

  const player = room.players[room.turn];

  player.alive = false;

  room.notice =
    player.name + '님 시간 초과로 탈락!';

  if (!checkWinner_(room)) {

    nextTurn_(room);

  }

  return true;

}


// 게임 시작
function startGame(code, token) {

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) {

      throw new Error('게임방이 없습니다.');

    }

    const room = found.room;

    if (room.hostToken !== token) {

      throw new Error(
        '운영자만 시작할 수 있습니다.'
      );

    }

    if (room.status !== 'waiting') {

      throw new Error(
        '이미 시작된 게임입니다.'
      );

    }

    if (room.players.length !== room.maxPlayers) {

      throw new Error(
        '모든 참가자가 접속해야 합니다.'
      );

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

    ].filter(w =>

      existsWord_(w) && hasNextWord_(w, [])

    );

    if (!starters.length) {

      throw new Error(
        '사전에 시작 가능한 단어가 없습니다.'
      );

    }

    const starter = starters[

      Math.floor(
        Math.random() * starters.length
      )

    ];

    room.status = 'playing';

    room.currentWord = starter;

    room.usedWords = [starter];

    room.count = 0;

    room.turn = Math.floor(
      Math.random() * room.players.length
    );

    room.players.forEach(
      p => p.alive = true
    );

    room.duration = INITIAL_TIME;

    room.deadline =
      Date.now() + INITIAL_TIME * 1000;

    room.notice = '게임 시작!';

    saveRoom_(found.row, room);

    return publicRoom_(room, token);

  });

}


// 단어 제출
function submitWord(code, token, word) {

  word = String(word).trim();

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) {

      throw new Error('게임방이 없습니다.');

    }

    const room = found.room;

    authorize_(room, token);

    // 시간 초과가 먼저 발생했는지 확인

    if (expire_(room)) {

      saveRoom_(found.row, room);

      return publicRoom_(
        room,
        token,
        '제한 시간이 초과되었습니다.'
      );

    }

    if (room.status !== 'playing') {

      return publicRoom_(
        room,
        token,
        '진행 중인 게임이 없습니다.'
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

    // 두 글자 이상의 한글 단어만 허용

    if (!/^[가-힣]{2,30}$/.test(word)) {

      return publicRoom_(
        room,
        token,
        '두 글자 이상의 한글 단어를 입력하세요.'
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
        '앞 단어의 마지막 글자와 연결되지 않습니다.'
      );

    }

    // 중복 단어 검사

    if (room.usedWords.includes(word)) {

      return publicRoom_(
        room,
        token,
        '이미 사용한 단어입니다.'
      );

    }

    // 국어사전 검사

    if (!existsWord_(word)) {

      return publicRoom_(
        room,
        token,
        '사전에 등록되지 않은 단어입니다.'
      );

    }

    // 첫 바퀴 한방 단어 금지

    if (
      room.count < room.maxPlayers &&
      !hasNextWord_(word, room.usedWords)
    ) {

      return publicRoom_(
        room,
        token,
        '첫 바퀴에는 한방 단어를 사용할 수 없습니다.'
      );

    }

    // 유효 단어 인정

    room.currentWord = word;

    room.usedWords.push(word);

    room.count++;

    room.notice =
      player.name + ' : ' + word;

    nextTurn_(room);

    saveRoom_(found.row, room);

    return publicRoom_(room, token, '정답!');

  });

}


// 게임 상태 조회
function getRoom(code, token) {

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) {

      throw new Error(
        '게임방이 종료되었거나 존재하지 않습니다.'
      );

    }

    const room = found.room;

    authorize_(room, token);

    if (expire_(room)) {

      saveRoom_(found.row, room);

    }

    return publicRoom_(room, token);

  });

}


// 운영자가 게임방 종료
function closeRoom(code, token) {

  return locked_(() => {

    const found = findRoom_(code);

    if (!found) return true;

    if (found.room.hostToken !== token) {

      throw new Error(
        '운영자만 종료할 수 있습니다.'
      );

    }

    spreadsheet_()

      .getSheetByName('Rooms')

      .deleteRow(found.row);

    return true;

  });

}
