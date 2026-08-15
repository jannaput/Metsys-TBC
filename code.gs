/**
 * CBT ENGINE MVP v1.0
 * Database: Google Spreadsheet
 * Frontend: Apps Script HTML Service
 *
 * Struktur sheet:
 *
 * SOAL
 * A   : Teks soal
 * B   : Gambar soal
 * C:G : Teks opsi A-E
 * H   : Poin
 * I:M : Gambar opsi A-E
 *
 * Catatan:
 * - Opsi asli A (kolom C / gambar kolom I) adalah jawaban benar.
 * - Opsi boleh berupa teks, gambar, atau keduanya.
 *
 * Konfigurasi:
 * O1: Judul
 * O2: Deskripsi
 * O3: Acak soal
 * O4: Acak opsi
 * O5: Durasi menit
 * O6: Tampilkan hasil
 *
 * AKUN
 * A: Nama Akun
 * B: Nama Peserta
 */

const CBT = Object.freeze({
  VERSION: '1.1.0',
  SHEETS: {
    QUESTIONS: 'SOAL',
    ACCOUNTS: 'AKUN',
    RESULTS: 'HASIL',
    LOGS: 'LOG'
  },
  SESSION_PREFIX: 'CBT_SESSION_',
  SESSION_SECONDS: 21600, // 6 jam
  DEFAULT_DURATION_MINUTES: 60
});

/**
 * Menampilkan aplikasi CBT.
 */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('CBT Online')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Jalankan satu kali dari editor Apps Script.
 * Menyimpan ID spreadsheet dan membuat header HASIL serta LOG.
 */
function setupProject() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error(
      'Spreadsheet tidak ditemukan. Pastikan Apps Script dibuka melalui menu Ekstensi pada Google Spreadsheet.'
    );
  }

  PropertiesService
    .getScriptProperties()
    .setProperty('SPREADSHEET_ID', spreadsheet.getId());

  validateRequiredSheets_(spreadsheet);
  prepareOutputSheets_(spreadsheet);

  return {
    success: true,
    message: 'Setup CBT Engine berhasil.',
    spreadsheetName: spreadsheet.getName(),
    spreadsheetId: spreadsheet.getId()
  };
}

/**
 * Mengambil informasi awal aplikasi.
 */
function getPublicConfig() {
  try {
    const config = getConfig_();

    return {
      success: true,
      config: {
        title: config.title,
        description: config.description,
        durationMinutes: config.durationMinutes
      }
    };
  } catch (error) {
    return errorResponse_(error);
  }
}

/**
 * Memvalidasi nama peserta dan membuat sesi ujian.
 *
 * @param {string} participantName Nama yang diketik peserta.
 * @return {Object}
 */
function loginParticipant(participantName) {
  try {
    const typedName = String(participantName || '').trim();

    if (!typedName) {
      throw new Error('Nama peserta wajib diisi.');
    }

    const account = findAccountByParticipantName_(typedName);

    if (!account) {
      return {
        success: false,
        message:
          'Nama tidak terdaftar. Silakan periksa kembali penulisan nama Anda.'
      };
    }

    const config = getConfig_();
    const questions = getQuestions_(config);

    if (!questions.length) {
      throw new Error('Belum ada soal yang dapat ditampilkan.');
    }

    const now = new Date();
    const sessionId = createSessionId_();

    const session = {
      sessionId: sessionId,
      username: account.username,
      participantName: account.participantName,
      startedAt: now.toISOString(),
      durationMinutes: config.durationMinutes,
      showResult: config.showResult,
      submitted: false,
      questions: questions
    };

    saveSession_(session);

    writeLog_({
      sessionId: sessionId,
      username: account.username,
      participantName: account.participantName,
      activity: 'LOGIN',
      description: 'Peserta berhasil masuk ke halaman ujian.'
    });

    return {
      success: true,
      message: 'Login berhasil.',
      exam: {
        version: CBT.VERSION,
        sessionId: sessionId,
        username: account.username,
        participantName: account.participantName,
        title: config.title,
        description: config.description,
        durationMinutes: config.durationMinutes,
        startedAt: session.startedAt,
        questions: questions.map(toPublicQuestion_)
      }
    };
  } catch (error) {
    return errorResponse_(error);
  }
}

/**
 * Mengirim dan menilai jawaban peserta.
 *
 * @param {Object} payload Data submit dari browser.
 * @return {Object}
 */
function submitExam(payload) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    if (!payload || typeof payload !== 'object') {
      throw new Error('Data pengiriman tidak valid.');
    }

    const sessionId = String(payload.sessionId || '').trim();

    if (!sessionId) {
      throw new Error('Session ID tidak ditemukan.');
    }

    const session = getSession_(sessionId);

    if (!session) {
      throw new Error(
        'Sesi ujian sudah berakhir atau tidak ditemukan. Hubungi pengawas.'
      );
    }

    if (session.submitted) {
      return {
        success: false,
        message: 'Jawaban pada sesi ini sudah pernah dikirim.'
      };
    }

    const answers =
      payload.answers && typeof payload.answers === 'object'
        ? payload.answers
        : {};

    const finishedAt = new Date();
    const startedAt = new Date(session.startedAt);

    const elapsedSeconds = Math.max(
      0,
      Math.floor((finishedAt.getTime() - startedAt.getTime()) / 1000)
    );

    const result = calculateResult_(session.questions, answers);

    const record = {
      timestamp: new Date(),
      sessionId: session.sessionId,
      username: session.username,
      participantName: session.participantName,
      correct: result.correct,
      incorrect: result.incorrect,
      unanswered: result.unanswered,
      score: result.score,
      maximumScore: result.maximumScore,
      grade: result.grade,
      startedAt: startedAt,
      finishedAt: finishedAt,
      duration: formatDuration_(elapsedSeconds),
      answerDetail: JSON.stringify(result.details)
    };

    writeResult_(record);

    writeLog_({
      sessionId: session.sessionId,
      username: session.username,
      participantName: session.participantName,
      activity: 'SUBMIT',
      description:
        'Benar: ' +
        result.correct +
        ', Salah: ' +
        result.incorrect +
        ', Kosong: ' +
        result.unanswered +
        ', Nilai: ' +
        result.grade
    });

    session.submitted = true;
    session.finishedAt = finishedAt.toISOString();
    saveSession_(session);

    return {
      success: true,
      message: 'Jawaban berhasil dikirim.',
      showResult: Boolean(session.showResult),
      result: {
        participantName: session.participantName,
        correct: result.correct,
        incorrect: result.incorrect,
        unanswered: result.unanswered,
        score: result.score,
        maximumScore: result.maximumScore,
        grade: result.grade,
        duration: formatDuration_(elapsedSeconds)
      }
    };
  } catch (error) {
    return errorResponse_(error);
  } finally {
    try {
      lock.releaseLock();
    } catch (ignored) {
      // Lock belum sempat diperoleh.
    }
  }
}

/**
 * Membuka spreadsheet database.
 */
function getDatabase_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SPREADSHEET_ID');

  if (!id) {
    throw new Error(
      'Project belum disiapkan. Jalankan fungsi setupProject terlebih dahulu.'
    );
  }

  return SpreadsheetApp.openById(id);
}

/**
 * Memastikan sheet wajib tersedia.
 */
function validateRequiredSheets_(spreadsheet) {
  const required = [
    CBT.SHEETS.QUESTIONS,
    CBT.SHEETS.ACCOUNTS,
    CBT.SHEETS.RESULTS,
    CBT.SHEETS.LOGS
  ];

  const missing = required.filter(function (name) {
    return !spreadsheet.getSheetByName(name);
  });

  if (missing.length) {
    throw new Error(
      'Sheet berikut belum ditemukan: ' + missing.join(', ') + '.'
    );
  }
}

/**
 * Membuat header sheet hasil dan log.
 */
function prepareOutputSheets_(spreadsheet) {
  const resultSheet = spreadsheet.getSheetByName(CBT.SHEETS.RESULTS);
  const logSheet = spreadsheet.getSheetByName(CBT.SHEETS.LOGS);

  const resultHeaders = [
    'TIMESTAMP',
    'SESSION_ID',
    'NAMA_AKUN',
    'NAMA_PESERTA',
    'BENAR',
    'SALAH',
    'KOSONG',
    'SKOR',
    'SKOR_MAKSIMAL',
    'NILAI',
    'WAKTU_MULAI',
    'WAKTU_SELESAI',
    'DURASI',
    'DETAIL_JAWABAN'
  ];

  const logHeaders = [
    'TIMESTAMP',
    'SESSION_ID',
    'NAMA_AKUN',
    'NAMA_PESERTA',
    'AKTIVITAS',
    'KETERANGAN'
  ];

  ensureHeaders_(resultSheet, resultHeaders);
  ensureHeaders_(logSheet, logHeaders);
}

/**
 * Menulis header apabila baris pertama kosong atau berbeda.
 */
function ensureHeaders_(sheet, headers) {
  const current = sheet
    .getRange(1, 1, 1, headers.length)
    .getDisplayValues()[0];

  const isEmpty = current.every(function (value) {
    return !String(value).trim();
  });

  const isSame = headers.every(function (header, index) {
    return normalizeText_(current[index]) === normalizeText_(header);
  });

  if (isEmpty || !isSame) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
}

/**
 * Membaca konfigurasi dari O1:O6.
 */
function getConfig_() {
  const spreadsheet = getDatabase_();
  const sheet = spreadsheet.getSheetByName(CBT.SHEETS.QUESTIONS);

  if (!sheet) {
    throw new Error('Sheet SOAL tidak ditemukan.');
  }

  const values = sheet.getRange('O1:O6').getDisplayValues().flat();

  const duration = parsePositiveNumber_(
    values[4],
    CBT.DEFAULT_DURATION_MINUTES
  );

  return {
    title: String(values[0] || 'CBT Online').trim(),
    description: String(
      values[1] || 'Kerjakan seluruh soal dengan teliti.'
    ).trim(),
    shuffleQuestions: parseBoolean_(values[2], false),
    shuffleOptions: parseBoolean_(values[3], false),
    durationMinutes: duration,
    showResult: parseBoolean_(values[5], true)
  };
}
/**
 * Mencari akun berdasarkan nama peserta di kolom B.
 */
function findAccountByParticipantName_(participantName) {
  const spreadsheet = getDatabase_();
  const sheet = spreadsheet.getSheetByName(CBT.SHEETS.ACCOUNTS);

  if (!sheet) {
    throw new Error('Sheet AKUN tidak ditemukan.');
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    throw new Error('Data peserta pada sheet AKUN masih kosong.');
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
  const target = normalizeText_(participantName);

  for (let i = 0; i < rows.length; i += 1) {
    const username = String(rows[i][0] || '').trim();
    const registeredName = String(rows[i][1] || '').trim();

    if (
      username &&
      registeredName &&
      normalizeText_(registeredName) === target
    ) {
      return {
        username: username,
        participantName: registeredName
      };
    }
  }

  return null;
}

/**
 * Membaca soal dan gambar opsi.
 *
 * Struktur:
 * A  : Soal
 * B  : Gambar soal
 * C:G: Teks opsi A-E
 * H  : Poin
 * I:M: Gambar opsi A-E
 */
function getQuestions_(config) {
  const spreadsheet = getDatabase_();
  const sheet = spreadsheet.getSheetByName(CBT.SHEETS.QUESTIONS);

  if (!sheet) {
    throw new Error('Sheet SOAL tidak ditemukan.');
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  // Membaca kolom A sampai M.
  const rows = sheet
    .getRange(2, 1, lastRow - 1, 13)
    .getDisplayValues();

  const questions = [];
  const optionLetters = ['A', 'B', 'C', 'D', 'E'];

  rows.forEach(function (row, index) {
    const sheetRow = index + 2;
    const questionText = String(row[0] || '').trim();
    const questionImageUrl = normalizeImageUrl_(row[1]);

    // Soal boleh berupa teks, gambar, atau keduanya.
    // Baris dilewati hanya jika teks dan gambar soal sama-sama kosong.
    if (!questionText && !questionImageUrl) {
      return;
    }

    // Teks opsi berasal dari C:G.
    const optionTexts = row.slice(2, 7);

    // Gambar opsi berasal dari I:M.
    const optionImages = row.slice(8, 13);

    const options = [];

    optionLetters.forEach(function (letter, optionIndex) {
      const text = String(optionTexts[optionIndex] || '').trim();
      const imageUrl = normalizeImageUrl_(
        optionImages[optionIndex]
      );

      // Opsi tetap dianggap tersedia jika memiliki teks
      // atau memiliki gambar.
      if (!text && !imageUrl) {
        return;
      }

      options.push({
        id: letter,
        text: text,
        imageUrl: imageUrl
      });
    });

    // Opsi A adalah jawaban benar.
    const correctOptionExists = options.some(function (option) {
      return option.id === 'A';
    });

    if (!correctOptionExists) {
      throw new Error(
        'Jawaban benar atau opsi A pada baris ' +
          sheetRow +
          ' masih kosong. Isi teks opsi A atau gambar opsi A.'
      );
    }

    if (options.length < 2) {
      throw new Error(
        'Soal pada baris ' +
          sheetRow +
          ' harus memiliki minimal dua opsi.'
      );
    }

    const point = parsePositiveNumber_(row[7], 1);
    const preparedOptions = options.slice();

    if (config.shuffleOptions) {
      shuffleArray_(preparedOptions);
    }

    questions.push({
      id: 'Q' + sheetRow,
      sourceRow: sheetRow,
      text: questionText,
      imageUrl: questionImageUrl,
      options: preparedOptions,

      // Jawaban benar selalu opsi asli A,
      // bukan pilihan pertama setelah diacak.
      correctOptionId: 'A',
      point: point
    });
  });

  if (config.shuffleQuestions) {
    shuffleArray_(questions);
  }

  return questions;
}
/**
 * Menghapus informasi jawaban benar sebelum dikirim ke browser.
 */
function toPublicQuestion_(question) {
  return {
    id: question.id,
    text: question.text,
    imageUrl: question.imageUrl,
    point: question.point,
    options: question.options.map(function (option) {
      return {
        id: option.id,
        text: option.text,
        imageUrl: option.imageUrl
      };
    })
  };
}

/**
 * Menghitung hasil berdasarkan ID opsi asli.
 */
function calculateResult_(questions, answers) {
  let correct = 0;
  let incorrect = 0;
  let unanswered = 0;
  let score = 0;
  let maximumScore = 0;

  const details = questions.map(function (question, index) {
    const selectedOptionId = String(
      answers[question.id] || ''
    ).trim();

    const isAnswered = Boolean(selectedOptionId);

    const isCorrect =
      isAnswered &&
      selectedOptionId === question.correctOptionId;

    const point = Number(question.point) || 0;

    maximumScore += point;

    if (!isAnswered) {
      unanswered += 1;
    } else if (isCorrect) {
      correct += 1;
      score += point;
    } else {
      incorrect += 1;
    }

    const selectedOption = question.options.find(function (option) {
      return option.id === selectedOptionId;
    });

    const correctOption = question.options.find(function (option) {
      return option.id === question.correctOptionId;
    });

    return {
      number: index + 1,
      questionId: question.id,
      sourceRow: question.sourceRow,

      selectedOptionId: selectedOptionId,
      selectedAnswer:
        selectedOption && selectedOption.text
          ? selectedOption.text
          : selectedOptionId,

      correctOptionId: question.correctOptionId,
      correctAnswer:
        correctOption && correctOption.text
          ? correctOption.text
          : question.correctOptionId,

      correct: isCorrect,
      pointEarned: isCorrect ? point : 0,
      maximumPoint: point
    };
  });

  const grade =
    maximumScore > 0
      ? Math.round((score / maximumScore) * 10000) / 100
      : 0;

  return {
    correct: correct,
    incorrect: incorrect,
    unanswered: unanswered,
    score: score,
    maximumScore: maximumScore,
    grade: grade,
    details: details
  };
}
/**
 * Menulis hasil ujian.
 */
function writeResult_(record) {
  const spreadsheet = getDatabase_();
  const sheet = spreadsheet.getSheetByName(CBT.SHEETS.RESULTS);

  if (!sheet) {
    throw new Error('Sheet HASIL tidak ditemukan.');
  }

  sheet.appendRow([
    record.timestamp,
    record.sessionId,
    record.username,
    record.participantName,
    record.correct,
    record.incorrect,
    record.unanswered,
    record.score,
    record.maximumScore,
    record.grade,
    record.startedAt,
    record.finishedAt,
    record.duration,
    record.answerDetail
  ]);
}

/**
 * Menulis log.
 */
function writeLog_(data) {
  const spreadsheet = getDatabase_();
  const sheet = spreadsheet.getSheetByName(CBT.SHEETS.LOGS);

  if (!sheet) {
    throw new Error('Sheet LOG tidak ditemukan.');
  }

  sheet.appendRow([
    new Date(),
    data.sessionId || '',
    data.username || '',
    data.participantName || '',
    data.activity || '',
    data.description || ''
  ]);
}

/**
 * Membuat ID sesi.
 */
function createSessionId_() {
  const timezone = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const datePart = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyyMMdd-HHmmss'
  );

  const randomPart = Utilities
    .getUuid()
    .replace(/-/g, '')
    .substring(0, 8)
    .toUpperCase();

  return datePart + '-' + randomPart;
}

/**
 * Menyimpan sesi ke cache.
 */
function saveSession_(session) {
  const key = CBT.SESSION_PREFIX + session.sessionId;
  const serialized = JSON.stringify(session);

  CacheService
    .getScriptCache()
    .put(key, serialized, CBT.SESSION_SECONDS);
}

/**
 * Membaca sesi dari cache.
 */
function getSession_(sessionId) {
  const key = CBT.SESSION_PREFIX + sessionId;
  const serialized = CacheService.getScriptCache().get(key);

  return serialized ? JSON.parse(serialized) : null;
}

/**
 * Mengacak array dengan Fisher-Yates.
 */
function shuffleArray_(array) {
  for (let i = array.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    const temp = array[i];
    array[i] = array[j];
    array[j] = temp;
  }

  return array;
}

/**
 * Membersihkan teks untuk pencocokan nama.
 */
function normalizeText_(value) {
  return String(value || '')
    .normalize('NFKC')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

/**
 * Mengubah berbagai nilai TRUE/FALSE menjadi boolean.
 */
function parseBoolean_(value, fallback) {
  const normalized = normalizeText_(value);

  if (['true', '1', 'yes', 'ya', 'iya'].indexOf(normalized) >= 0) {
    return true;
  }

  if (['false', '0', 'no', 'tidak'].indexOf(normalized) >= 0) {
    return false;
  }

  return Boolean(fallback);
}

/**
 * Mengubah nilai menjadi angka positif.
 */
function parsePositiveNumber_(value, fallback) {
  const normalized = String(value || '')
    .trim()
    .replace(',', '.');

  const number = Number(normalized);

  return Number.isFinite(number) && number > 0 ? number : fallback;
}

/**
 * Menyimpan link gambar asli.
 * Konversi gambar dilakukan melalui getQuestionImage().
 */
function normalizeImageUrl_(value) {
  return String(value || '').trim();
}
/**
 * Format durasi HH:MM:SS.
 */
function formatDuration_(totalSeconds) {
  const seconds = Math.max(0, Number(totalSeconds) || 0);
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor((seconds % 3600) / 60);
  const remainingSeconds = seconds % 60;

  return [
    String(hours).padStart(2, '0'),
    String(minutes).padStart(2, '0'),
    String(remainingSeconds).padStart(2, '0')
  ].join(':');
}

/**
 * Format respons error yang aman untuk browser.
 */
function errorResponse_(error) {
  console.error(error);

  return {
    success: false,
    message:
      error && error.message
        ? String(error.message)
        : 'Terjadi kesalahan pada sistem.'
  };
}
/**
 * Mengambil gambar Google Drive dan mengubahnya menjadi data URL.
 * Fungsi ini dipanggil dari Index.html.
 *
 * @param {string} imageUrl Link Google Drive atau URL gambar biasa.
 * @return {Object}
 */
function getQuestionImage(imageUrl) {
  try {
    const url = String(imageUrl || '').trim();

    if (!url) {
      return {
        success: false,
        message: 'Link gambar kosong.'
      };
    }

    const fileId = extractDriveFileId_(url);

    // Jika bukan link Google Drive, kembalikan URL biasa.
    if (!fileId) {
      return {
        success: true,
        imageData: url
      };
    }

    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const mimeType = blob.getContentType();

    if (!mimeType || mimeType.indexOf('image/') !== 0) {
      throw new Error(
        'File Drive bukan format gambar: ' + file.getName()
      );
    }

    const base64 = Utilities.base64Encode(blob.getBytes());

    return {
      success: true,
      imageData:
        'data:' + mimeType + ';base64,' + base64
    };
  } catch (error) {
    console.error(error);

    return {
      success: false,
      message:
        error && error.message
          ? error.message
          : 'Gambar tidak dapat dimuat.'
    };
  }
}

/**
 * Mengambil file ID dari berbagai format link Google Drive.
 */
function extractDriveFileId_(url) {
  const patterns = [
    /\/file\/d\/([a-zA-Z0-9_-]+)/,
    /\/d\/([a-zA-Z0-9_-]+)/,
    /[?&]id=([a-zA-Z0-9_-]+)/
  ];

  for (let i = 0; i < patterns.length; i += 1) {
    const match = String(url || '').match(patterns[i]);

    if (match && match[1]) {
      return match[1];
    }
  }

  return '';
}
