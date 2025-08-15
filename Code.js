// Code.gs - カルタゲームのサーバーサイドロジック

// --- 設定項目 ---
// ステップ1で準備したIDをここに設定してください
const SHEET_NAME = 'カルタデータ'; // カルタデータを保存するシート名
const IMAGE_FOLDER_NAME = 'カルタ画像'; // 画像を保存するフォルダ名
// --- 設定はここまで ---

// プロパティキーを定数として定義し、保守性を向上させます
const PROP_KEYS = {
  CURRENT_YOMI: 'currentYomi',
  CURRENT_ANSWER: 'currentAnswer',
  GAME_ACTIVE: 'gameActive',
  IMAGE_FOLDER_ID: 'imageFolderId', // 画像フォルダIDを保存するキー
  USED_CARD_IDS: 'usedCardIds', // 使用済みのカードIDを記録するキー
  ALL_CARDS_CACHE: 'allCardsCache' // 全カードデータをキャッシュするキー
};

// ウェブアプリのメイン関数
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('カルタゲーム')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// HTMLファイルのインクルード用
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// データシートを取得または作成する
function getOrCreateSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);

  if (!sheet) {
    // シートが存在しない場合は作成する
    sheet = spreadsheet.insertSheet(SHEET_NAME);
    // ヘッダー行を設定する
    sheet.getRange('A1:C1').setValues([['yomi', 'tori', 'imageId']]);
    // ヘッダー行を固定して見やすくする
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// カルタデータの定義
function getKarutaData() {
  try {
    const sheet = getOrCreateSheet();
    // ヘッダー行しかない場合はデータがないと判断
    if (sheet.getLastRow() <= 1) {
      throw new Error('スプレッドシートにカルタのデータがありません。');
    }
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();

    // 空の行をフィルタリング
    const validData = data.filter(row => row[0] && row[1] && row[2]);
    
    if (validData.length === 0) {
      throw new Error('スプレッドシートに有効なカルタのデータがありません。');
    }

    const mappedData = validData.map(row => {
      const yomi = row[0];
      const tori = row[1];
      const imageId = row[2];
      return {
        yomi: yomi,
        tori: tori,
        imageId: imageId,
        // 直接埋め込みに適したサムネイルURL形式に変更します。
        // sz=w400 は画像の幅を400pxに指定しており、カードの表示品質を保ちます。
        toriImageUrl: `https://drive.google.com/thumbnail?id=${imageId}&sz=w400`
      };
    });

    // imageIdに基づいて重複を除去し、データ不整合による早期ゲーム終了バグを防ぐ
    const uniqueCards = Array.from(new Map(mappedData.filter(card => card.imageId).map(card => [card.imageId, card])).values());

    if (uniqueCards.length === 0) {
      throw new Error('スプレッドシートに有効なカルタのデータがありません。');
    }

    return uniqueCards;
  } catch (e) {
    Logger.log(e);
    throw new Error('スプレッドシートからデータを読み込めませんでした。IDやシート名を確認してください。');
  }
}

// 画像を保存するフォルダを取得または作成する
function getOrCreateImageFolder() {
  const properties = PropertiesService.getScriptProperties();
  let folderId = properties.getProperty(PROP_KEYS.IMAGE_FOLDER_ID);

  // 1. IDが保存されていれば、そのフォルダが有効か検証する
  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      // フォルダがゴミ箱になく、有効な場合にのみ返す
      if (folder && !folder.isTrashed()) {
        return folder;
      }
      // フォルダがゴミ箱にあるか、無効な場合は、IDをクリアして次に進む
      properties.deleteProperty(PROP_KEYS.IMAGE_FOLDER_ID);
      folderId = null; // 後続の処理のためにローカル変数もクリア
    } catch (e) {
      // IDでフォルダが見つからない場合（完全に削除されたなど）
      properties.deleteProperty(PROP_KEYS.IMAGE_FOLDER_ID);
      folderId = null; // 後続の処理のためにローカル変数もクリア
    }
  }

  // 2. IDがない、または無効な場合（folderIdがnull）、フォルダを探すか作成する
  const spreadsheetFile = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  // スプレッドシートが格納されている親フォルダを取得（なければマイドライブのルート）
  const parentFolders = spreadsheetFile.getParents();  
  const parentFolder = parentFolders.hasNext() ? parentFolders.next() : DriveApp.getRootFolder();

  const subFolders = parentFolder.getFoldersByName(IMAGE_FOLDER_NAME);
  
  let imageFolder;
  if (subFolders.hasNext()) {
    // フォルダが既にあればそれを使う
    imageFolder = subFolders.next();
  } else {
    // なければ作成し、公開設定にする
    imageFolder = parentFolder.createFolder(IMAGE_FOLDER_NAME);
    imageFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }

  // 3. 見つけた、または作成したフォルダのIDを保存して次回に備える
  properties.setProperty(PROP_KEYS.IMAGE_FOLDER_ID, imageFolder.getId());
  return imageFolder;
}

/**
 * 配列の要素をランダムにシャッフルします（Fisher-Yatesアルゴリズム）。
 * @param {Array} array シャッフルする配列。
 * @returns {Array} シャッフルされた配列。
 */
function shuffleArray(array) {
  for (let i = array.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [array[i], array[j]] = [array[j], array[i]]; // ES6の分割代入を使った要素の交換
  }
  return array;
}

/**
 * 表示用の取り札を選択する
 * @param {Array} cardPool - 表示候補となるカードの配列
 * @param {Object} currentCard - 正解のカードオブジェクト
 * @returns {Array} 表示するカードの配列（クライアント送信用に整形済み）
 */
function selectDisplayCards(cardPool, currentCard) {
  // 画面サイズに応じて表示枚数を調整可能にする
  const MAX_DISPLAY_CARDS = 8;

  // 正解以外のカードのリストを作成
  const otherCards = cardPool.filter(card => card.imageId !== currentCard.imageId);
  shuffleArray(otherCards);

  let displayCards;
  // 表示するカードの総数が上限以下になるように調整
  const displayCount = Math.min(cardPool.length, MAX_DISPLAY_CARDS);

  if (displayCount > 1) {
    // ダミーとして表示するカードの枚数を計算
    const numberOfDummies = displayCount - 1;
    const dummyCards = otherCards.slice(0, numberOfDummies);
    displayCards = [currentCard, ...dummyCards];
  } else {
    // カードが1枚しかない場合は、そのカードだけを表示
    displayCards = [currentCard];
  }

  shuffleArray(displayCards);

  return displayCards.map(card => ({ text: card.tori, imageId: card.imageId, imageUrl: card.toriImageUrl }));
}

// 新しいゲームを開始
function startNewGame() {
  const userProperties = PropertiesService.getUserProperties();
  let allCards;

  // 1. CacheServiceからカードデータを読み込もうと試みる
  const cache = CacheService.getUserCache();
  const cachedCardsStr = cache.get(PROP_KEYS.ALL_CARDS_CACHE);
  if (cachedCardsStr) {
    try {
      allCards = JSON.parse(cachedCardsStr);
    } catch (e) {
      // パースに失敗した場合は安全のためにキャッシュを無効化
      allCards = null;
    }
  }

  // 2. キャッシュがない、または無効な場合はスプレッドシートから読み込む
  if (!allCards || allCards.length === 0) {
    try {
      allCards = getKarutaData();
      // 読み込んだデータをキャッシュに保存する（有効期限6時間）
      cache.put(PROP_KEYS.ALL_CARDS_CACHE, JSON.stringify(allCards), 21600)
    } catch (e) {
      // スプレッドシートが空の場合、クライアントに特定の情報を返す
      return { success: false, noCards: true, message: e.message };
    }
  }

  // 使用済みの札リストを取得
  const usedCardIdsStr = userProperties.getProperty(PROP_KEYS.USED_CARD_IDS) || '[]';
  let usedCardIds;
  try {
    usedCardIds = JSON.parse(usedCardIdsStr);
  } catch (e) {
    // パースに失敗した場合は、リストを安全にリセットする
    usedCardIds = [];
  }
  
  // 未使用の札をフィルタリング
  const availableCards = allCards.filter(card => !usedCardIds.includes(card.imageId));

  // 全ての札を使い切ったらゲーム終了
  if (availableCards.length === 0) {
    resetGame(); // ゲーム状態をリセット
    return { success: true, gameOver: true };
  }

  const randomIndex = Math.floor(Math.random() * availableCards.length);
  const currentCard = availableCards[randomIndex];
  
  // 使用済みリストに新しい札を追加
  usedCardIds.push(currentCard.imageId);

  // 新しい問題とゲームの状態を保存
  userProperties.setProperties({
    [PROP_KEYS.CURRENT_YOMI]: currentCard.yomi,
    [PROP_KEYS.CURRENT_ANSWER]: currentCard.tori,
    [PROP_KEYS.GAME_ACTIVE]: 'true',
    [PROP_KEYS.USED_CARD_IDS]: JSON.stringify(usedCardIds)
  });
  
  // 表示用の取り札を選択
  const toriCards = selectDisplayCards(availableCards, currentCard);

  return {
    success: true,
    yomi: currentCard.yomi,
    answer: currentCard.tori,
    toriCards: toriCards
  };
}

// ゲームリセット
function resetGame() {
  PropertiesService.getUserProperties().deleteAllProperties();
  return { success: true, message: 'ゲームをリセットしました' };
}

// 新しいカルタを登録する
function registerNewKaruta(data) {
  try {
    const { yomi, tori, file } = data;
    
    // 入力値の検証
    if (!yomi || !tori || !file || !file.base64) {
      throw new Error('必要な情報が不足しています。');
    }

    // Base64データをデコードしてBlobを作成
    const decoded = Utilities.base64Decode(file.base64);
    const blob = Utilities.newBlob(decoded, file.mimeType, `${Date.now()}_${yomi}.png`);

    // Google Driveに画像を保存
    const imageFolder = getOrCreateImageFolder();
    const savedFile = imageFolder.createFile(blob);
    // ファイルの共有設定を設定
    savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const imageId = savedFile.getId();

    // スプレッドシートに情報を書き込む
    const sheet = getOrCreateSheet();
    sheet.appendRow([yomi, tori, imageId]);

    // キャッシュをクリアして最新のデータを反映させる
    const cache = CacheService.getUserCache();
    cache.remove(PROP_KEYS.ALL_CARDS_CACHE);
    
    // 登録成功後、そのカードでゲームを開始する準備をする
    // まず、以前のゲーム状態を完全にリセットする
    const userProperties = PropertiesService.getUserProperties();
    userProperties.deleteAllProperties();

    // 現在のすべてのカルタデータを取得 (これが新しいゲームのプレイ対象)
    const allKarutaData = getKarutaData();
    // 新しく登録したカードを最初の問題として設定する
    const currentCard = allKarutaData.find(card => card.imageId === imageId);

    // 登録したカードが見つからないという異常事態に備える
    if (!currentCard) {
      throw new Error('登録したカードがデータシートに見つかりませんでした。処理を中断します。');
    }

    // 使用済みリストに最初の札を追加
    const usedCardIds = [currentCard.imageId];

    // 新しい問題とゲームの状態を保存
    userProperties.setProperties({
      [PROP_KEYS.CURRENT_YOMI]: currentCard.yomi,
      [PROP_KEYS.CURRENT_ANSWER]: currentCard.tori,
      [PROP_KEYS.GAME_ACTIVE]: 'true',
      [PROP_KEYS.USED_CARD_IDS]: JSON.stringify(usedCardIds)
    });

    // 表示用の取り札を選択 (プレイ対象は全カード)
    const toriCards = selectDisplayCards(allKarutaData, currentCard);

    return {
      success: true,
      message: '新しいカルタを登録し、ゲームを開始します！',
      newGameData: {
        success: true,
        yomi: currentCard.yomi,
        answer: currentCard.tori,
        toriCards: toriCards,
      }
    };
  } catch (e) {
    Logger.log(e);
    return { success: false, message: `登録中にエラーが発生しました: ${e.message}` };
  }
}

// パスワードを検証する
function verifyPassword(password) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    // 一番左のシートを取得
    const passwordSheet = spreadsheet.getSheets()[0];
    // B1セルの値を取得し、文字列に変換して比較
    const correctPassword = passwordSheet.getRange('B1').getValue().toString();
    return password === correctPassword;
  } catch (e) {
    // エラーが発生した場合（シートが存在しない、値が空など）は、
    // 安全のために常に認証失敗とする
    Logger.log(`パスワードの読み取りに失敗しました: ${e.message}`);
    return false;
  }
}