// ============================================================
// НАСТРОЙКИ
// ============================================================

const SHEET_NAME = 'Коробки';

// Колонки таблицы
const ID_COLUMN = 1;          // A - ID
const NAME_COLUMN = 2;       // B - Название
const CONTENT_COLUMN = 3;     // C - Вложение
const COMMENT_COLUMN = 4;     // D - Комментарий


// ============================================================
// РАЗРЕШЁННЫЕ ПОЛЬЗОВАТЕЛИ
// ============================================================

const ALLOWED_USERS = [
  '',
  ''
];


// ============================================================
// ВЕБ-ПРИЛОЖЕНИЕ
// ============================================================

function doGet(e) {

  const template =
    HtmlService.createTemplateFromFile('Index');

  template.boxId =
    e &&
    e.parameter &&
    e.parameter.id
      ? e.parameter.id
      : '';

  return template
    .evaluate()
    .setTitle('📦 Коробки')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );
}


// ============================================================
// ПРОВЕРКА ДОСТУПА
// ============================================================

function checkAccess() {

  const email =
    Session.getActiveUser()
      .getEmail()
      .trim()
      .toLowerCase();

  if (!email) {

    return {
      allowed: false,
      email: '',
      message:
        'Не удалось определить Google-аккаунт.'
    };

  }

  const allowed =
    ALLOWED_USERS
      .map(function(user) {
        return user.trim().toLowerCase();
      })
      .includes(email);

  return {

    allowed: allowed,

    email: email,

    message: allowed
      ? ''
      : 'Этот Google-аккаунт не имеет доступа.'
  };
}


// ============================================================
// ПОЛУЧЕНИЕ КОРОБКИ
// ============================================================

function getBox(id) {

  requireAccess();

  if (!id) {
    return null;
  }

  id =
    String(id)
      .trim()
      .toUpperCase();


  const sheet =
    getSheet();

  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return null;
  }


  const values =
    sheet
      .getRange(
        2,
        ID_COLUMN,
        lastRow - 1,
        4
      )
      .getDisplayValues();


  for (
    let i = 0;
    i < values.length;
    i++
  ) {

    const currentId =
      String(values[i][0])
        .trim()
        .toUpperCase();


    if (currentId === id) {

      return {

        id: currentId,

        name:
          values[i][1] || '',

        content:
          values[i][2] || '',

        comment:
          values[i][3] || '',

        row:
          i + 2

      };

    }

  }


  return null;
}


// ============================================================
// СОХРАНЕНИЕ
// ============================================================

function saveBox(
  id,
  name,
  content,
  comment
) {

  requireAccess();


  id =
    String(id)
      .trim()
      .toUpperCase();


  const box =
    getBox(id);


  if (!box) {

    throw new Error(
      'Коробка с ID "' +
      id +
      '" не найдена'
    );

  }


  const sheet =
    getSheet();


  sheet
    .getRange(
      box.row,
      NAME_COLUMN
    )
    .setValue(name);


  sheet
    .getRange(
      box.row,
      CONTENT_COLUMN
    )
    .setValue(content);


  sheet
    .getRange(
      box.row,
      COMMENT_COLUMN
    )
    .setValue(comment);


  return {
    success: true,
    id: id
  };
}


// ============================================================
// ПРОВЕРКА ПРАВ
// ============================================================

function requireAccess() {

  const result =
    checkAccess();


  if (!result.allowed) {

    throw new Error(
      'Доступ запрещён для аккаунта: ' +
      (
        result.email ||
        'неизвестный пользователь'
      )
    );

  }

}


// ============================================================
// ПОЛУЧЕНИЕ ЛИСТА
// ============================================================

function getSheet() {

  const spreadsheet =
    SpreadsheetApp
      .getActiveSpreadsheet();


  if (SHEET_NAME) {

    const sheet =
      spreadsheet
        .getSheetByName(
          SHEET_NAME
        );


    if (!sheet) {

      throw new Error(
        'Лист "' +
        SHEET_NAME +
        '" не найден'
      );

    }


    return sheet;
  }


  return spreadsheet
    .getSheets()[0];
}