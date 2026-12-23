function checkSebPayments() {
 // const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

console.log("Проверяю почту пользователя: " + Session.getActiveUser().getEmail()); // Russian client - Russian info :)

// укажите свои данные:
const ss = SpreadsheetApp.openById("LONG SPREASHEET NUMBER PASTE HERE"); // paste here the name of the sheet you want to open and make changes to
const sheet = ss.getSheetByName("Sheet1"); // например, "Лист1" или "Платежи"


  // 1. Уточненный фильтр (ищем RDSтолько непрочитанные уведомления о зачислении)
  const query = 'from:sender@example.com "Incoming payment" is:unread'; // that is my e-mail, so it is fine
  const threads = GmailApp.search(query);

  if (threads.length === 0) {
    console.log("Новых платежей не найдено.");
    return;
  }

  threads.forEach(thread => {
    const messages = thread.getMessages();
    messages.forEach(msg => {
      const body = msg.getPlainBody();
      
      // 2. Ищем имя плательщика (регулярное выражение)
      // Ищет текст после слова 'Payer:' до конца строки
      const match = body.match(/Payer:\s*(.*)/); 
      const payerName = match ? match[1].trim() : null;

      if (payerName) {
        console.log("Найден платеж от: " + payerName);
        updateSheetStatus(sheet, payerName);
        msg.markRead(); // Помечаем как прочитанное ТОЛЬКО если нашли имя
      }
    });
  });
}

function updateSheetStatus(sheet, nameFromEmail) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0]; // Берем самую первую строку (заголовки)
  
  // 1. Укажите здесь названия ваших колонок точно как в таблице
  const nameColumnName = "Name"; // Откуда БРАТЬ имя для сравнения
  const statusColumnName = "Статус оплаты";    // Куда ПИСАТЬ "Оплачено"

  // 2. Скрипт сам находит номера этих колонок
  const nameColIdx = headers.indexOf(nameColumnName);
  const statusColIdx = headers.indexOf(statusColumnName);

  // Проверка: если колонки не найдены — пишем ошибку в лог
  if (nameColIdx === -1 || statusColIdx === -1) {
    console.log("Ошибка: Проверьте названия колонок в коде и в таблице!");
    return;
  }

  let found = false;
  // Перебираем строки, начиная со второй (индекс 1)
  for (let i = 1; i < data.length; i++) {
    const nameInSheet = data[i][nameColIdx].toString().trim();
    
    // Сравниваем имя из таблицы с именем из письма (без учета регистра)
    if (nameInSheet.toLowerCase() === nameFromEmail.toLowerCase()) {
      const row = i + 1; // Номер строки в Google Таблице
      const col = statusColIdx + 1; // Номер колонки в Google Таблице
      
      sheet.getRange(row, col)
           .setValue("Оплачено")
           .setBackground("#ccff00"); // Салатовый
           
      console.log("Успех! Обновлена строка: " + row + "  колонка:  " + statusColumnName);
      found = true;
      break; 
    }
  }
  
  if (!found) {
    console.log("Клиент '" + nameFromEmail + "' не найден в колонке '" + nameColumnName + "'");
  }
}

/* function updateSheetStatus(sheet, name) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0]; // Берем первую строку (заголовки)
  
  // 1. Ищем номер колонки по названию "Статус"
  const statusColumnIndex = headers.indexOf("Статус оплаты") + 1; 
  
  if (statusColumnIndex === 0) {
    console.log("Ошибка: Колонка с названием 'Статус оплаты' не найдена!");
    return;
  }

  let found = false;
  for (let i = 1; i < data.length; i++) { // Начинаем со второй строки (i=1)
    if (data[i][0].toString().toLowerCase() === name.toLowerCase()) { 
      const row = i + 1;
      
      // 2. Используем найденный номер колонки вместо цифры 2
      sheet.getRange(row, statusColumnIndex)
           .setValue("Оплачено")
           .setBackground("#ccff00");
           
      console.log("Статус обновлен для:   " + name + "Статус обновлен в колонке №" + nameColumnName );
      found = true;
      break; 
    }
  }
  if (!found) console.log(" " + name + " не найдено в таблице.");
}*/

/* function updateSheetStatus(sheet, name) {
  const data = sheet.getDataRange().getValues();
  let found = false;

  for (let i = 0; i < data.length; i++) {
    // Проверяем совпадение имени в первом столбце (А)
    if (data[i][0].toString().toLowerCase() === name.toLowerCase()) {
      const row = i + 1;
      sheet.getRange(row, 2).setValue("Оплачено").setBackground("#ccff00");
      console.log("Статус обновлен для: " + name);
      found = true;
      break; 
    }
  }
  if (!found) console.log(" " + name + " не найдено в таблице.");
}*/
