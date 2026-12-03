from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
import hashlib
ref=Path(r'C:/Users/Bugae/iCloudDrive/Документы Word/ТП/Лабораторная_работа_3_Парковка.docx')
d=Document(ref); samples={k:deepcopy(d.paragraphs[i]._p) for k,i in [('body',27),('h1',29),('h2',35),('code',38)]}
for i,text in [(8,'Лабораторная работа №4'),(9,'Тема: «Интерфейс»')]:
 p=d.paragraphs[i]; p.runs[0].text=text
 for r in p.runs[1:]: r.text=''
body=d._element.body
for el in list(body)[26:]:
 if el.tag!=qn('w:sectPr'): body.remove(el)
def add(text,kind='body',page=False):
 el=deepcopy(samples[kind]); p=Paragraph(el,d._body)
 rp=deepcopy(p.runs[0]._r.rPr) if p.runs and p.runs[0]._r.rPr is not None else None
 for x in list(el):
  if x.tag!=qn('w:pPr'): el.remove(x)
 for x in list(el.pPr):
  if x.tag in [qn('w:pageBreakBefore')]: el.pPr.remove(x)
 r=p.add_run(text)
 if rp is not None: r._r.insert(0,rp)
 p.paragraph_format.page_break_before=page and text.startswith("1. Описание")
 p.paragraph_format.keep_with_next=kind.startswith('h')
 if kind=='code':
  p.paragraph_format.first_line_indent=Pt(0); p.alignment=WD_ALIGN_PARAGRAPH.LEFT
 if kind=='h1': r.font.size=Pt(20); r.bold=True
 if kind=='h2': r.font.size=Pt(18); r.bold=True
 body.insert(len(body)-1,el)
 return p
def code(s):
 lines=s.strip('\n').split('\n')
 for i,line in enumerate(lines):
  p=add(line,'code'); p.paragraph_format.keep_with_next=i<len(lines)-1
add('1. Описание технического задания','h1',True)
add('Тема работы: интерфейс приложения CarSpot. Цель работы: изучить назначение виджетов PyQt5 и способы построения графического интерфейса, связать элементы управления с операциями создания, чтения, изменения и удаления данных.')
add('Индивидуальный проект «Парковка автомобилей CarSpot» предназначен для работы оператора парковки. Необходимо обеспечить просмотр мест, поиск и фильтрацию, добавление и редактирование места, удаление после подтверждения и вывод ошибок. Данные сохраняются в MongoDB.')
add('В CarSpot применяется стек React и TypeScript, Tauri 2 и Rust. Поэтому практическая часть выполнена на технологиях проекта, а вопросы о PyQt5 рассмотрены отдельно. React формирует интерфейс, Tauri передаёт команды, Rust проверяет данные и выполняет операции MongoDB.')
add('2. Ответы на контрольные вопросы','h1')
add('1. Назначение QTableView, QLineEdit, QComboBox и QMessageBox','h2')
add('QTableView отображает данные в виде таблицы по архитектуре «модель — представление». Источник подключается методом setModel(); таблица поддерживает выбор строк и столбцов. Для списка парковочных мест модель могла бы содержать номер, тип транспорта, состояние и госномер.')
add('QLineEdit предназначен для ввода одной строки. Методы text() и setText() позволяют прочитать и установить значение, setPlaceholderText() задаёт подсказку, setMaxLength() ограничивает длину. В парковочной системе такое поле используется для номера места и поиска.')
add('QComboBox предоставляет выпадающий список: addItems() добавляет варианты, currentText() возвращает выбранный текст, currentData() — связанные данные. Он подходит для выбора типа транспорта и состояния места.')
add('QMessageBox показывает информационные сообщения, предупреждения, ошибки и вопросы. Методы information(), warning(), critical() и question() позволяют сообщить результат операции или запросить подтверждение удаления.')
add('2. Как изменить стиль оформления кнопок и окна','h2',True)
add('Оформление виджетов изменяется методом setStyleSheet(). Таблицы стилей Qt позволяют задать цвет текста, фон, границы, скругление и отступы. Правило можно назначить отдельной кнопке, окну либо всему QApplication. Псевдосостояния :hover и :disabled определяют вид элемента при наведении и блокировке.')
code('''button.setStyleSheet("""
QPushButton {
    background-color: #2585f5;
    color: white;
    border-radius: 6px;
    padding: 8px 16px;
}
QPushButton:hover { background: #1769c2; }
QPushButton:disabled { background: #aab4c0; }
""")
window.setStyleSheet("background: #f4f8fd;")''')
add('Пример демонстрирует оформление в PyQt5. В CarSpot аналогичную задачу выполняют CSS-классы .button, .button.primary и .button.danger. Основное действие выделяется синим цветом, удаление — красным; состояние disabled блокирует недоступное действие.')
add('3. Какие способы есть для расположения виджетов на окне','h2')
add('Абсолютное позиционирование задаёт координаты и размеры через move(), resize() и setGeometry(). Оно подходит для простых фиксированных форм, но требует ручного пересчёта при изменении размеров окна.')
add('Менеджеры компоновки автоматически размещают элементы: QVBoxLayout — вертикально, QHBoxLayout — горизонтально, QGridLayout — в сетке, QFormLayout — парами «подпись — поле». Компоновки можно вкладывать друг в друга, задавать отступы, интервалы и растяжение. Виджеты добавляются через addWidget(), вложенные компоновки — через addLayout(), а контейнеру назначается setLayout().')
add('Qt Designer позволяет расположить элементы визуально и сохранить форму в файле .ui. В CarSpot роль компоновок выполняют Flexbox и CSS Grid: панели располагаются гибко, а парковочные места выводятся сеткой.')
add('3. Выполнение задания','h1',True)
add('3.1. Структура интерфейса','h2')
add('Главное окно содержит боковое меню и рабочую область. Раздел «Обзор» показывает вместимость, количество свободных и занятых мест и текущую загрузку. В разделе «Парковка» доступны представления «Схема» и «Список», поиск по номеру места или госномеру и фильтры.')
add('Нажатие на место открывает карточку с его параметрами и доступными действиями. «Добавить место» открывает пустую форму, «Редактировать» — форму с текущими значениями. Поля формы: номер места, тип транспорта и состояние. Приём автомобиля оформляется отдельной операцией, чтобы связать занятость с визитом и тарифом.')
add('Интерфейс также содержит разделы «Обслуженные авто» и «Аналитика». История завершённых визитов хранится отдельно от мест. Эти разделы дополняют основной сценарий CRUD и не заменяют управление парковочными местами.')
add('3.2. Связь интерфейса с данными','h2')
add('Цепочка обработки действия: кнопка или отправка формы → обработчик React → parkingApi → команда Tauri → ParkingDb → MongoDB. После успешного ответа обновляется состояние React, и пользователь видит сохранённые данные.')
add('Create: «Добавить место» → «Сохранить» → parkingApi.create() → create_parking_spot → ParkingDb.create().')
add('Read: загрузка окна или «Обновить» → refresh() → parkingApi.list() → list_parking_spots → ParkingDb.list(). Карточка выбранного места строится по загруженному списку.')
add('Update: «Редактировать» → «Сохранить» → parkingApi.update() → update_parking_spot → ParkingDb.update().')
add('Delete: «Удалить» → подтверждение → parkingApi.delete() → delete_parking_spot → ParkingDb.delete().')
add('Ключевые файлы: src/App.tsx — главное окно и обработчики; src/components/SpotForm.tsx — форма и подтверждение; src/api/parking.ts — вызовы IPC; src/App.css — оформление; src-tauri/src/lib.rs — команды; src-tauri/src/parking.rs — работа с MongoDB.')
add('3.3. Чтение и отображение данных','h2',True)
add('Обработчик refresh() запрашивает все страницы списка порциями по 200 мест. Это позволяет выполнять поиск по всем загруженным записям. Ниже приведён фрагмент из src/App.tsx:')
code('''const all: ParkingSpot[] = [];
let batch: ParkingSpot[];
do {
  batch = await parkingApi.list(
    null, all.length, 200
  );
  all.push(...batch);
} while (batch.length === 200);''')
add('После загрузки приложение вызывает setSpots(all). Счётчик generation не позволяет устаревшему ответу заменить более новый. При ошибке прежние данные остаются видимыми, а изменения блокируются до успешного обновления. Для связи с базой требуется окно Tauri; обычный браузер показывает подсказку о запуске.')
add('3.4. Добавление парковочного места','h2')
add('Кнопка «Добавить место» задаёт setForm({ mode: "create" }). Компонент SpotForm открывает модальное окно. Отправка формы вызывает submit(): отменяется стандартная отправка HTML, включается признак saving, затем вызывается переданный onSave().')
code('''await onSave({
  number,
  vehicle_type: type,
  status,
  license_plate:
    status === "occupied"
      ? (spot?.license_plate ?? null)
      : null,
});
onClose();''')
add('Номер обязателен и ограничен 20 символами. Пока запрос выполняется, поля блокируются. При успехе форма закрывается; при исключении выводится errorMessage(e), введённые значения сохраняются, а повторная отправка становится доступной.')
add('3.5. Сохранение и редактирование','h2',True)
add('Для редактирования выбранное место передаётся в SpotForm. Поля инициализируются существующими значениями. Общий обработчик onSave в src/App.tsx выбирает операцию по наличию form.spot:')
code('''onSave={async (input) => {
  const result = form.spot
    ? await parkingApi.update(
        form.spot.id, input
      )
    : await parkingApi.create(input);
  upsert(result);
  setNotice(
    form.mode === "create"
      ? `Место ${result.number} создано`
      : `Место ${result.number} обновлено`,
  );
}}''')
add('Функция upsert() добавляет полученную запись или заменяет запись с тем же идентификатором. В интерфейс поступает результат сохранения из базы, а не только введённые пользователем значения. Общий update запрещён для места с активной стоянкой; изменение времени и тарифа выполняется отдельной операцией.')
add('3.6. Удаление записи','h2')
add('Кнопка «Удалить» открывает ConfirmDialog. Пользователь может отменить действие. После подтверждения выполняется следующий обработчик:')
code('''onConfirm={async () => {
  await parkingApi.delete(selected.id);
  setSpots((old) =>
    old.filter((s) => s.id !== selected.id)
  );
  setSelectedId(null);
  setUpdated(Date.now());
  setNotice(`Место ${selected.number} удалено`);
}}''')
add('Запись удаляется из локального списка только после успешного ответа. При ошибке диалог остаётся открытым и показывает причину. На стороне MongoDB удаление занятого места дополнительно запрещено условием атомарного запроса.')
add('3.7. Передача команды в Rust','h2',True)
add('Модуль src/api/parking.ts использует invoke() из @tauri-apps/api/core. Например, добавление места передаёт объект input в команду create_parking_spot:')
code('''create: (input: SpotInput) =>
  invoke<ParkingSpot>(
    "create_parking_spot", { input }
  ),''')
add('Команда зарегистрирована в tauri::generate_handler! и делегирует операцию общему подключению ParkingDb:')
code('''#[tauri::command]
async fn create_parking_spot(
    state: tauri::State<'_, AppState>,
    input: SpotInput,
) -> Result<SpotDto> {
    state.db().await?.create(input).await
}''')
add('Серверная часть нормализует номер места, проверяет поля и уникальность. В базе CarSpot используются документы коллекции parking_spots. Идентификатор ObjectId передаётся в интерфейс строкой, а временные отметки — числами миллисекунд Unix.')
add('3.8. Оформление и обработка ошибок','h2')
add('В src/App.css класс .button задаёт высоту 40 px, горизонтальные отступы 16 px, скругление 6 px и выравнивание содержимого. Модификаторы primary, secondary и danger различают основные, вспомогательные и опасные действия. Сетка мест построена на Grid, панели и группы кнопок — на Flexbox.')
add('Ошибки API содержат code и message. validation означает некорректные данные, conflict — конфликт состояния или уникальности, not_found — отсутствие места, database — ошибку базы данных. Сообщение преобразуется функцией errorMessage() и отображается в форме или диалоге с role="alert".')
add('Проверки выполняются в двух слоях: HTML-форма ограничивает обычный ввод, а Rust проверяет данные независимо от интерфейса. Такое разделение сохраняет целостность базы даже при некорректном вызове команды.')
add('3.9. Сценарии проверки CRUD','h2',True)
add('Для проверки требуется запущенная MongoDB и десктоп-окно CarSpot. Команда npm run tauri dev запускает приложение. Ниже приведены действия и ожидаемые результаты для ручной проверки.')
add('1. Создание. Нажать «Добавить место», ввести свободный уникальный номер TEST-L4, выбрать легковой транспорт и состояние «Свободно», сохранить. Ожидается появление места в списке и сообщение об успешном создании.')
add('2. Чтение. Нажать «Обновить», найти TEST-L4 поиском и открыть карточку. Ожидается отображение сохранённых параметров. Повторное открытие приложения должно загрузить ту же запись из MongoDB.')
add('3. Редактирование. В карточке выбрать «Редактировать», изменить состояние на «Обслуживание», сохранить и обновить список. Ожидается сохранение нового состояния и корректная работа фильтра.')
add('4. Удаление. Выбрать «Удалить» и сначала отменить действие: запись должна остаться. Повторить удаление с подтверждением: место должно исчезнуть из списка и не появиться после обновления.')
add('5. Ошибки. Попробовать сохранить пустой или уже существующий номер. Ожидается запрет сохранения либо сообщение проверки без создания дубликата. Для занятого места удаление должно быть недоступно или отклонено сервером.')
add('6. Недоступность базы. При потере соединения обновление должно показать ошибку; ранее загруженный список остаётся на экране. После восстановления соединения успешное обновление должно снова разрешить операции.')
add('4. Вывод','h1')
add('Рассмотрены виджеты PyQt5, способы оформления и компоновки графического интерфейса. На примере CarSpot показана связь элементов React с операциями CRUD через Tauri и Rust. Формы обеспечивают ввод данных, подтверждение защищает от случайного удаления, а обработка ошибок и серверные проверки поддерживают согласованность интерфейса и MongoDB.')
add('Материалы','h2')
add('Задание ТП_Л4; исходный код CarSpot: App.tsx, SpotForm.tsx, api/parking.ts, App.css, lib.rs, parking.rs. Справка Qt Widgets: doc.qt.io/qt-6/qtableview.html, qlineedit.html, qcombobox.html, qmessagebox.html, layout.html и stylesheet-reference.html. Использованы общие для Qt 5 и Qt 6 принципы виджетов и компоновки.')
out=Path('output/Лабораторная_работа_4_CarSpot.docx');out.parent.mkdir(exist_ok=True)
from lxml import etree
xml=etree.tostring(d._element,encoding='UTF-8',xml_declaration=True,standalone=True)
with ZipFile(ref) as z,ZipFile(out,'w') as w:
 for item in z.infolist(): w.writestr(item,xml if item.filename=='word/document.xml' else z.read(item.filename))
with ZipFile(ref) as a, ZipFile(out) as b:
 assert all(a.read(n)==b.read(n) for n in a.namelist() if n!='word/document.xml')
print(out.resolve())

