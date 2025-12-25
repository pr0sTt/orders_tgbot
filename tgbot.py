from telebot import *
from openpyxl import *
from openpyxl.worksheet.datavalidation import DataValidation
import os
import io

bot = telebot.TeleBot('6826133641:AAFnFgGE2lqCfvEd7qurSrOep1D_DxBb3ZA')


f_name='db.xlsx'
if not os.path.exists(f_name):
    wb=Workbook()
    ws=wb.active
    ws.title='Замовлення'
    ws['A1']='Тег клієнта'
    ws['B1']='ID клієнта'
    ws['C1']='Назва сайту'
    ws['D1']='Посилання на товар'
    ws['E1']='Ціна товару'
    ws['F1']='Комента від клієнта'
    ws['G1']='Статус замовлення'
    ws['J1']='Назва товару на складі'
    ws['K1']='Ціна товару на складі'
    ws['M1']='Контакти адміна'
    dv = DataValidation(type="list", formula1='"Option1,Option2,Option3"', allow_blank=True)
    dv.error = "Виберіть значення з списку"
    dv.errorTitle = "Невірне значення"
    dv.prompt = "Будь ласка, виберіть значення з списку"
    dv.promptTitle = "Список варіантів"
    ws.add_data_validation(dv)
    dv.add(f'C2:C1048576')

    sheet2 = wb.create_sheet(title='Додаткові дані')
    sheet2['A1'] = 'Привітання'
    sheet2['A2'] = '👋🏻Вітаю! Я допоможу вам відслідковувати ваші замовлення.'
    sheet2['B1'] = 'Повідомлення про вибір дії'
    sheet2['B2'] = 'Тепер оберіть дію:'
    sheet2['C1'] = 'Повідомлення про вибір магазину'
    sheet2['C2'] = 'Оберіть магазин:'
    sheet2['D1'] = 'Посилання'
    sheet2['D2'] = 'Введіть посилання на товар'
    sheet2['E1'] = 'Ціна'
    sheet2['E2'] = 'Введіть ціну замовлення'
    sheet2['F1'] = 'Коментар'
    sheet2['F2'] = 'Введіть коментар'
    sheet2['G1'] = 'Повідомлення про реєстрацію'
    sheet2['G2'] = 'Замовлення зареєстровано'

    sheet3 = wb.create_sheet(title='Баланс')

    file_stream = io.BytesIO()
    wb.save(file_stream)
    file_stream.seek(0)
    wb.save(f_name)


def is_file_locked(filepath):
    try:
        os.rename(filepath, filepath)  # Переіменовуємо файл, щоб перевірити, чи він доступний
        return False
    except OSError:
        return True


def get_validation_options(file_name, sheet_name, cell_range):
    wb = load_workbook(file_name)
    ws = wb[sheet_name]
    dv = ws.data_validations.dataValidation
    options = []
    for rule in dv:
        if rule.type == "list":
            formula = rule.formula1
            options = formula.strip('="').split(',')
            break
    return options


@bot.message_handler(commands=['start'])
def start(message):
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['A2'].value
    bot.send_message(message.chat.id, txt,#'👋🏻<b>Вітаю!</b> Я допоможу вам відслідковувати ваші замовлення.',
                     parse_mode='HTML')
    menu(message)

def menu(message):
    mark_menu = types.ReplyKeyboardMarkup(resize_keyboard=True)
    btn1 = types.KeyboardButton('Створити замовлення')
    btn2 = types.KeyboardButton('Список замовлень')
    mark_menu.row(btn1, btn2)
    btn3 = types.KeyboardButton('Товари на складі')
    btn4 = types.KeyboardButton('Контакт адміна')
    mark_menu.row(btn3, btn4)
    btn5 = types.KeyboardButton('Баланс')
    mark_menu.add(btn5)
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['B2'].value
    bot.send_message(message.chat.id, txt, reply_markup=mark_menu)


@bot.message_handler(func=lambda message: message.text == "Створити замовлення")
def create_order(message):
    bot.send_message(message.chat.id, 'Будь ласка, оберіть магазин.', reply_markup=types.ReplyKeyboardRemove())
    options = get_validation_options('db.xlsx', 'Замовлення', 'C2:C1048576')
    mark2 = types.InlineKeyboardMarkup()
    for option in options:
        btn = types.InlineKeyboardButton(option, callback_data=option)
        mark2.add(btn)
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['C2'].value
    bot.send_message(message.chat.id, txt, parse_mode='HTML', reply_markup=mark2)


@bot.callback_query_handler(func=lambda callback: True)
def link(callback):
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['D2'].value
    if callback.data in get_validation_options('db.xlsx', 'Замовлення', 'C2:C1048576'):
        shop = callback.data
        bot.send_message(callback.message.chat.id, txt)
        bot.register_next_step_handler(callback.message, price, shop)

def price(message, shop):
    link = message.text
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['E2'].value
    bot.send_message(message.chat.id, txt)
    bot.register_next_step_handler(message, comment, shop, link)

def comment(message, shop, link):
    price = message.text
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['F2'].value
    bot.send_message(message.chat.id, txt)
    bot.register_next_step_handler(message, ordered, shop, link, price)

def ordered(message, shop, link, price):
    comment = message.text
    wb = load_workbook(f_name)
    sheet2 = wb['Додаткові дані']
    txt = sheet2['G2'].value
    bot.send_message(message.chat.id, txt)
    saving(message, shop, link, price, comment)

def saving(message, s, h, p, c):
    while is_file_locked(f_name):
        time.sleep(5)
    wb = load_workbook(f_name)
    ws = wb['Замовлення']
    sheet3 = wb['Баланс']
    row = ws.max_row + 1
    ws[f'A{row}'] = message.from_user.username
    ws[f'B{row}'] = message.from_user.id
    ws[f'C{row}'] = s
    ws[f'D{row}'] = h
    ws[f'E{row}'] = p
    ws[f'F{row}'] = c
    ws[f'G{row}'] = "Очікує обробки"
    if search_row(message.from_user.username)==False:
        if sheet3.max_row == 1:
            sheet3['A1'] = message.from_user.username
        else:
            row2 = sheet3.max_row + 1
            sheet3[f'A{row2}'] = message.from_user.username
    wb.save(f_name)
    menu(message)

def search_row(un):
    wb = load_workbook(f_name)
    sheet3 = wb['Баланс']
    res = False
    i=0
    for row in sheet3.iter_rows(min_row=1, values_only=True):
        i+=1
        if row[0]==un:
            res = i
            break
    return res


@bot.message_handler(func=lambda message: message.text == "Список замовлень")
def order_list(message):
    bot.send_message(message.chat.id, 'Ваш список замовлень:', reply_markup=types.ReplyKeyboardRemove())
    wb = load_workbook(f_name)
    ws = wb['Замовлення']
    user_tag = message.from_user.username
    orders = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == user_tag:
            orders.append({
                'site_name': row[2],
                'product_link': row[3],
                'price': row[4],
                'comment': row[5],
                'status': row[6]
            })
    if orders:
        order_messages = []
        for i, order in enumerate(orders, start=1):
            order_message = (f"Замовлення {i}:\n"
                             f"Назва сайту: {order['site_name']}\n"
                             f"Посилання на товар: {order['product_link']}\n"
                             f"Ціна товару: {order['price']}\n"
                             f"Коментар: {order['comment']}\n"
                             f"Статус замовлення: {order['status']}\n\n")
            order_messages.append(order_message)
        bot.send_message(message.chat.id, "".join(order_messages))
    else:
        bot.send_message(message.chat.id, "У вас немає замовлень.")
    menu(message)


@bot.message_handler(func=lambda message: message.text == "Товари на складі")
def product_list(message):
    bot.send_message(message.chat.id, 'Товари в наявності на складі:', reply_markup=types.ReplyKeyboardRemove())
    wb = load_workbook(f_name)
    ws = wb['Замовлення']
    text = ''
    for row in ws.iter_rows(min_row=1, values_only=True):
        if row[10]==None or row[11]==None:
            break
        else:
            text+=row[10]+'\n'+row[11]+'\n\n'
    if text=='':
        bot.send_message(message.chat.id, 'Товарів на складі немає!')
    else:
        bot.send_message(message.chat.id, text)
    menu(message)


@bot.message_handler(func=lambda message: message.text == "Контакт адміна")
def contact(message):
    wb = load_workbook(f_name)
    ws = wb['Замовлення']
    tag = ws['M2'].value
    bot.send_message(message.chat.id, f'Тег адміністратора: {tag}')
    menu(message)


@bot.message_handler(func=lambda message: message.text == "Баланс")
def balance(message):
    wb = load_workbook(f_name)
    sheet3 = wb['Баланс']
    sum = 0
    txt = ""
    if search_row(message.from_user.username) != False:
        i=1
        while i < len(sheet3[search_row(message.from_user.username)]):
            txt += f"Замовлення за {sheet3[search_row(message.from_user.username)][i].value}\nБаланс: "
            i += 1
            txt += f"{sheet3[search_row(message.from_user.username)][i].value}\n\n"
            sum += sheet3[search_row(message.from_user.username)][i].value
            i += 1
        txt += f"Ваш нинішній баланс: {sum}"
        bot.send_message(message.chat.id, txt, reply_markup=types.ReplyKeyboardRemove())
    else:
        bot.send_message(message.chat.id, "У вас поки що немає замовлень для розрахунку балансу!", reply_markup=types.ReplyKeyboardRemove())
    menu(message)


@bot.message_handler(func=lambda message: message.text != "Список замовлень" and message.text != "Створити замовлення")
def retry(message):
    bot.send_message(message.chat.id, "Такої дії немає!")
    menu(message)



bot.polling(none_stop=True)