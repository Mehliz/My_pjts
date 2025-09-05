import asyncio
import openpyxl
from openpyxl.styles import PatternFill
from telegram import Update, ReplyKeyboardMarkup, KeyboardButton
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, filters, ConversationHandler

# Токен вашего бота
TOKEN = '8208596895:AAGDhe8_y9El9Fkb6YDuVs0Z5XqWsjIZJNU'

OWNER_CHAT_ID = 550089249  # Ваш числовой Telegram ID администратора

EXCEL_FILE = r'C:\New_\Bot\Hp.xlsx'

ASK_ORDER, CONFIRM_ORDER, ADMIN_ASK_ORDER_STATUS, ADMIN_ASK_STATUS = range(4)

START_MESSAGE = (
    "Вас приветствует бот компании AutoPulse🚘!\n"
    "Наша компания рада, что вы выбрали нас🤝.\n"
    "Перед оформлением заказа просим вас ознакомиться со скидками и условиями доставки🚀:\n\n"
    "- Минимальная сумма заказа — 1000 рублей, при этом стоимость доставки в пределах МКАД составляет 800 рублей⭐️\n"
    "- Скидка 3% действует на заказы от 5000 до 10000 рублей + доставка в пределах МКАД бесплатная🏎\n"
    "- Скидка 5% действует на заказы от 10000 до 20000 рублей + доставка в пределах МКАД бесплатная🏎\n"
    "- Скидка 7% действует на заказы от 20000 до 40000 рублей + доставка в пределах МКАД бесплатная🏎\n"
    "- На заказы свыше 40000 рублей действует скидка 10% + доставка в пределах МКАД бесплатная🏎"
)


def save_order_to_excel(username, user_id, order_text):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        sheet = wb.active
    except FileNotFoundError:
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Лист1"
        # Добавляем заголовки столбцов, теперь с колонкой для статуса
        sheet.append(['Имя Пользователя', 'Пользователь_(ID)', 'Номер заказа', 'Содержание заказа', 'Статус'])

    # Номер заказа начинается с 1 (минус заголовок)
    order_number = sheet.max_row - 1
    if order_number < 1:
        order_number = 1

    # Добавляем новую строку с заказом и статусом "Новый"
    row = [username, user_id, order_number, order_text, 'Новый']
    sheet.append(row)

    new_row_index = sheet.max_row

    green_fill = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')

    # Заливаем строку зеленым цветом
    for col in range(1, 6):
        sheet.cell(row=new_row_index, column=col).fill = green_fill

    wb.save(EXCEL_FILE)

    return order_number


def update_order_status_in_excel(order_number, status):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        sheet = wb.active
    except FileNotFoundError:
        return False

    fills = {
        "Выполнено": PatternFill(start_color='ADD8E6', end_color='ADD8E6', fill_type='solid'),  # Синий
        "Не полностью": PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid'),  # Желтый
        "Не выполнено": PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid'),  # Серый
    }

    max_row = sheet.max_row
    if order_number < 2 or order_number > max_row:
        return False  # Номер заказа вне диапазона строк

    fill_color = fills.get(status)
    if not fill_color:
        return False

    # Обновляем статус в столбце 5 и заливаем цветом всю строку
    sheet.cell(row=order_number, column=5, value=status)

    for col in range(1, 6):
        sheet.cell(row=order_number, column=col).fill = fill_color

    wb.save(EXCEL_FILE)
    return True


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.effective_user.id == OWNER_CHAT_ID:
        await update.message.reply_text("Вы администратор. Для обновления статуса заказа используйте команду /setstatus")
        return ConversationHandler.END
    await update.message.reply_text(START_MESSAGE)
    await asyncio.sleep(3)
    await update.message.reply_text(
        "Пример заказа:\n"
        "1)Номер запчасти 1 (XXXXXX-XXXXXX)\n"
        "2)Номер запчасти 2 (XXXXXX-XXXXXX)\n"
        "3)Номер запчасти 3 (XXXXXX-XXXXXX)\n"
        "............."
    )
    await asyncio.sleep(3)
    await update.message.reply_text("Пожалуйста, напишите номера деталей, которые вас интересуют:")
    return ASK_ORDER


async def ask_order(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    order_text = update.message.text
    context.user_data['order'] = order_text

    keyboard = ReplyKeyboardMarkup(
        [[KeyboardButton("Да"), KeyboardButton("Нет")]],
        one_time_keyboard=True,
        resize_keyboard=True
    )
    await update.message.reply_text(
        f"Вы заказали:\n\n{order_text}\n\nПодтверждаете заказ?",
        reply_markup=keyboard
    )
    return CONFIRM_ORDER


async def confirm_order(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    answer = update.message.text.lower()
    if answer == "да":
        order = context.user_data.get('order')
        user = update.effective_user

        if OWNER_CHAT_ID is None:
            await update.message.reply_text(
                "Владелец бота не задан."
            )
            return ConversationHandler.END

        order_number = save_order_to_excel(user.username or user.full_name, user.id, order)

        message_for_owner = (
            f"Новый заказ №{order_number} от @{user.username or user.full_name} (ID {user.id}):\n\n{order}"
        )
        # Отправляем уведомление владельцу
        await context.bot.send_message(chat_id=OWNER_CHAT_ID, text=message_for_owner)

        # Отправляем пользователю номер заказа
        await update.message.reply_text(f"Спасибо! Ваш заказ принят. Номер вашего заказа: {order_number}")

        await update.message.reply_text(
            "Если хотите сделать еще заказ, введите /start",
            reply_markup=ReplyKeyboardMarkup([], resize_keyboard=True)
        )
        return ConversationHandler.END

    elif answer == "нет":
        await update.message.reply_text(
            "Хорошо, пожалуйста, напишите заказ заново:",
            reply_markup=ReplyKeyboardMarkup([], resize_keyboard=True)
        )
        return ASK_ORDER
    else:
        await update.message.reply_text("Пожалуйста, ответьте 'Да' или 'Нет'!")
        return CONFIRM_ORDER


async def set_status_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if update.effective_user.id != OWNER_CHAT_ID:
        await update.message.reply_text("У вас нет прав на выполнение этой команды.")
        return ConversationHandler.END
    await update.message.reply_text("Введите номер заказа для изменения статуса:")
    return ADMIN_ASK_ORDER_STATUS


async def admin_receive_order_number(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    text = update.message.text.strip()
    if not text.isdigit():
        await update.message.reply_text("Пожалуйста, введите корректный номер заказа (число).")
        return ADMIN_ASK_ORDER_STATUS
    context.user_data['admin_order_number'] = int(text)
    keyboard = ReplyKeyboardMarkup(
        [["Выполнено", "Не полностью", "Не выполнено"]],
        one_time_keyboard=True,
        resize_keyboard=True
    )
    await update.message.reply_text("Выберите статус для заказа:", reply_markup=keyboard)
    return ADMIN_ASK_STATUS


async def admin_receive_status(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    status = update.message.text
    order_number = context.user_data.get('admin_order_number')

    if status not in ["Выполнено", "Не полностью", "Не выполнено"]:
        await update.message.reply_text("Пожалуйста, выберите статус из предложенных вариантов.")
        return ADMIN_ASK_STATUS

    success = update_order_status_in_excel(order_number, status)
    if success:
        await update.message.reply_text(f"Статус заказа №{order_number} обновлен на '{status}'.",
                                        reply_markup=ReplyKeyboardMarkup([], resize_keyboard=True))
    else:
        await update.message.reply_text(f"Заказ с номером {order_number} не найден. Попробуйте ещё раз.",
                                        reply_markup=ReplyKeyboardMarkup([], resize_keyboard=True))

    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    await update.message.reply_text('Операция отменена. Если хотите начать заново, введите /start')
    return ConversationHandler.END


def main():
    application = ApplicationBuilder().token(TOKEN).build()

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler('start', start),
                      CommandHandler('setstatus', set_status_start)],
        states={
            ASK_ORDER: [MessageHandler(filters.TEXT & ~filters.COMMAND, ask_order)],
            CONFIRM_ORDER: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_order)],
            ADMIN_ASK_ORDER_STATUS: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_receive_order_number)],
            ADMIN_ASK_STATUS: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_receive_status)]
        },
        fallbacks=[CommandHandler('cancel', cancel)]
    )

    application.add_handler(conv_handler)

    print("Бот запущен")
    application.run_polling()


if __name__ == '__main__':
    main()
