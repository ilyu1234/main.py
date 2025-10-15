import logging
import os
import pandas as pd
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import Application, CommandHandler, CallbackQueryHandler, MessageHandler, filters, ContextTypes
from datetime import datetime, timedelta
import openpyxl
from openpyxl import Workbook

# Настройка логирования
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Конфигурация
BOT_TOKEN = os.environ.get('BOT_TOKEN', '')
EXCEL_FILE = "gym_registrations.xlsx"

# ID администратора (замените на ваш Telegram ID)
ADMIN_IDS = [5077952650]  # TODO: ЗАМЕНИТЕ НА ВАШ REAL TELEGRAM ID

# Вопросы и ответы
QA_DATABASE = {
    "расписание": "Занятия проходят:\nПн-Пт: 10:00, 18:00\nСб-Вс: 11:00, 16:00",
    "цена": "Стоимость одного занятия: 500 руб.\nАбонемент на 8 занятий: 3500 руб.",
    "тренер": "Наши тренеры: Анна (йога), Максим (фитнес), Мария (пилатес)",
    "локация": "Мы находимся по адресу: ул. Примерная, д. 123\nМетро: Центральная",
    "что взять с собой": "С собой нужно взять:\n- Удобную одежду\n- Воду\n- Сменную обувь\n- Полотенце",
    "начальный уровень": "У нас есть группы для начинающих! Приходите в любое время."
}

class GymBot:
    def __init__(self, excel_file):
        self.excel_file = excel_file
        self.setup_excel_file()
    
    def setup_excel_file(self):
        """Создание Excel файла если его нет"""
        if not os.path.exists(self.excel_file):
            try:
                wb = Workbook()
                
                # Лист с расписанием
                ws_schedule = wb.active
                ws_schedule.title = "Расписание"
                ws_schedule.append(['Дата', 'Время', 'Макс_вместимость', 'Свободные_места'])
                
                # Заполняем расписание на неделю вперед
                today = datetime.now().date()
                times = ['10:00', '18:00']
                
                for i in range(7):
                    date = today + timedelta(days=i)
                    date_str = date.strftime("%Y-%m-%d")
                    for time in times:
                        ws_schedule.append([date_str, time, 10, 10])
                
                # Лист с записями
                ws_registrations = wb.create_sheet("Записи")
                ws_registrations.append(['telegram_id', 'Имя', 'Телефон', 'Дата', 'Время', 'Дата_записи', 'Статус'])
                
                # Лист с пользователями
                ws_users = wb.create_sheet("Пользователи")
                ws_users.append(['telegram_id', 'Имя', 'Телефон', 'Дата_регистрации'])
                
                wb.save(self.excel_file)
                logger.info(f"✅ Excel файл создан: {self.excel_file}")
                
            except Exception as e:
                logger.error(f"❌ Ошибка создания Excel файла: {e}")
        else:
            logger.info(f"✅ Excel файл найден: {self.excel_file}")
    
    def get_available_slots(self, date):
        """Получение доступных слотов на конкретную дату"""
        try:
            df = pd.read_excel(self.excel_file, sheet_name='Расписание')
            available_slots = []
            
            for _, row in df.iterrows():
                if str(row['Дата']).split()[0] == date and row['Свободные_места'] > 0:
                    available_slots.append({
                        'time': row['Время'],
                        'available': row['Свободные_места'],
                        'max_capacity': row['Макс_вместимость']
                    })
            
            return available_slots
        except Exception as e:
            logger.error(f"❌ Ошибка получения слотов: {e}")
            return []
    
    def register_user(self, user_data, slot_time, date):
        """Регистрация пользователя на занятие"""
        try:
            # Загружаем существующие данные
            df_registrations = pd.read_excel(self.excel_file, sheet_name='Записи')
            df_users = pd.read_excel(self.excel_file, sheet_name='Пользователи')
            df_schedule = pd.read_excel(self.excel_file, sheet_name='Расписание')
            
            # Проверяем, есть ли пользователь уже в базе
            user_exists = any(df_users['telegram_id'] == user_data['telegram_id'])
            
            if not user_exists:
                # Добавляем нового пользователя
                new_user = pd.DataFrame([{
                    'telegram_id': user_data['telegram_id'],
                    'Имя': user_data['name'],
                    'Телефон': user_data['phone'],
                    'Дата_регистрации': datetime.now()
                }])
                df_users = pd.concat([df_users, new_user], ignore_index=True)
            
            # Добавляем запись на занятие
            new_registration = pd.DataFrame([{
                'telegram_id': user_data['telegram_id'],
                'Имя': user_data['name'],
                'Телефон': user_data['phone'],
                'Дата': date,
                'Время': slot_time,
                'Дата_записи': datetime.now(),
                'Статус': 'ожидает оплаты'
            }])
            df_registrations = pd.concat([df_registrations, new_registration], ignore_index=True)
            
            # Обновляем количество свободных мест
            mask = (df_schedule['Дата'].astype(str).str.split().str[0] == date) & (df_schedule['Время'] == slot_time)
            if mask.any():
                df_schedule.loc[mask, 'Свободные_места'] -= 1
            
            # Сохраняем все изменения
            with pd.ExcelWriter(self.excel_file, engine='openpyxl', mode='w') as writer:
                df_schedule.to_excel(writer, sheet_name='Расписание', index=False)
                df_registrations.to_excel(writer, sheet_name='Записи', index=False)
                df_users.to_excel(writer, sheet_name='Пользователи', index=False)
            
            return True
        except Exception as e:
            logger.error(f"❌ Ошибка регистрации: {e}")
            return False
    
    def get_user_registrations(self, telegram_id):
        """Получение записей пользователя"""
        try:
            df = pd.read_excel(self.excel_file, sheet_name='Записи')
            user_registrations = df[df['telegram_id'] == telegram_id].to_dict('records')
            return user_registrations
        except Exception as e:
            logger.error(f"❌ Ошибка получения записей: {e}")
            return []
    
    def get_statistics(self):
        """Получение статистики для админа"""
        try:
            df_registrations = pd.read_excel(self.excel_file, sheet_name='Записи')
            df_users = pd.read_excel(self.excel_file, sheet_name='Пользователи')
            df_schedule = pd.read_excel(self.excel_file, sheet_name='Расписание')
            
            stats = {
                'total_users': len(df_users),
                'total_registrations': len(df_registrations),
                'pending_payments': len(df_registrations[df_registrations['Статус'] == 'ожидает оплаты']),
                'available_slots': df_schedule['Свободные_места'].sum()
            }
            
            return stats
        except Exception as e:
            logger.error(f"❌ Ошибка получения статистики: {e}")
            return {}

# Создаем экземпляр бота
gym_bot = GymBot(EXCEL_FILE)

# Состояния для разговора
(
    MAIN_MENU,
    ASK_QUESTION,
    REGISTRATION_START,
    CHOOSE_DATE,
    CHOOSE_TIME,
    GET_PHONE,
    CONFIRM_REGISTRATION
) = range(7)

# Хранилище временных данных пользователей
user_sessions = {}

def is_admin(user_id):
    """Проверка является ли пользователь администратором"""
    return user_id in ADMIN_IDS

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /start"""
    keyboard = [
        [InlineKeyboardButton("❓ Задать вопрос", callback_data="ask_question")],
        [InlineKeyboardButton("📝 Записаться на занятие", callback_data="register")],
        [InlineKeyboardButton("📋 Мои записи", callback_data="my_registrations")]
    ]
    
    # Добавляем админ-кнопку если пользователь админ
    if is_admin(update.message.from_user.id):
        keyboard.append([InlineKeyboardButton("👑 Админ панель", callback_data="admin_panel")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(
        "🏋️ Добро пожаловать в наш фитнес-центр!\n\n"
        "Выберите опцию:",
        reply_markup=reply_markup
    )
    
    return MAIN_MENU

async def handle_question(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка вопросов"""
    query = update.callback_query
    await query.answer()
    
    keyboard = [[InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    text = "💬 Часто задаваемые вопросы:\n\n"
    for question, answer in QA_DATABASE.items():
        text += f"▪️ {question.capitalize()}\n"
    
    text += "\nЗадайте свой вопрос:"
    
    await query.edit_message_text(text, reply_markup=reply_markup)
    return ASK_QUESTION

async def answer_question(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ответ на вопрос пользователя"""
    user_question = update.message.text.lower()
    
    # Ищем ответ в базе
    answer = None
    for question, ans in QA_DATABASE.items():
        if question in user_question:
            answer = ans
            break
    
    if not answer:
        answer = "Извините, я не нашел ответ на ваш вопрос. Пожалуйста, свяжитесь с администратором."
    
    keyboard = [[InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(f"❓ Ваш вопрос: {user_question}\n\n💡 Ответ: {answer}", reply_markup=reply_markup)
    return ASK_QUESTION

async def start_registration(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало процесса регистрации"""
    query = update.callback_query
    await query.answer()
    
    # Генерируем даты на ближайшие 7 дней
    keyboard = []
    today = datetime.now().date()
    
    for i in range(7):
        date = today + timedelta(days=i)
        date_str = date.strftime("%Y-%m-%d")
        readable_date = date.strftime("%d.%m (%A)").replace("Monday", "Пн").replace("Tuesday", "Вт").replace("Wednesday", "Ср").replace("Thursday", "Чт").replace("Friday", "Пт").replace("Saturday", "Сб").replace("Sunday", "Вс")
        
        keyboard.append([InlineKeyboardButton(readable_date, callback_data=f"date_{date_str}")])
    
    keyboard.append([InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main")])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(
        "📅 Выберите дату занятия:",
        reply_markup=reply_markup
    )
    
    return CHOOSE_DATE

async def choose_date(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Выбор даты"""
    query = update.callback_query
    await query.answer()
    
    date_str = query.data.replace("date_", "")
    user_id = query.from_user.id
    
    # Сохраняем дату в сессии пользователя
    if user_id not in user_sessions:
        user_sessions[user_id] = {}
    user_sessions[user_id]['date'] = date_str
    
    # Получаем доступные слоты
    available_slots = gym_bot.get_available_slots(date_str)
    
    if not available_slots:
        keyboard = [[InlineKeyboardButton("⬅️ Назад к датам", callback_data="register")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await query.edit_message_text(
            "❌ На выбранную дату нет свободных мест. Пожалуйста, выберите другую дату.",
            reply_markup=reply_markup
        )
        return CHOOSE_DATE
    
    keyboard = []
    for slot in available_slots:
        button_text = f"{slot['time']} ({slot['available']}/{slot['max_capacity']} мест)"
        keyboard.append([InlineKeyboardButton(button_text, callback_data=f"time_{slot['time']}")])
    
    keyboard.append([InlineKeyboardButton("⬅️ Назад к датам", callback_data="register")])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    readable_date = datetime.strptime(date_str, "%Y-%m-%d").strftime("%d.%m.%Y")
    
    await query.edit_message_text(
        f"🕐 Выберите время для {readable_date}:",
        reply_markup=reply_markup
    )
    
    return CHOOSE_TIME

async def choose_time(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Выбор времени"""
    query = update.callback_query
    await query.answer()
    
    time_str = query.data.replace("time_", "")
    user_id = query.from_user.id
    
    # Сохраняем время в сессии пользователя
    user_sessions[user_id]['time'] = time_str
    
    await query.edit_message_text(
        "📞 Пожалуйста, введите ваш номер телефона для связи:"
    )
    
    return GET_PHONE

async def get_phone(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Получение номера телефона"""
    user_id = update.message.from_user.id
    phone = update.message.text
    
    # Сохраняем телефон в сессии пользователя
    user_sessions[user_id]['phone'] = phone
    user_sessions[user_id]['name'] = update.message.from_user.full_name
    user_sessions[user_id]['telegram_id'] = user_id
    
    # Показываем подтверждение
    user_data = user_sessions[user_id]
    date_str = user_data['date']
    time_str = user_data['time']
    readable_date = datetime.strptime(date_str, "%Y-%m-%d").strftime("%d.%m.%Y")
    
    keyboard = [
        [InlineKeyboardButton("✅ Подтвердить запись", callback_data="confirm_reg")],
        [InlineKeyboardButton("❌ Отмена", callback_data="back_to_main")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(
        f"📋 Подтвердите запись:\n\n"
        f"👤 Имя: {user_data['name']}\n"
        f"📞 Телефон: {phone}\n"
        f"📅 Дата: {readable_date}\n"
        f"🕐 Время: {time_str}",
        reply_markup=reply_markup
    )
    
    return CONFIRM_REGISTRATION

async def confirm_registration(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Подтверждение регистрации"""
    query = update.callback_query
    await query.answer()
    
    user_id = query.from_user.id
    user_data = user_sessions.get(user_id, {})
    
    if not user_data:
        await query.edit_message_text("❌ Произошла ошибка. Пожалуйста, начните запись заново.")
        return MAIN_MENU
    
    # Регистрируем пользователя
    success = gym_bot.register_user(user_data, user_data['time'], user_data['date'])
    
    if success:
        # Очищаем сессию
        if user_id in user_sessions:
            del user_sessions[user_id]
        
        keyboard = [[InlineKeyboardButton("⬅️ В главное меню", callback_data="back_to_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await query.edit_message_text(
            "✅ Вы успешно записаны на занятие!\n\n"
            "После тренировки вам придет ссылка для оплаты.",
            reply_markup=reply_markup
        )
        
    else:
        await query.edit_message_text("❌ Произошла ошибка при записи. Пожалуйста, попробуйте позже.")
    
    return MAIN_MENU

async def show_my_registrations(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать записи пользователя"""
    query = update.callback_query
    await query.answer()
    
    user_id = query.from_user.id
    registrations = gym_bot.get_user_registrations(user_id)
    
    if not registrations:
        text = "📋 У вас пока нет записей на занятия."
    else:
        text = "📋 Ваши записи:\n\n"
        for reg in registrations:
            date = reg['Дата'].strftime("%d.%m.%Y") if hasattr(reg['Дата'], 'strftime') else str(reg['Дата']).split()[0]
            time = reg['Время']
            status = reg['Статус']
            text += f"▪️ {date} {time} - {status}\n"
    
    keyboard = [[InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(text, reply_markup=reply_markup)
    return MAIN_MENU

async def back_to_main(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Возврат в главное меню"""
    query = update.callback_query
    await query.answer()
    
    keyboard = [
        [InlineKeyboardButton("❓ Задать вопрос", callback_data="ask_question")],
        [InlineKeyboardButton("📝 Записаться на занятие", callback_data="register")],
        [InlineKeyboardButton("📋 Мои записи", callback_data="my_registrations")]
    ]
    
    # Добавляем админ-кнопку если пользователь админ
    if is_admin(query.from_user.id):
        keyboard.append([InlineKeyboardButton("👑 Админ панель", callback_data="admin_panel")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(
        "🏋️ Главное меню:\n\nВыберите опцию:",
        reply_markup=reply_markup
    )
    
    return MAIN_MENU

async def admin_panel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Панель администратора"""
    query = update.callback_query
    await query.answer()
    
    user_id = query.from_user.id
    
    if not is_admin(user_id):
        await query.edit_message_text("❌ У вас нет доступа к админ панели.")
        return
    
    keyboard = [
        [InlineKeyboardButton("📊 Получить таблицу", callback_data="get_excel")],
        [InlineKeyboardButton("📈 Статистика", callback_data="get_stats")],
        [InlineKeyboardButton("⬅️ Назад", callback_data="back_to_main")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(
        "👑 Панель администратора\n\n"
        "Выберите действие:",
        reply_markup=reply_markup
    )

async def handle_admin_actions(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка действий администратора"""
    query = update.callback_query
    await query.answer()
    
    user_id = query.from_user.id
    
    if not is_admin(user_id):
        await query.edit_message_text("❌ У вас нет прав для этого действия.")
        return
    
    if query.data == "get_excel":
        # Отправляем Excel файл
        try:
            if os.path.exists(EXCEL_FILE):
                with open(EXCEL_FILE, 'rb') as file:
                    await context.bot.send_document(
                        chat_id=user_id,
                        document=file,
                        filename='gym_registrations.xlsx',
                        caption='📊 База данных записей'
                    )
                await query.edit_message_text("✅ Excel файл отправлен!")
            else:
                await query.edit_message_text("❌ Excel файл не найден")
        except Exception as e:
            await query.edit_message_text(f"❌ Ошибка отправки файла: {e}")
    
    elif query.data == "get_stats":
        # Показываем статистику
        stats = gym_bot.get_statistics()
        
        text = (
            "📊 Статистика:\n\n"
            f"👥 Всего пользователей: {stats.get('total_users', 0)}\n"
            f"📝 Всего записей: {stats.get('total_registrations', 0)}\n"
            f"💳 Ожидают оплаты: {stats.get('pending_payments', 0)}\n"
            f"🆓 Свободных мест: {stats.get('available_slots', 0)}"
        )
        
        await query.edit_message_text(text)

async def secret_admin_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Секретная команда для админа чтобы получить таблицу"""
    user_id = update.message.from_user.id
    
    if not is_admin(user_id):
        await update.message.reply_text("❌ Команда не найдена.")
        return
    
    # Отправляем Excel файл
    try:
        if os.path.exists(EXCEL_FILE):
            with open(EXCEL_FILE, 'rb') as file:
                await context.bot.send_document(
                    chat_id=user_id,
                    document=file
