import os
import logging
import tempfile
from datetime import datetime

from dotenv import load_dotenv
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    filters,
    ContextTypes,
    ConversationHandler
)

from pdf_parser import save_to_excel

load_dotenv()

logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

WAITING_FOR_PDF = 1


# Обработчики команд бота
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /start"""
    welcome_text = """
    👋 Привет! Я бот для парсинга банковских выписок из PDF в Excel.

    📋 Что я умею:
    1. Принимать PDF файлы с банковскими выписками
    2. Парсить транзакции
    3. Отправлять обратно Excel файл с структурированными данными

    📎 Как использовать:
    1. Отправьте мне PDF файл с банковской выпиской
    2. Я обработаю его и отправлю вам Excel файл

    Используйте /help для получения справки
    """

    await update.message.reply_text(welcome_text)

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /help"""
    help_text = """
    📚 **Справка по командам:**

    /start - Начать работу с ботом
    /help - Показать эту справку
    /status - Проверить статус бота
    /cancel - Отменить текущую операцию

    📁 **Для парсинга:**
    Просто отправьте мне PDF файл с банковской выпиской

    ⚠️ **Ограничения:**
    - Максимальный размер файла: 20 MB
    - Поддерживаются только PDF файлы
    - Обработка может занять несколько секунд

    🛠 **Техническая информация:**
    Бот парсит следующие поля:
    • Дата операции
    • Время операции
    • Дата обработки
    • Сумма операции
    • Поступления
    • Списания
    • Комиссии
    • Описание
    """

    await update.message.reply_text(help_text)

async def status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /status"""
    await update.message.reply_text("✅ Бот работает в штатном режиме")

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Отмена текущей операции"""
    await update.message.reply_text("Операция отменена.")
    return ConversationHandler.END


async def handle_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик PDF файлов"""
    user = update.effective_user

    try:
        # Получаем файл
        document = update.message.document

        if not document.file_name.lower().endswith('.pdf'):
            await update.message.reply_text("❌ Пожалуйста, отправьте PDF файл")
            return

        # Уведомляем пользователя о начале обработки
        status_msg = await update.message.reply_text(
            "📥 Файл получен. Начинаю обработку..."
        )

        # Скачиваем файл
        file = await context.bot.get_file(document.file_id)

        # Создаем временные файлы
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp_pdf:
            pdf_path = tmp_pdf.name
            await file.download_to_drive(pdf_path)

        excel_filename = f"transactions_{user.id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        excel_path = os.path.join(tempfile.gettempdir(), excel_filename)

        try:
            # Парсим PDF
            await status_msg.edit_text("🔍 Парсинг PDF файла...")
            df, count = save_to_excel(pdf_path, excel_path)

            # В функции handle_pdf, после получения df:
            # Изменяем эти строки:

            await status_msg.edit_text(f"✅ Найдено {count} транзакций. Формирую Excel файл...")

            # Отправляем Excel файл
            with open(excel_path, 'rb') as excel_file:
                # Проверяем, какие колонки есть в DataFrame
                date_cols = []
                if 'operation_date' in df.columns:
                    date_cols.append('operation_date')
                elif 'Дата операции' in df.columns:
                    date_cols.append('Дата операции')

                if date_cols:
                    min_date = df[date_cols[0]].min()
                    max_date = df[date_cols[0]].max()
                    date_info = f"📅 Период: с {min_date} по {max_date}\n"
                else:
                    date_info = ""

                await update.message.reply_document(
                    document=excel_file,
                    filename=f"Транзакции_{datetime.now().strftime('%d.%m.%Y')}.xlsx",
                    caption=f"✅ Обработка завершена!\n\n"
                            f"📊 Найдено транзакций: {count}\n"
                            f"{date_info}"
                            f"💾 Файл готов к скачиванию"
                )

            await status_msg.edit_text("✅ Файл успешно отправлен!")

        except Exception as e:
            logger.error(f"Ошибка при парсинге: {e}")
            await status_msg.edit_text(f"❌ Ошибка при обработке файла:\n{str(e)}")

        finally:
            # Очистка временных файлов
            try:
                os.unlink(pdf_path)
                if os.path.exists(excel_path):
                    os.unlink(excel_path)
            except:
                pass

    except Exception as e:
        logger.error(f"Ошибка: {e}")
        await update.message.reply_text(f"❌ Произошла ошибка: {str(e)}")


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик текстовых сообщений"""
    text = update.message.text

    if text.lower() in ['привет', 'hello', 'hi']:
        await update.message.reply_text("Привет! Отправьте мне PDF файл для парсинга 🎯")
    else:
        await update.message.reply_text(
            "Отправьте мне PDF файл с банковской выпиской, и я преобразую его в Excel 📊\n"
            "Используйте /help для получения справки"
        )


def main():
    """Основная функция запуска бота"""
    # Получаем токен из переменных окружения
    token = os.getenv('BOT_TOKEN')

    if not token:
        raise ValueError("Не задан BOT_TOKEN в файле .env")

    # Создаем приложение
    application = Application.builder().token(token).build()

    # Регистрируем обработчики команд
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(CommandHandler("status", status))
    application.add_handler(CommandHandler("cancel", cancel))

    # Регистрируем обработчик PDF файлов
    application.add_handler(MessageHandler(
        filters.Document.ALL & filters.Document.MimeType("application/pdf"),
        handle_pdf
    ))

    # Регистрируем обработчик текстовых сообщений
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    # Запускаем бота
    print("🤖 Бот запущен...")
    application.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == '__main__':
    main()