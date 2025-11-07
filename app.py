import os
import vk_api
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from datetime import datetime, timedelta
import pytz
from flask import Flask, request, render_template, send_file, flash
import secrets
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = secrets.token_hex(16)

# Конфигурация
ACCESS_TOKEN = 'd0aba882d0aba882d0aba8829cd39c235edd0abd0aba882b82c14340f4c8b620425b030'
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Создаем папку для загрузок если нет
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

'''Функции из вашего кода (без изменений)'''

def extract_group_ids_from_excel(input_file):
    group_data = []
    try:
        wb = openpyxl.load_workbook(input_file)
        ws = wb.active

        print(f'Чтение файла: {input_file}')
        print(f'Количество строк: {ws.max_row}')

        for row in range(2, ws.max_row + 1):
            group_cell = ws.cell(row=row, column=1)
            org_name_cell = ws.cell(row=row, column=2)

            org_name = str(org_name_cell.value).strip() if org_name_cell.value else ""
            group_name = str(group_cell.value).strip() if group_cell.value else ""

            group_id = None

            if hasattr(group_cell, 'hyperlink') and group_cell.hyperlink:
                url = group_cell.hyperlink.target
                group_id = extract_group_id_from_url(url)
                if group_id:
                    print(f"Строка {row}: ID из гиперссылки -> {group_id}, Орган: '{org_name}'")

            if group_id:
                group_data.append((group_id, org_name))
            else:
                print(f"Строка {row}: не удалось извлечь ID из: '{group_name}', Орган: '{org_name}'")

        print(f'Всего найдено групп: {len(group_data)}')
        return group_data

    except Exception as e:
        print(f'Ошибка при чтении файла {input_file}: {e}')
        return []

def extract_group_id_from_url(url):
    try:
        if 'vk.com/' in url:
            path = url.split('vk.com/')[1].split('?')[0].split('/')[0]

            if path.startswith('club'):
                return path
            elif path.startswith('public'):
                return path.replace('public', 'club')
            elif path.startswith('event'):
                return path.replace('event', 'club')
            elif path.isdigit():
                return f"club{path}"
            else:
                return path

        elif url.isdigit():
            return f"club{url}"

        elif url.startswith(('club', 'public', 'event')):
            return url

        return None

    except Exception as e:
        print(f'Ошибка при обработке URL {url}: {e}')
        return None

def setup_vk_api():
    vk_session = vk_api.VkApi(token=ACCESS_TOKEN)
    return vk_session.get_api()

def get_group_info(vk, group_id):
    try:
        clean_group_id = group_id.replace('club', '')
        group_info = vk.groups.getById(
            group_id=clean_group_id,
            fields=['name', 'screen_name', 'type', 'activity']
        )
        return group_info[0]
    except Exception as e:
        print(f"Ошибка при получении информации о группе {group_id}: {e}")
        return None

def get_posts(vk, group_id, start_date, end_date):
    all_posts = []
    try:
        offset = 0
        count = 5
        max_old_posts = 2

        utc_tz = pytz.UTC
        perm_tz = pytz.timezone('Asia/Yekaterinburg')

        start_date_utc = start_date.replace(tzinfo=utc_tz)
        end_date_utc = end_date.replace(tzinfo=utc_tz) + timedelta(days=1)

        print(f"Ищем посты с {start_date_utc} по {end_date_utc} (UTC)")

        consecutive_old_posts = 0

        while True:
            try:
                response = vk.wall.get(
                    owner_id=-int(group_id) if group_id.isdigit() else group_id,
                    count=count,
                    offset=offset
                )
            except Exception as e:
                print(f"Ошибка при запросе к API: {e}")
                break

            if not response['items']:
                break

            batch_has_valid_posts = False

            for post in response['items']:
                post_date_utc = datetime.fromtimestamp(post['date'], tz=utc_tz)
                post_date_perm = post_date_utc.astimezone(perm_tz)

                if start_date_utc <= post_date_utc < end_date_utc:
                    all_posts.append(post)
                    print(f"   ✓ Подходящий пост от {post_date_perm.strftime('%Y-%m-%d %H:%M:%S')} (Пермское время)")
                    consecutive_old_posts = 0
                    batch_has_valid_posts = True
                elif post_date_utc < start_date_utc:
                    print(f"   ✗ Пост от {post_date_perm.strftime('%Y-%m-%d %H:%M:%S')} вне периода")
                    consecutive_old_posts += 1
                else:
                    print(f"   ✗ Пост из будущего: {post_date_perm.strftime('%Y-%m-%d %H:%M:%S')}")

            if consecutive_old_posts >= max_old_posts and not batch_has_valid_posts:
                print("   Достигнут лимит старых постов, завершаем поиск")
                break

            offset += count
            import time
            time.sleep(0.1)

    except Exception as e:
        print(f"Общая ошибка при получении постов для группы {group_id}: {e}")

    print(f"Найдено постов за период: {len(all_posts)}")
    return all_posts

def create_excel_file(results, output_filename):
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Результаты"

        # Стили
        green_fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
        red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        bold_font = Font(bold=True)
        green_font = Font(color="00FF00", bold=True)
        red_font = Font(color="FF0000", bold=True)

        # Заголовки
        headers = [
            "Название группы",
            "Ссылка на группу",
            "Орган власти",
            "Количество постов",
            "НАДО",
            "Статус",
            "Ссылки на посты"
        ]

        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = bold_font
            cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")

        # Данные
        for row_num, result in enumerate(results, 2):
            ws.cell(row=row_num, column=1, value=result['group_name'])

            # Гиперссылка
            group_link = openpyxl.worksheet.hyperlink.Hyperlink(
                ref=ws.cell(row=row_num, column=2).coordinate,
                target=result['group_url'],
                display=result['group_url']
            )
            ws.cell(row=row_num, column=2, value=result['group_url']).hyperlink = group_link

            ws.cell(row=row_num, column=3, value=result['org_name'])

            # Количество постов
            count_cell = ws.cell(row=row_num, column=4, value=result['post_count'])

            # Столбец "НАДО"
            need_count = 3 - result['post_count']
            need_cell = ws.cell(row=row_num, column=5, value=need_count)

            # Статус
            status = "норм" if result['post_count'] >= 3 else "стрём"
            status_cell = ws.cell(row=row_num, column=6, value=status)

            # Применяем цвета
            if result['post_count'] >= 3:
                status_cell.font = green_font
                status_cell.fill = green_fill
                count_cell.font = green_font
            else:
                status_cell.font = red_font
                status_cell.fill = red_fill
                count_cell.font = red_font

            # Ссылки на посты
            post_links_text = "\n".join(result['post_links'])
            ws.cell(row=row_num, column=7, value=post_links_text)

        # Автоподбор ширины колонок
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        # Замораживаем первую строку
        ws.freeze_panes = "A2"

        # Сохранение файла
        wb.save(output_filename)
        print(f"Результаты сохранены в файл: {output_filename}")
        return True

    except Exception as e:
        print(f"Ошибка при создании Excel файла: {e}")
        return False

'''Маршруты Flask'''

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        # Получаем период из формы
        period = int(request.form.get('period'))
        
        now = datetime.now()
        periods = {
            1: (1, 7), 2: (8, 14), 3: (15, 21), 4: (22, 28)
        }
        
        start_day, end_day = periods[period]
        start_date = datetime(now.year, now.month, start_day)
        end_date = datetime(now.year, now.month, end_day)
        
        # Проверяем файл
        if 'file' not in request.files:
            flash('Файл не выбран')
            return render_template('index.html')
            
        file = request.files['file']
        if file.filename == '':
            flash('Файл не выбран')
            return render_template('index.html')
            
        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(filepath)
            
            # Обрабатываем файл
            try:
                results = process_file(filepath, start_date, end_date)
                
                if results:
                    # Создаем результат Excel
                    output_filename = f"NORM_{start_date.strftime('%d.%m.%Y')}_{end_date.strftime('%d.%m.%Y')}.xlsx"
                    output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)
                    
                    if create_excel_file(results, output_path):
                        # Статистика для отображения
                        total_posts = sum(result['post_count'] for result in results)
                        groups_with_norm = sum(1 for r in results if r['post_count'] >= 3)
                        groups_with_few = sum(1 for r in results if r['post_count'] < 3)
                        
                        return render_template('result.html', 
                                             results=results,
                                             total_posts=total_posts,
                                             groups_with_norm=groups_with_norm,
                                             groups_with_few=groups_with_few,
                                             output_filename=output_filename)
                    else:
                        flash('Ошибка при создании файла результатов')
                else:
                    flash('Не удалось получить данные из файла')
                    
            except Exception as e:
                flash(f'Ошибка при обработке: {str(e)}')
                
        else:
            flash('Разрешены только файлы Excel (.xlsx, .xls)')
            
    return render_template('index.html')

@app.route('/download/<filename>')
def download_file(filename):
    return send_file(os.path.join(app.config['UPLOAD_FOLDER'], filename), 
                     as_attachment=True)

def process_file(filepath, start_date, end_date):
    """Основная функция обработки файла"""
    results = []
    
    # Извлекаем данные из Excel
    GROUP_DATA = extract_group_ids_from_excel(filepath)
    print("Найдены группы:", GROUP_DATA)
    
    if not GROUP_DATA:
        return results
        
    # Настройка VK API
    vk = setup_vk_api()
    
    for group_id, org_name in GROUP_DATA:
        try:
            print(f"\n--- Обрабатываем группу: {group_id} ---")
            print(f"Орган власти: {org_name}")

            # Получаем информацию о группе
            group_info = get_group_info(vk, group_id)
            if not group_info:
                print(f"Группа {group_id} не найдена, пропускаем...")
                continue

            # Извлекаем данные о группе
            group_name = group_info['name']
            group_screen_name = group_info.get('screen_name', group_id)
            group_url = f"https://vk.com/{group_screen_name}"

            print(f"Название группы: {group_name}")
            print(f"URL группы: {group_url}")

            # Получаем посты за указанный период
            posts = get_posts(vk, group_id, start_date, end_date)
            print(f"Найдено постов за период: {len(posts)}")

            # Формируем ссылки на посты
            post_links = []
            for post in posts:
                post_url = f"https://vk.com/wall{post['owner_id']}_{post['id']}"
                post_links.append(post_url)

            # Добавляем результат
            results.append({
                'group_name': group_name,
                'group_url': group_url,
                'org_name': org_name,
                'post_count': len(posts),
                'post_links': post_links
            })

            print(f"ИТОГО для {group_name}: {len(posts)} постов")

        except Exception as e:
            print(f"Ошибка при обработке группы {group_id}: {e}")
            import traceback
            traceback.print_exc()
            continue
            
    return results

if __name__ == '__main__':
    app.run(debug=True)