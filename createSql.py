import pandas as pd
import math # לייבוא isnan לבדיקת ערכים ריקים
from collections import defaultdict

def generate_sql_script_from_excel(excel_file_path, output_sql_file='insert_data_script_milddle.sql'):
    """
    יוצר סקריפט SQL מקובץ אקסל עם שני גליונות.

    Args:
        excel_file_path (str): נתיב לקובץ האקסל.
        output_sql_file (str): שם קובץ ה-SQL שייווצר.
    """
    try:
        # קריאת שני הגליונות לקובצי DataFrame של pandas
        df_daily_activities = pd.read_excel(excel_file_path, sheet_name='dailyActivities')
        df_daily_activities_practice = pd.read_excel(excel_file_path, sheet_name='dailyActivitiesPractice')

        sql_statements = []
        # סט לשמירת תוכן מחרוזות שכבר הוכנסו כדי למנוע כפילויות בטבלת strings
        string_contents_inserted = set() 

        # --- פונקציית עזר לניקוי רווחים מיותרים ---
        def clean_text(text):
            # אם הערך ריק (NaN), החזר כמו שהוא
            if pd.isna(text):
                return text
            # המר לסטרינג ונקה רווחים מיותרים
            text_str = str(text)
            # הסר רווחים מתחילת וסוף המחרוזת
            text_str = text_str.strip()
            # החלף רווחים כפולים ברווח בודד
            import re
            text_str = re.sub(r'\s+', ' ', text_str)
            # הסר רווחים לפני ואחרי תווים מיוחדים כגון / , . : ; 
            text_str = re.sub(r'\s*([/,.:;])\s*', r'\1', text_str)
            return text_str

        # --- פונקציית עזר לטיפול בגרשיים בודדים עבור SQL ---
        def escape_sql_string(text):
            # אם הערך ריק (NaN), החזר NULL
            if pd.isna(text):
                return 'NULL'
            # נקה רווחים מיותרים קודם
            cleaned_text = clean_text(text)
            # המר לסטרינג, החלף גרש בודד בגרשיים כפולים ועטוף בגרשיים עם N לעברית
            # שימוש בשרשור מחרוזות במקום F-string כדי למנוע בעיות ניתוח
            return "N'" + str(cleaned_text).replace("'", "''") + "'"

        # --- פונקציית עזר ליצירת פקודת INSERT למחרוזת ותת-שאילתת ID ---
        def get_string_id_subquery(text_content):
            # אם הערך ריק (NaN), החזר NULL
            if pd.isna(text_content):
                return 'NULL'
            
            text_str = str(text_content)
            # אם המחרוזת עדיין לא הוכנסה, הוסף פקודת INSERT עבורה עם בדיקה אם לא קיימת
            if text_str not in string_contents_inserted:
                sql_statements.append(f"IF NOT EXISTS (SELECT 1 FROM strings WHERE heb_male = {escape_sql_string(text_str)})")
                sql_statements.append(f"BEGIN")
                sql_statements.append(f"    INSERT INTO strings (heb_male, isDeleted) VALUES ({escape_sql_string(text_str)}, 0);")
                sql_statements.append(f"END")
                string_contents_inserted.add(text_str)
            
            # החזר תת-שאילתה לקבלת ה-ID של המחרוזת - תמיד את הראשון במקרה של כפול
            return f"(SELECT TOP 1 string_id FROM strings WHERE heb_male = {escape_sql_string(text_str)} ORDER BY string_id)"

        # --- עיבוד גליון dailyActivities ---
        sql_statements.append("-- פקודות SQL עבור טבלת milestoneDailyActivities")
        sql_statements.append("-- מניח שטבלאות 'milestones' ו-'LU_DailyActivities' קיימות עבור חיפושי ID.")
        sql_statements.append("-- מניח שטבלת 'strings' קיימת עבור תוכן טקסט.")
        
        for index, row in df_daily_activities.iterrows():
            milestone_name_excel = row['אבן דרך']
            activity_type_excel = row['סוג פעילות']
            name_excel = row['שם']
            # link_file_excel = row['לינק קובץ'] # לא בשימוש ישיר ב-INSERT הנוכחי
            open_text_excel = row['טקסט פותח צוות חינוכי']
            close_text_excel = row['טקסט נועל צוות חינוכי']

            # יצירת fieldName: "da" + שם (מגליון 1)
            field_name_val = f"da{clean_text(name_excel)}" 

            # קבלת ID של טקסט פותח ונועל באמצעות פונקציית העזר
            open_text_id_subquery = get_string_id_subquery(open_text_excel)
            close_text_id_subquery = get_string_id_subquery(close_text_excel)

            # יצירת פקודת INSERT עבור milestoneDailyActivities
            # milestoneId: חיפוש בטבלת milestones כאשר fieldName מכיל את 'אבן דרך'
            # dailyActivitiesId: חיפוש בטבלת LU_DailyActivities כאשר name שווה ל'סוג פעילות'
            # role: 0 (קבוע לפי הבקשה)
            # index: NULL (לפי הבקשה)
            sql_statements.append(f"INSERT INTO milestoneDailyActivities (fieldName, milestoneId, dailyActivitiesId, role, \"index\", openTextStringId, closeTextStringId) VALUES (")
            sql_statements.append(f"    {escape_sql_string(field_name_val)},")
            # הסרת גרשיים ותו % עבור השוואת LIKE
            sql_statements.append(f"    (SELECT id FROM milestones WHERE fieldName LIKE '%{clean_text(milestone_name_excel)}%'),") 
            sql_statements.append(f"    (SELECT id FROM LU_DailyActivities WHERE name = {escape_sql_string(activity_type_excel)}),")
            sql_statements.append(f"    0,")
            sql_statements.append(f"    NULL,")
            sql_statements.append(f"    {open_text_id_subquery},")
            sql_statements.append(f"    {close_text_id_subquery}")
            sql_statements.append(f");")
            sql_statements.append("") # הוספת שורה ריקה לקריאות טובה יותר

        # --- עיבוד גליון dailyActivitiesPractice ---
        sql_statements.append("-- פקודות SQL עבור טבלת milestoneDailyActivitiesPractice")
        sql_statements.append("-- מניח שטבלת 'milestoneDailyActivities' קיימת עבור חיפוש ID.")
        sql_statements.append("-- מניח שטבלת 'strings' קיימת עבור תוכן טקסט.")
        sql_statements.append("-- הערה: 'linkFileType' מוגדר כ-5 לפי בקשה.")

        # מונה אינדקס עבור כל קבוצת 'תרגול עבור'
        practice_index_counters = defaultdict(int) 

        for index, row in df_daily_activities_practice.iterrows():
            practice_for_excel = row['תרגול עבור']
            
            # יצירת fieldName מתאים: "daT" + ערך התרגול (צריך להתאים לערכים בטבלה milestoneDailyActivities)
            practice_field_name = f"daT{clean_text(practice_for_excel)}"
            
            # קבלת milestoneDailyActivitiesId באמצעות תת-שאילתה מבוססת על 'תרגול עבור'
            # הערה: זה מניח ש-fieldName ב-milestoneDailyActivities הוא ייחודי ותואם ל'תרגול עבור'
            # תמיד לקחת את הראשון במקרה של כפילויות
            milestone_daily_activities_id_subquery = f"(SELECT TOP 1 id FROM milestoneDailyActivities WHERE fieldName = {escape_sql_string(practice_field_name)} ORDER BY id)"

            # --- פעילות צוות חינוכי (role: 0) ---
            team_activity_num_excel = row['מספר תרגול צוות חינוכי']
            team_title_excel = row['כותרת משימה צוות חינוכי']
            team_description_excel = row['פרוט משימה צוות חינוכי']
            # team_file_excel = row['קובץ מלווה צוות חינוכי'] # לא בשימוש ישיר

            team_title_id_subquery = get_string_id_subquery(team_title_excel)
            team_description_id_subquery = get_string_id_subquery(team_description_excel)

            # יצירת fieldName: "dap" + מספר תרגול צוות חינוכי
            field_name_team_val = f"dap{clean_text(team_activity_num_excel)}"
            
            # הגדלת האינדקס עבור קבוצת 'תרגול עבור' זו
            current_index_team = practice_index_counters[practice_for_excel]
            practice_index_counters[practice_for_excel] += 1

            sql_statements.append(f"INSERT INTO milestoneDailyActivitiesPractice (milestoneDailyActivitiesId, role, \"index\", titleStringId, descriptionStringId, link, linkFileType, fieldName) VALUES (")
            sql_statements.append(f"    {milestone_daily_activities_id_subquery},")
            sql_statements.append(f"    0,") # תפקיד: צוות חינוכי
            sql_statements.append(f"    {current_index_team},")
            sql_statements.append(f"    {team_title_id_subquery},")
            sql_statements.append(f"    {team_description_id_subquery},")
            sql_statements.append(f"    {escape_sql_string(team_activity_num_excel)},") # הקישור הוא 'מספר תרגול צוות חינוכי'
            sql_statements.append(f"    5,") # linkFileType מוגדר כ-5
            sql_statements.append(f"    {escape_sql_string(field_name_team_val)}")
            sql_statements.append(f");")
            sql_statements.append("")

            # --- פעילות הורים (role: 1) ---
            parent_activity_num_excel = row['מספר תרגול הורים']
            parent_title_excel = row['כותרת משימה הורים']
            parent_description_excel = row['פרוט משימה הורים']
            # parent_file_excel = row['קובץ מלווה הורים'] # לא בשימוש ישיר

            parent_title_id_subquery = get_string_id_subquery(parent_title_excel)
            parent_description_id_subquery = get_string_id_subquery(parent_description_excel)

            # יצירת fieldName: "dap" + מספר תרגול הורים
            field_name_parent_val = f"dap{clean_text(parent_activity_num_excel)}"

            # הגדלת האינדקס עבור קבוצת 'תרגול עבור' זו
            current_index_parent = practice_index_counters[practice_for_excel]
            practice_index_counters[practice_for_excel] += 1
            
            sql_statements.append(f"INSERT INTO milestoneDailyActivitiesPractice (milestoneDailyActivitiesId, role, \"index\", titleStringId, descriptionStringId, link, linkFileType, fieldName) VALUES (")
            sql_statements.append(f"    {milestone_daily_activities_id_subquery},")
            sql_statements.append(f"    1,") # תפקיד: הורים
            sql_statements.append(f"    {current_index_parent},")
            sql_statements.append(f"    {parent_title_id_subquery},")
            sql_statements.append(f"    {parent_description_id_subquery},")
            sql_statements.append(f"    {escape_sql_string(parent_activity_num_excel)},") # הקישור הוא 'מספר תרגול הורים'
            sql_statements.append(f"    5,") # linkFileType מוגדר כ-5
            sql_statements.append(f"    {escape_sql_string(field_name_parent_val)}")
            sql_statements.append(f");")
            sql_statements.append("")

        # כתיבת כל הפקודות לקובץ ה-SQL
        with open(output_sql_file, 'w', encoding='utf-8') as f:
            for statement in sql_statements:
                f.write(statement + '\n')

        print(f"סקריפט SQL נוצר בהצלחה בקובץ: {output_sql_file}")
        print("שים לב להערות החשובות בתחילת הסקריפט ובקוד ה-Python לגבי הנחות ושמות טבלאות/עמודות.")

    except FileNotFoundError:
        print(f"שגיאה: הקובץ '{excel_file_path}' לא נמצא. ודא/י שהנתיב נכון.")
    except KeyError as e:
        print(f"שגיאה: עמודה חסרה באקסל. ודא/י שכל העמודות הנדרשות קיימות בשמות הנכונים. חסרה עמודה: {e}")
    except Exception as e:
        print(f"אירעה שגיאה: {e}")

# --- איך להשתמש בפונקציה ---
if __name__ == "__main__":
    # שנה/י את הנתיב לקובץ האקסל שלך
    excel_file = './סדרה8-מלא.xlsx' 
    generate_sql_script_from_excel(excel_file)

