import time
import random

from selenium import webdriver
from selenium_stealth import stealth
from bs4 import BeautifulSoup

import pandas as pd

def init_webdriver():
    driver = webdriver.Chrome()
    stealth(driver,
            languages=["en-US", "en"],
            vendor="Google Inc.",
            platform="Win32",
            webgl_vendor="Intel Inc.",
            renderer="Intel Iris OpenGL Engine",
            fix_hairline=True)
    driver.maximize_window()
    return driver


def search_vacancies(search_tag, driver):
    vacancies = list()
    count = 0

    while count < 5:
        next_page_url = f"https://hh.ru/search/vacancy?search_field=name&work_format=REMOTE&enable_snippets=false&L_save_area=true&text={search_tag}&page={count}"
        driver.get(next_page_url)
        html_soup = BeautifulSoup(driver.page_source, "html.parser")

        vacance_data = html_soup.find_all("div", class_="loading-target--I1Dlz1LKeYSUDaFk")
        if vacance_data != []:
            vacancies.extend(vacance_data)
            value = random.random()
            scaled_value = 1 + (value * (9 - 5))
            print(scaled_value)
            time.sleep(scaled_value)
        else:
            print("empty")
            break
        count += 1
    return vacancies


if __name__ == "__main__":
    url_hh = "https://hh.ru"

    driver = init_webdriver()

    search_list = ["программист+python", "тестировщик", "системный+администратор"]
    end_list = list()
    vacancies_sheets, vacancies_groups = list(), list()

    for search_tag in search_list:
        try:
            vacancies = search_vacancies(search_tag, driver)
            print("Успешно найдено", len(vacancies), "по поиску", search_tag, end="\n")
            end_list.append(search_tag)
        except:
            print("Я упал на", search_tag)
        count = 0
        print(f"Вакансии по {search_tag}:")
        title, needed_exp, salary, rate, feedback_to_employer, employer, location = list(), list(), list(), list(), list(), list(), list()
        vacance_url = list()
        while count < len(vacancies):
            info = vacancies[count]
            
            title.append(info.find("span", {"class": "magritte-text___tkzIl_7-1-17"}).text)
            vacance_url.append(info.find("a", {"class": "magritte-link___b4rEM_7-1-17 magritte-link_mode_primary___l6una_7-1-17 magritte-link_style_neutral___iqoW0_7-1-17 magritte-link_enable-visited___Biyib_7-1-17"}).get('href'))
            needed_exp.append(info.find("div", {"class": "magritte-tag__label___YHV-o_5-2-2"}).text)
            try:
                salary.append(info.find("span", {"class": "magritte-text___pbpft_5-1-0 magritte-text_style-primary___AQ7MW_5-1-0 magritte-text_typography-label-1-regular___pi3R-_5-1-0"}).text)
            except:
                salary.append("Зарплата неуказана")
            try:
                rate.append(info.find("div", {"class": "magritte-text___pbpft_5-1-0 magritte-text_style-primary___AQ7MW_5-1-0 magritte-text_typography-label-4-regular___E5l2b_5-1-0"}).text)
                feedback_to_employer.append(info.find("span", {"data-qa": "company-review-rating-reviews-count"}).text)
            except:
                rate.append("У работадателя нет рейтинга")
                feedback_to_employer.append("У работадателя нет отзывов")
            employer.append(info.find("span", {"class": "magritte-text___pbpft_5-1-0 magritte-text_style-primary___AQ7MW_5-1-0 magritte-text_typography-label-3-regular___Nhtlp_5-1-0"}).text)
            location.append(info.find("span", {"data-qa": "vacancy-serp__vacancy-address"}).text)
            count += 1
                
        #print(len(title), len(needed_exp), len(salary), len(rate), len(feedback_to_employer), len(employer), len(location), sep="\n")
        #print(salary[:19])
        excel_vacancies = pd.DataFrame({"Вакансия": title, "Ссылка на вакансию": vacance_url, "Требуемый опыт": needed_exp, "Оплата": salary, "Наниматель": employer,
                                        "Рейтинг нанимателя": rate, "Количество отзывов по нанимателю": feedback_to_employer, "Место размещения вакансии": location,})
        vacancies_sheets.append(excel_vacancies)
        vacancies_groups.append(search_tag)
            
    final_vacancies_sheets = {vacancies_groups[i]: vacancies_sheets[i] for i in range(len(search_list))}
    writer = pd.ExcelWriter("./Excel_files/vacancies.xlsx", engine="xlsxwriter")

    for sheet_name in final_vacancies_sheets.keys():
        final_vacancies_sheets[sheet_name].to_excel(writer, sheet_name=sheet_name, index=False)
        worksheet = writer.sheets[sheet_name]
        worksheet.set_column('A:H', 40)
    
    writer.close()    
    print(end_list)
    driver.quit()