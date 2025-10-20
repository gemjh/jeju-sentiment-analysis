from tqdm import tqdm
import time
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt 
import urllib.request 
from urllib.request import urlopen
from urllib.parse import urljoin
import selenium
from selenium import webdriver
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.common.exceptions import NoSuchElementException
from bs4 import BeautifulSoup

options = webdriver.ChromeOptions()
options.add_argument('headless')

df = 'https://pcmap.place.naver.com/restaurant/31161124/review/visitor'
driver = webdriver.Chrome('/Users/kimberlyjojohirn/Downloads/chromedriver', options=options)

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id 
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(0,1):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df)
    thisurl = df
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            # driver.find_element_by_tag_name('body').send_keys(Keys.END)
            driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.END)
            time.sleep(3)
            # driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            driver.find_element(By.CSS_SELECTOR, '#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            # driver.find_element_by_tag_name('body').send_keys(Keys.END)
            driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = '제주신라호텔 더 파크뷰'
    print('식당 이름 : '+restaurant_name)
    
    user_review_id[restaurant_name] = {}
    review_json[restaurant_name] = {}
    image_json[restaurant_name] = {}
    
    try:
        restaurant_classificaton = soup.find_all('span',attrs = {'class':'_3ocDE'})[0].text
    except:
        restaurant_classificaton = 'none'
    print('식당 구분 : '+restaurant_classificaton)
    print('----------------------------------------------')
    
    try:
        ul_review = soup.find('ul', attrs = {'class':'_1jVSG'})
        one_review = ul_review.find_all('li', attrs = {'class':'_3FaRE'})
        review_num = len(one_review) # 특정 식당의 리뷰 총 개수
        print('리뷰 총 개수 : '+str(review_num))

        for i in range(len(one_review)):    #len(one_review)

            # user id
            href = one_review[i].find_all(name='a', attrs={"class":"_6jx3q"})
            for z in href:
                user_url=z.get('href')
                print('user_url =' + user_url)

            # user code
            user_code = re.findall(r"my/(\w+)", user_url)[0]
            print('user_code = '+user_code)

            # review 1개에 대한 id 만들기 
            res_code = re.findall(r"restaurant/(\d+)", thisurl)[0]
            review_id = str(res_code)+"_"+user_code
            print('review_id = '+review_id)

            # rating, 별점
            try:
                rating = one_review[i].find('div', attrs = {'class':'_3-LAD'}).text
                #rating = pre_rating.find('span', attrs = {'class':'_1fvo3 Sv1wj'}).text
                print('rating = '+ rating)
            except NoSuchElementException:
                rating=""
                print('rating = NaN')

            # review 내용
            try : 
                review_content = one_review[i].find('span', attrs = {'class':'WoYOw'}).text
                print(review_content)
                
            except: # 리뷰가 없다면
                review_content = ""
            print('리뷰 내용 : '+review_content)

            #리뷰정보
            # user_review_id
            user_review_id[restaurant_name][user_code] = review_id

            # review_json
            review_json[restaurant_name][review_id] = review_content

            # image_json
            #image_json[restaurant_name][review_id] = img_url

            # rating_df_list
            naver_review = user_code, restaurant_name, rating, review_content
            rating_list.append(naver_review)

    
    except NoSuchElementException:
            none_review = "네이버 리뷰 없음"
            print(none_review)
            review_num = 0
            #리뷰정보 = restaurant_name, restaurant_classification, review_num, none_review

            # rating_df_list
            naver_review = user_code, restaurant_name, none_review, '0'
            rating_list.append(naver_review)
    print('\n')


