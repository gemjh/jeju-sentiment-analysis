
from tqdm import tqdm
#!pip install pyautogui
import pyautogui 
import time
import openpyxl
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

"""## 1️⃣ 각 사이트 리뷰 크롤링
---
[카카오맵](https://map.kakao.com/), [망고플레이트](https://www.mangoplate.com/), [네이버지도](https://map.naver.com/), [구글맵](https://www.google.co.kr/maps/)의 리뷰를 크롤링함.
"""

## 크롤링 모듈설치

#코랩에서 셀레니움 사용하기 위한 코드
# !pip install selenium
# !apt-get update
# !apt install chromium-chromedriver
# !cp /usr/lib/chromium-browser/chromedriver /usr/bin

import urllib.request 
from urllib.request import urlopen
from urllib.parse import urljoin
import selenium
from selenium import webdriver
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.common.exceptions import NoSuchElementException
from bs4 import BeautifulSoup

"""### 카카오맵

* 업소리스트,url등 메타데이터 크롤링
"""

# 크롬드라이버 옵션 설정
options = webdriver.ChromeOptions()
options.add_argument('--headless')        # Head-less 설정
options.add_argument('--no-sandbox')
options.add_argument('--disable-dev-shm-usage')
options.add_argument("user-agent=Mozilla/5.0 (Windows NT 6.1; WOW64; Trident/7.0; rv:11.0) like Gecko") # 우회를 위해 헤더 설정

driver = webdriver.Chrome('/Users/kimberlyjojohirn/Downloads/chromedriver', options=options)

# 데이터 정리할 시트 생성
wb = openpyxl.Workbook() #워크북을 처음 활성화해줄 때
sheet = wb.active  # 시트 활성화
sheet.append(['업소명','업소주소','업소url'])  # 헤더 넣어주기


# 카카오맵 열기
driver.get('https://map.kakao.com')

search = driver.find_element_by_id("search.keyword.query")

# 지역명+음식점 검색
area = ['애월']
for a in area:
    search.clear()
    search.send_keys(a+' 연돈가')
    search.send_keys(Keys.RETURN)
    time.sleep(3)

    # 페이지 버튼 활성화 (더보기 누르기 전까지 숨겨져있음)
    more_page = driver.find_element_by_id("info.search.place.more") # 더보기 버튼
    more_page.send_keys(Keys.ENTER) 
    time.sleep(1)


    next_btn = driver.find_element_by_id("info.search.page.next") # 다음 페이지 버튼
    next_class = next_btn.get_attribute('class')

    # 업소명, 업소주소, 업소url 가져오기
    while 'disabled' not in str(next_class): # 다음 페이지 버튼이 활성화 돼있는 동안

        for i in range(1,6):
            try:
                page_btn = driver.find_element_by_id("info.search.page.no"+str(i)) # 페이지 버튼
                page_btn.send_keys(Keys.ENTER)
                time.sleep(1)

                content = driver.find_elements_by_css_selector('#info\.search\.place\.list > li')
                for c in content:
                    stores_html = c.get_attribute('innerHTML')
                    stores_info = BeautifulSoup(stores_html, "html.parser")

                    place_name = stores_info.select('.head_item > .tit_name > .link_name')
                    if len(place_name) == 0: # 장소 리스트 중간에 껴있는 광고
                        continue
                    place_name = stores_info.select('.head_item > .tit_name > .link_name')[0].text
                    place_address = stores_info.select('.info_item > .addr > p')[0].text
                    place_detail = str(stores_info.select_one('.info_item > .contact.clickArea > .moreview')['href'])

                    sheet.append([place_name,place_address,place_detail])

                next_btn.send_keys(Keys.ENTER)
                next_btn = driver.find_element_by_id("info.search.page.next")
                next_class = next_btn.get_attribute('class')
            except:
                print("End of page")
            
driver.quit()

df_k = pd.DataFrame(sheet.values)
df_k.columns = df_k.iloc[0, :]
df_k = df_k.iloc[1:, :]
df_k # 업소리스트 데이터 프레임
df_k.reset_index(inplace=True)
# df_k.to_excel("카카오맵리뷰크롤링_업소리스트.xlsx",index=False)

"""* 식당 이름, 주소, 리뷰내용, 별점 등 추출"""

##### 본격적인 카카오맵 리뷰 크롤링 ####

wb = openpyxl.Workbook() #워크북을 처음 활성화해줄 때
sheet = wb.active  # 시트 활성화
sheet.append(['식당 이름','주소','리뷰내용','별점','긍부정라벨'])  # 헤더 넣어주기

for i in range(0,len(df_k)):
    print(df_k.loc[i,"업소명"])
    name = df_k.loc[i,"업소명"]
    address = df_k.loc[i,"업소주소"]


    driver = webdriver.Chrome('/Users/kimberlyjojohirn/Downloads/chromedriver', options=options)
    driver.get(df_k.loc[i,"업소url"])
    time.sleep(1.5)

    # 리뷰 마지막 페이지 넘버 구하기
    
    review_crawl = True # 리뷰 크롤링 수행 조건 변수 True로 설정
    no_num = False # 페이지 넘버 없음, 기본 설정 False
    while 1:
        try:
            # 다음 버튼 있으면 클릭
            next_btn = driver.find_element_by_class_name('btn_next')
            next_btn.send_keys(Keys.RETURN)
        except:
            review_num = driver.find_element_by_css_selector('div:nth-child(1) > div.place_details > div > div > a:nth-child(3) > span.color_g').text
            if review_num == '(0)': # 리뷰가 하나도 없으면
                review_crawl = False  # 리뷰 크롤링 수행 조건 변수 False로 설정 후 탈출
                break
            elif int(review_num[1:-1]) <=5 : # 리뷰가 있고 페이지 넘버가 없으면 (리뷰수 5개 이하)
                no_num = True
                break
            else: #리뷰가 있고 페이지 넘버도 있으면
                break
    time.sleep(1)
    
    if review_crawl == False: #리뷰가 하나도 없으면
        pass
    else: #리뷰가 있으면
        #마지막 페이지 넘버 저장
        if no_num == True: # 페이지 넘버가 없음
            pass
        else:
            try: #다음 페이지로 넘어갔을 때 페이지 수가 여러개
                last_page = int(driver.find_element_by_css_selector('.evaluation_review > div > a:nth-last-child(1)').text)
            except: #다음 페이지로 넘어갔을 때 페이지 수가 하나
                last_page = int(driver.find_element_by_css_selector('.evaluation_review > div > em').text)

    # 리뷰 1 페이지로 돌아가기(다시 첫 페이지 불러오기)
    driver.get(df_k.loc[i,"업소url"])
    time.sleep(1.5)


    html = driver.page_source
    soup = BeautifulSoup(html, 'html.parser')


    # 리뷰 개수, 리뷰 내용, 각 평점
    if review_crawl == False: # 리뷰가 하나도 없으면
        review_num = review_num[1:-1]
        review = '리뷰없음'
        indiv_eval = np.nan
        label = np.nan
        sheet.append([name,address,review,indiv_eval,label])

    else: # 리뷰가 있으면
        review_num = soup.select('div.cont_evaluation > strong > span')[0].text  
        review_list = soup.select('#mArticle > div.cont_evaluation > div.evaluation_review > ul > li')

        

        ## 첫 번째 페이지의 모든 리뷰 하나씩 가져와서 review에 넣기
        print(1)
        for i in review_list:
            review = i.select('.comment_info > p > span')[0].text #리뷰텍스트
            indiv_eval = int(i.select('.star_info > div > em')[0].text.replace("점","")) #리뷰개별평점
            label = 1 if indiv_eval >= 3 else 0 #리뷰개별평점에 따라 감정 라벨 부여
            sheet.append([name,address,review,indiv_eval,label])
        # ---첫번째 페이지 크롤링 끝---
        
        if no_num == True: # 페이지 넘버가 없으면
            pass
        else:
            ## 페이지 넘기기 > 보이는 페이지의 모든 리뷰 하나씩 가져와서 review에 넣기
            for num in range(2,last_page+1):
                # 페이지 버튼 누르기
                page = driver.find_element_by_css_selector('.evaluation_review > div > a[data-page="{}"]'.format(num))
                print(num)
                page.send_keys(Keys.RETURN)
                time.sleep(1.5)
                # 페이지 html 가져오기
                html = driver.page_source
                soup = BeautifulSoup(html, 'html.parser')
                # 전체 리뷰 태그 선택하기
                review_list = soup.select('#mArticle > div.cont_evaluation > div.evaluation_review > ul > li')
                # 리뷰 하나씩 가져오기
                for i in review_list:
                    review = i.select('.comment_info > p > span')[0].text #리뷰텍스트
                    indiv_eval = int(i.select('.star_info > div > em')[0].text.replace("점","")) #리뷰개별평점
                    label = 1 if indiv_eval >= 3 else 0 #리뷰개별평점에 따라 감정 라벨 부여
                    sheet.append([name,address,review,indiv_eval,label])
                    

    driver.quit()
    

kakao = pd.DataFrame(sheet.values)
kakao.columns = kakao.iloc[0, :]
kakao = kakao.iloc[1:, :]
kakao # 리뷰 데이터 프레임

wb.save('카카오맵리뷰데이터.xlsx')

"""###망고플레이트

* 검색 결과 페이지 주소 만들기
"""

##검색 결과 페이지 주소

"""* 식당 정보 크롤링"""

#식당 이름, 위치, 카테고리, 홈페이지 주소


"""* 리뷰내용 / 별점 추가 추출"""

driver = webdriver.Chrome('/Users/kimberlyjojohirn/Downloads/chromedriver', options=options) # 코랩용 chromedriver 코드

reviews = []
reviews_score = []

#!pip install pyautogui
import pyautogui 

for j in url_add :
    list1 = []
    list2 = []
    driver.get(j)
    
    print('======================================================')

    btn = pyautogui.alert('계속하려면 클릭하세요.')
    
    # review #
    review_ele = driver.find_elements_by_xpath('/html/body/main/article/div[1]/div[1]/div/section[3]/ul/li/a/div[2]/div/p')
    for k in review_ele :
        list1.append(k.text)
    reviews.append(list1)
    
    # review score #
    review_score_ele = driver.find_elements_by_xpath('/html/body/main/article/div[1]/div[1]/div/section[3]/ul/li/a/div[3]/span')
    for x in review_score_ele :
        list2.append(x.text)
    reviews_score.append(list2)
  
    
driver.quit()

"""* 데이터프레임으로 출력하기"""

# 가게이름/위치/리뷰내용/별점/긍부정라벨 데이터프레임으로 출력하기

final_restaurant = []
final_location = []
final_reviews = []
final_reviews_score = []
posi_nega = []

for i in range(0,800) :
    a = len(reviews[i])
    
    for j in range(0,a) :
        final_restaurant.append(restaurant_name[i])
        final_location.append(location[i])
        final_reviews.append(reviews[i][j])
        final_reviews_score.append(reviews_score[i][j])

        if reviews_score[i][j] == '별로' :
            posi_nega.append('0')
        else :
            posi_nega.append('1')

df_m = pd.DataFrame({'식당 이름':final_restaurant, '주소':final_location, '리뷰내용':final_reviews, '별점':final_reviews_score, '긍부정라벨':posi_nega})
df_m

"""### 네이버

* 주피터에서 진행

__1) url 리스트 수집__
* 식당리스트는 카카오맵에서 뽑은 데이터를 사용함. 
* 최종 url리스트는 method1 + method2 로 만듦. (검색어에 따라서 url 추출 여부가 다르므로)
    * method1: " '00로' + 식당이름 " 으로 검색
    * method2: 그냥 식당이름으로 검색
"""

df=pd.read_excel('텍마_카카오맵리뷰크롤링.xlsx')
df['naver_map_url'] = '' # 미리 url을 담을 column을 만들어줌

df['로']=[each_Address.split(' ')[2]for each_Address in df['업소주소']]
df['업소명']=df['로'] + ' '+ df['업소명']
df

## method1 
## '00로' 붙여서 url 검색하기

#크롬 드라이버 설정
chromedriver = '/Users/kimberlyjojohirn/Downloads/chromedriver' #Local jypyter
driver = webdriver.Chrome(chromedriver)

for i, keyword in enumerate(df['업소명'].tolist()):
    print("이번에 찾을 키워드 :", i, f"/ {df.shape[0]} 행", keyword)
    
    try:
        naver_map_search_url = f'https://map.naver.com/v5/search/{keyword}/place' # 검색 url 만들기
        driver.get(naver_map_search_url) # 검색 url 접속, 즉 검색하기
        
        time.sleep(4) # 중요함
        cu = driver.current_url # 검색이 성공된 플레이스에 대한 개별 페이지
        
        res_code = re.findall(r"place/(\d+)", cu)
        final_url = 'https://pcmap.place.naver.com/restaurant/'+res_code[0]+'/review/visitor#'
        
        print(final_url)
        df['naver_map_url'][i]=final_url
        
    except IndexError:
        df['naver_map_url'][i]= ''
        print('none')
         
df.to_csv('url_completed.csv', encoding = 'utf-8-sig')

## method2
## 그냥 업소명 검색하기 

df=pd.read_excel('텍마_카카오맵리뷰크롤링.xlsx')
df['naver_map_url'] = '' # 미리 url을 담을 column을 만들어줌

#크롬 드라이버 설정
chromedriver = '/Users/kimberlyjojohirn/Downloads/chromedriver' #Local jypyter
driver = webdriver.Chrome(chromedriver)

for i, keyword in enumerate(df['업소명'].tolist()):
    print("이번에 찾을 키워드 :", i, f"/ {df.shape[0]} 행", keyword)
    
    try:
        naver_map_search_url = f'https://map.naver.com/v5/search/{keyword}/place' # 검색 url 만들기
        driver.get(naver_map_search_url) # 검색 url 접속, 즉 검색하기
        
        time.sleep(4) # 중요함
        cu = driver.current_url # 검색이 성공된 플레이스에 대한 개별 페이지
        
        res_code = re.findall(r"place/(\d+)", cu)
        final_url = 'https://pcmap.place.naver.com/restaurant/'+res_code[0]+'/review/visitor#'
        
        print(final_url)
        df['naver_map_url'][i]=final_url
        
    except IndexError:
        df['naver_map_url'][i]= ''
        print('none')
         
df.to_csv('url_completed_2.csv', encoding = 'utf-8-sig')

## method1 + method2 

df1=pd.read_csv('url_completed.csv', encoding = 'utf-8-sig')
df2=pd.read_csv('url_completed_2.csv', encoding = 'utf-8-sig')
df1.drop(['Unnamed: 0', '업소명', '업소url', '로'],axis=1, inplace=True)
df2.drop(['Unnamed: 0','업소url'],axis=1, inplace=True)
df1['업소명']=df2['업소명']
df1.dropna()

df_total=pd.concat([df1, df2])
df_total.drop_duplicates(subset=['업소주소','naver_map_url'], keep='first', inplace=True)
df_total.dropna(subset=['naver_map_url'], inplace=True)
df_total.to_csv('url_completed_final.csv', encoding = 'utf-8-sig')
df_total

"""__2) 리뷰+별점 수집__

* 총 4번 실행

__2-1) 전체 크롤링 코드__
* 리뷰가 없는 경우 find할 element가 없어서 에러가 발생. 
* 해당 부분 해결 못해서 쪼개서 진행해줌.
"""

df = pd.read_csv('url_completed_final.csv') #null값 처리 완료 데이터
df.head(5)

#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(len(df)):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df['naver_map_url'][i])
    thisurl = df['naver_map_url'][i]
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(3)
            driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = df['업소명'][i]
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

        for i in range(len(one_review)):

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
            naver_review = user_code, restaurant_name, none_review, none_reivew
            rating_list.append(naver_review)
            
            
    print('\n')

"""__2-2) 나눠서 크롤링__

* 1) 0~27
"""

#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id 
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(0,27):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df['naver_map_url'][i])
    thisurl = df['naver_map_url'][i]
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(3)
            driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = df['업소명'][i]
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

        for i in range(len(one_review)):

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
            naver_review = user_code, restaurant_name, none_review, none_reivew
            rating_list.append(naver_review)
            
            
    print('\n')

rating_df1 = pd.DataFrame(rating_list)
rating_df1.columns = ['UserID','ItemID','Rating', 'Review']
rating_df1.to_csv('네이버_0~27.csv', encoding='utf-8-sig')
rating_df1

"""* 2) 29~49"""

#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id - 추천시스템에서는 필수
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(29,478):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df['naver_map_url'][i])
    thisurl = df['naver_map_url'][i]
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(3)
            driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = df['업소명'][i]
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

        for i in range(len(one_review)):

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
            naver_review = user_code, restaurant_name, none_review, none_reivew
            rating_list.append(naver_review)
            
            
    print('\n')

rating_df2 = pd.DataFrame(rating_list)
rating_df2.columns = ['UserID','ItemID','Rating', 'Review']
rating_df2.to_csv('네이버_29~49.csv', encoding='utf-8-sig')
rating_df2

"""* 3) 51~182"""

#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id - 추천시스템에서는 필수
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(51,478):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df['naver_map_url'][i])
    thisurl = df['naver_map_url'][i]
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(3)
            driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = df['업소명'][i]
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

        for i in range(len(one_review)):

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
            naver_review = user_code, restaurant_name, none_review, none_reivew
            rating_list.append(naver_review)
            
            
    print('\n')

rating_df3 = pd.DataFrame(rating_list)
rating_df3.columns = ['UserID','ItemID','Rating', 'Review']
rating_df3.to_csv('네이버_51~182.csv', encoding='utf-8-sig')
rating_df3

"""* 4) 184~358 (끝)"""

#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id - 추천시스템에서는 필수
review_json = {} # 리뷰
image_json = {} # 이미지

for i in range(184,478):
    
    print('======================================================')
    print(str(i)+'번째 식당')
    
    # 식당 리뷰 개별 url 접속
    driver.get(df['naver_map_url'][i])
    thisurl = df['naver_map_url'][i]
    time.sleep(2)
    # 더보기 버튼 다 누르기
    # 더보기 버튼 누르기까지 10개
    # 더보기 버튼 누르면 10개 추가됨
    while True:
        try:
            time.sleep(1)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(3)
            driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
            time.sleep(3)
            driver.find_element_by_tag_name('body').send_keys(Keys.END)
            time.sleep(1)
            
        except NoSuchElementException:
            print('-더보기 버튼 모두 클릭 완료-')
            break

    
    # 파싱
    html = driver.page_source
    soup = BeautifulSoup(html, 'lxml')
    time.sleep(1)
    
    # 식당 구분
    restaurant_name = df['업소명'][i]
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

        for i in range(len(one_review)):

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
            naver_review = user_code, restaurant_name, none_review, none_reivew
            rating_list.append(naver_review)
            
            
    print('\n')

rating_df4 = pd.DataFrame(rating_list)
rating_df4.columns = ['UserID','ItemID','Rating', 'Review']
rating_df4.to_csv('네이버_184~358.csv', encoding='utf-8-sig')
rating_df4

"""* 5) 최종 합치기 + 별점 정리하기  """

rating_final=pd.concat([rating_df1, rating_df2, rating_df3, rating_df4])
rating_final['Rating']=[z.split('최근')[0]for z in rating_final['Rating']]

rating_final['Rating']=[z.replace('별점', ' ') for z in rating_final['Rating']]

#rating_final.to_csv('네이버리뷰크롤링_final.csv', encoding='utf-8-sig')
rating_final

"""__3) 긍부정 라벨링__

* 3이상은 긍정 --> 1부여
* 3미만은 부정 --> 0부여
"""

## 위에서 저장한 것에서 컬럼만 수정한 파일임
rating_final=pd.read_csv('네이버리뷰크롤링_final.csv', encoding='utf-8-sig')
df=pd.read_excel('텍마_카카오맵리뷰크롤링.xlsx')

final_df=pd.merge(rating_final, df, left_on='식당 이름', right_on='업소명', how='left')
final_df.drop(['주소', '업소명', '업소url'], axis=1, inplace=True)
final_df.rename(columns={'업소주소':'주소'}, inplace=True)
final_df=final_df[['식당 이름', '주소', '리뷰내용', '별점', '긍부정라벨']]

final_df[final_df['별점'].isnull()]

"""네이버 플레이스는 11월부터 숫자로 별점을 주지 않음! 2160개의 별점이 없는 건 긍부정 라벨만 부여함. (엑셀에서 작업)"""

final_df_tmp=final_df.copy()
final_df_tmp.dropna(subset=['리뷰내용'], how='any', inplace=True) # 리뷰 없는 것들은 삭제하기 
final_df_tmp.dropna(subset=['별점', '긍부정라벨'], how='all', inplace=True) # 별점 없는데 리뷰가 애매한 것들은 긍부정 라벨 부여 안함. 삭제. 

# 별점으로 라벨 부여할 행들
final_df_tmp1=final_df_tmp[final_df_tmp['긍부정라벨'].isnull()] 
# 별점 없지만 수작업으로 긍부정라벨 부여해준 행들 (나중에 final_df_tmp1이랑 합칠 예정)
final_df_tmp2=final_df_tmp[final_df_tmp['긍부정라벨'].notnull()] 

final_df_tmp1

# 3점 이상 긍정=1, 3점 미만 부정=0
labels=[]
for point in final_df_tmp1['별점']:
    if point < 3:
        negative=0
        labels.append(negative)
    elif point >=0:
        positive=1
        labels.append(positive)

final_df_tmp1['긍부정라벨']=labels
final_df_tmp1

labeling_df=pd.concat([final_df_tmp1, final_df_tmp2], axis=0)
labeling_df.sort_values(by=['식당 이름'], ascending=True, inplace=True)

labeling_df.to_csv('네이버리뷰_라벨링_final.csv', encoding='utf-8-sig')
labeling_df

"""### 구글

* 주피터에서 진행
* 전체를 돌리면 중간에 끊김이 발생해서 나눠서 진행함.    
* 아래 코드를 반복적으로 실행하여 진행한 것이므로 이하 (반복실행한) 코드는 제외하였음.    
* 사용한 중간 파일들은 [여기](https://drive.google.com/drive/u/0/folders/1ZwrMCfaArRurhxeFyMlbyBFl-5MTeRqb)에 있음.

"""

"""__정리하기__
* 총 16번의 반복실행한 것 합치기 
* 식당이름, 별점, 리뷰 먼저 정리한 뒤
* 다시 의미없는 내용들 삭제함. 
"""

df_final=pd.concat([df1, df2, df3, df4, df5, df6, df7, df8, df9, df10, df11, df12, df13, df14, df15, df16], axis=0)
df_final.dropna(subset=['리뷰', '별점'], inplace=True)
df_final.reset_index(inplace=True, drop=True)
df_final

## 식당이름 정리하기 
for i in range(len(df_final['식당이름'])):
    df_final['식당이름'][i]=df_final['식당이름'][i].replace("['", '')
    df_final['식당이름'][i]=df_final['식당이름'][i].replace("']", '')
    
## 별점 정리하기 
for i in range(len(df_final['별점'])):
    df_final['별점'][i]=df_final['별점'][i].replace("['", '')
    df_final['별점'][i]=df_final['별점'][i].replace("']", '')
    df_final['별점'][i]=df_final['별점'][i].replace("'", '')
    df_final['별점'][i]=df_final['별점'][i].replace("별표", '')
    df_final['별점'][i]=df_final['별점'][i].replace("개", '')
    df_final['별점'][i]=df_final['별점'][i].replace(",", '')
    
## 리뷰 정리하기     
for i in range(len(df_final['리뷰'])):
    df_final['리뷰'][i]=df_final['리뷰'][i].split(' 전')[1]
    df_final['리뷰'][i]=df_final['리뷰'][i].split('좋아요')[0]
    df_final['리뷰'][i]=df_final['리뷰'][i].replace('\n(Google 번역 제공)', '')

df_final['별점']=df_final['별점'].astype(int)
df_final.to_excel('구글리뷰_draft.xlsx')
df_final.info()

df_final=pd.read_excel('구글리뷰_draft.xlsx', index_col=0)
df_final.dropna(subset=['리뷰'], inplace=True)
df_final.reset_index(inplace=True, drop=True)
df_final

## 의미없는 단어들 지우기 
for i in range(len(df_final['리뷰'])):
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("\n신규", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("']", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("자세히", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("공유", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("(원문)", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("더보기", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("\n", '')
    df_final['리뷰'][i]=df_final['리뷰'][i].replace("\\n", '')

df_final.dropna(subset=['리뷰'], inplace=True)
df_final.reset_index(inplace=True, drop=True)

## 긍부정 라벨 부여
labels=[]
for point in df_final['별점']:
    if point <= 3:
        negative=0
        labels.append(negative)
    elif point > 3:
        positive=1
        labels.append(positive)

df_final['긍부정라벨']=labels

## 컬럼이름 바꾸기
df_final.rename(columns={'식당이름':'식당 이름', '리뷰':'리뷰내용'}, inplace=True)

"""## 2️⃣ 데이터 전처리"""

import pandas as pd
kakao=pd.read_excel('카카오맵리뷰데이터.xlsx')
naver=pd.read_csv('네이버리뷰_라벨링_final.csv')

"""### 불필요한 데이터 제거"""



"""### 식당 이름 통일
___
리뷰를 통해 각 식당을 평가하는 분석이 이후에 있을 예정이므로 식당 이름의 통일이 필요함.

네이버는 카카오맵의 식당 리스트를 활용하여 식당 이름이 이미 통일되어있지만 망고플레이트는 따로 크롤링 하여 이름이 다르기 때문에 카카오맵을 기준으로 식당 이름을 통일 시켜주는 작업을 수행함.

* 식당 이름 통일하는 함수 정의
"""

def name_unify(df_x,df_y): # 기준 데이터프레임, 바꿔줄 데이터프레임
  diff_list = []
  for i in df_y['식당 이름'].unique():
    if i not in df_x['식당 이름'].unique():
      diff_list.append(i) # df_x를 기준으로 봤을 때 식당 이름이 통일되지 않은 것들의 식당 이름을 가져옴

  addrList = ['동작','관악'] # 동작 or 관악의 식당만 있음 (망고플레이트에서는 같은 이름의 식당인 경우 이름으로는 지점 구분이 안 되기 때문에 주소까지 고려해서 작업을 수행함)
  for a in addrList:
    for o in diff_list:
        x = df_x.loc[(df_x['식당 이름'].str.contains(o)) & (df_x['주소'].str.contains(a)),'식당 이름'] # 기준 데이터프레임에서 바꿔줄 식당 이름이 포함된 식당 이름을 가져옴 (ex. '은행골 중대점'에 '은행골'포함)
        if len(x) > 1: #가져왔을 때 결과가 있으면
          x_name = x.unique()[0] # 식당 이름 하나만 가져옴
          df_y.loc[(df_y['식당 이름']==o)&(df_y['주소'].str.contains(a)),'식당 이름'] = x_name # 바꿔줄 데이터프레임에서 기준 식당의 이름으로 바꿔줌
        else:
          pass
  return

"""* 카카오맵을 기준으로 망고플레이트의 식당 이름을 카카오맵과 같게 통일 시켜줌"""

"""### 데이터프레임 병합"""

df=pd.concat([kakao, naver], axis=0, ignore_index=True)
print(len(df['식당 이름'].unique()))
df

df.info()

"""### 긍부정라벨 다시 부여"""

df['긍부정라벨'].value_counts().plot(kind = 'bar')
plt.show()

print(df.groupby('긍부정라벨').size().reset_index(name = 'count'))

"""3점 이상에 긍정라벨(1), 3점 미만에 부정라벨(0)을 줬는데, 두 라벨간의 양 차이가 너무 많다. 

긍정: 3초과, 부정: 3이하 로 바꿔서 다시 확인해본다. 
* 카카오, 네이버만 적용 (구글은 이미 적용함)
"""

# 별점의 척도로 긍부정 라벨을 다시 부여하는 작업에 별점이 없는 리뷰가 제외되어야하므로 df를 별점 있는 것과 없는 것으로 잠시 나눔
## 임시 df (카카오+네이버+구글) ## 별점 있는 것
df_tmp=pd.concat([kakao, naver])
df_tmp=df_tmp[df_tmp['별점'].notnull()]
df_tmp.reset_index(inplace=True)

## 임시 df (카카오+네이버) ## 별점 없는 것
df_tmp2=pd.concat([kakao, naver])
df_tmp2=df_tmp2[df_tmp2['별점'].isnull()]
df_tmp2.reset_index(inplace=True)

df_tmp

df_tmp2

df_tmp['별점'].unique()

labels=[]
for point in df_tmp['별점']:
    if point <= 3:
        negative=0
        labels.append(negative)
    elif point > 3:
        positive=1
        labels.append(positive)

df_tmp['긍부정라벨']=labels
df_tmp

df=pd.concat([df_tmp, df_tmp2, mango, google],ignore_index=True)
df.drop(['index'], axis=1, inplace=True)
df

df.info()

df['긍부정라벨'].value_counts().plot(kind = 'bar')

print(df.groupby('긍부정라벨').size().reset_index(name = 'count'))

"""여전히 부정 리뷰가 적지만, 이후 학습시킬 때 샘플링을 조절하기로 한다.

### 리뷰 내용 없는 부분 drop
"""

df[df['리뷰내용'].isnull()]

df.dropna(subset=['리뷰내용'],inplace=True)

df.info()

# 리뷰내용이 '리뷰없음'이나 '.'인 행도 삭제
df.drop(df[(df['리뷰내용'] == '리뷰없음') | (df['리뷰내용'] == '.')].index,inplace=True)

df.info()

"""## 3️⃣ 텍스트 전처리

* 감정을 나타내는 특수문자, 이모지를 자연어로 대체하는 등의 작업
"""

# 이모지 대체 등
df['리뷰내용'][0]

"""'ㅎ', '😃', '👍'와 같이 감정을 나타내는 특수문자나 이모지는 각각 '웃음', '좋아요', '최고예요' 등의 단어로 대체해줌. """

# 존재하는 이모지들 확인하기
BMP_pattern = re.compile("["u"\U00010000-\U0010FFFF""]+", flags=re.UNICODE) # BMP characters이외의 문자만 (이모지만)
[''.join(set(n.group())) for n in df['리뷰내용'].apply(lambda x : BMP_pattern.match(x)) if n != None]

# 정상적인 문자가 아닌 것 모두 확인하기
BMP_pattern = re.compile("[^가-힣 A-Za-z]", flags=re.UNICODE) # BMP characters이외의 문자만 (이모지만)
set([''.join(set(n.group())) for n in df['리뷰내용'].apply(lambda x : BMP_pattern.match(x)) if n != None])

# 이모지-대체어 딕셔너리 만들기
emoji_dict = {'🍎':' 사과 ' ,'🍕':' 피자 ' ,'🍞':' 빵 ','👍':' 굿굿 ' ,'💀':' 최악 ' , '😃':' 좋아요 ','😀':' 좋아요 ','😄':' 좋아요 ' ,'😆':' 좋아요 ' ,'😋':' 맛있어요 ' ,'😔':' 실망 ' ,
              '🙂':' 좋아요 ' ,'😜':' 좋아요 ' ,'👍🏻':' 굿굿 ' ,'😉': ' 좋아요 ' ,'🍰':' 케이크 ' ,'😁':' 좋아요 ' , '👌' :' 굿 ' ,'💯': ' 최고예요 ','🏻':'','☕':' 커피 ','⭐':' 반짝 ','♡':' 하트 ',
              '♥':' 하트 ','❤':' 하트 ','ㅎ':' 웃음 ','♪':' 신나요 ','❥':' 하트 ','★': ' 반짝 ','^^':' 웃음 ','⛦':' 반짝 ','⛥':' 반짝 ','☆':' 반짝 '}
emoji_dict

# emoji_dict 이용해서 이모지,특수문자 대체하기
df['리뷰내용'] = df['리뷰내용'].apply(lambda x : ''.join(emoji_dict[i] if i in emoji_dict else i for i in x ))

# 존재하는 이모지들 확인하기 --> 없어짐!
BMP_pattern = re.compile("["u"\U00010000-\U0010FFFF""]+", flags=re.UNICODE) # BMP characters이외의 문자만 (이모지만)
set([''.join(set(n.group())) for n in df['리뷰내용'].apply(lambda x : BMP_pattern.match(x)) if n != None])

# 존재하는 문자외 부분들 확인 --> 딕셔너리에 넣은 것들은 다 없어짐.
BMP_pattern = re.compile("[^가-힣 A-Za-z]", flags=re.UNICODE) 
set([''.join(set(n.group())) for n in df['리뷰내용'].apply(lambda x : BMP_pattern.match(x)) if n != None])

"""## 4️⃣ 토큰화 & 불용어처리

* 토큰은 명사만 추출하였음.
* 불용어는 [불용어 사전](https://raw.githubusercontent.com/yoonkt200/FastCampusDataset/master/korean_stopwords.txt) 사용.

#### 모듈설치

* 토큰화는 KoNLPy의 Mecab을 사용함
* 코랩에서 실행 (윈도우 주피터에서는 mecab 사용불가)
"""

# Commented out IPython magic to ensure Python compatibility.
# ### for mecab
# %%bash
# apt-get update
# apt-get install g++ openjdk-8-jdk python-dev python3-dev
# pip3 install JPype1
# pip3 install konlpy

# Commented out IPython magic to ensure Python compatibility.
### 환경변수설정 (for mecab)
# %env JAVA_HOME "/usr/lib/jvm/java-8-openjdk-amd64"

# Commented out IPython magic to ensure Python compatibility.
# ### Mecab 설치
# %%bash
# bash <(curl -s https://raw.githubusercontent.com/konlpy/konlpy/master/scripts/mecab.sh)
# pip3 install /tmp/mecab-python-0.996

"""### 토큰화

* 말뭉치 만들기
"""

df['리뷰내용'] = df['리뷰내용'].astype(str)

total_corpus=df['리뷰내용']
len(total_corpus)

total_corpus[:5]

"""* 토큰화 & 불용어 제거"""

from konlpy.tag import Mecab
mecab = Mecab()

## 토큰화 (명사만 추출)
tokenized_data = total_corpus.apply(lambda sentence:mecab.nouns(sentence))

## 불용어사전 활용해서 불용어 제거
stopwords = pd.read_csv("https://raw.githubusercontent.com/yoonkt200/FastCampusDataset/master/korean_stopwords.txt").values.tolist()

tokenized_data = tokenized_data.apply(lambda token: [n for n in token if n not in stopwords])
tokenized_data[:20]

# 명사만 뽑았을 때 리뷰내용이 아무것도 안 남은 경우 drop

drop_list = []
for i in range(0,len(tokenized_data)):
  if len(tokenized_data.iloc[i])==0:
    drop_list.append(i)
print('  drop할 행은 {}개 입니다.'.format(len(drop_list)))

drop_list[:5]
tokenized_data.drop(tokenized_data.index[drop_list],inplace=True)
tokenized_data

"""## 5️⃣ 워드 임베딩 (TF-IDF)

* 한 리뷰에서 사용된 토큰들을 하나의 요소로 합쳐서 사용
"""

# tf-idf 구하기 위해 불용어 제거한 토큰을 다시 문장 형태로 합침
sentences_nan_stopwrod = tokenized_data.apply(lambda x:' '.join(x))
sentences_nan_stopwrod
docs = sentences_nan_stopwrod .tolist()
docs

len(docs)

''' ##for jupyter
# 다른 노트북 파일에서 사용할 토큰 txt로 저장하기 
df_total_corpus=pd.DataFrame(docs)

#txt로 한 문서를 한 줄씩 저장하기 
f = open("tfidf_tokens.txt", 'w')
for i in  docs:
    data = i
    f.write(data+'\n')
f.close()
'''

from sklearn.feature_extraction.text import CountVectorizer

vector = CountVectorizer()
print(vector.fit_transform(docs).toarray()) # 코퍼스로부터 각 단어의 빈도 수를 기록
print(vector.vocabulary_) # 각 단어의 인덱스 부여 확인

from sklearn.feature_extraction.text import TfidfVectorizer

tfidfv = TfidfVectorizer()
tf_idf_vect = tfidfv.fit_transform(docs)
print(tfidfv.transform(docs).toarray())
print(tfidfv.vocabulary_)

## 단어-벡터 확인
tfidfv.vocabulary_

# 벡터 - 단어 맵핑
invert_index_vectorizer = {v: k for k, v in tfidfv.vocabulary_.items()}
print(str(invert_index_vectorizer)[:100]+'...')

"""## +) word2vec 임베딩

* 단어기반 임베딩의 word2vec을 활용하여

* 모델학습
"""

from gensim.models.word2vec import Word2Vec
model = Word2Vec(sentences = tokenized_data, size = 300, window = 8, min_count = 10, workers = 4, iter=100, sg = 1) #skpi-gram사용

model.save('word2vec_model')

model.wv.vectors.shape

model.wv.similar_by_word("식당")

model.wv.similar_by_word("맛집")

model.wv.similar_by_word("맛")

model.wv.similar_by_word("음식")

"""몇 가지 단어를 골라 유사도가 높은 단어를 확인할 수 있다. 
다만, Word2Vec은 학습된 단어로만 유사한 단어를 확인할 수 있으므로, 식당이름이 리뷰 말뭉치(corpus)안에 없는 경우에는 그 식당과 유사도가 높은 단어를 추출할 수 없다.

## 6️⃣ 감성분석

tf-idf로 계산한 리뷰 말뭉치와 긍부정 라벨을 통해 긍정리뷰에서 많이 나타나는 단어와 부정리뷰에서 많이 나타나는 단어를 확인해본다. 

[참고 자료](https://hyemin-kim.github.io/2020/08/29/E-Python-TextMining-2/)

### 학습, 평가 셋 나누기
"""

## 명사 토큰화한 리뷰와 긍부정 라벨 연결하기 

df_tokens=pd.DataFrame(tokenized_data)
df_tokens.reset_index(inplace=True)

df2=df.copy()
df2.reset_index(inplace=True)
df_senti=pd.merge(df2, df_tokens, on='index', how='inner')
len(df_senti['긍부정라벨'])

# null이 있는지 다시한번 확인하기 
df_senti[df_senti['리뷰내용_y'].isnull()]

df_senti.info()

"""토큰화한 리뷰_y와 긍부정라벨의 행의 길이가 일치한다!     

따라서 x에는 토큰화한 리뷰의 tf-idf-vect값을 부여하고 y에는 해당 리뷰의 긍부정 라벨 (0,1)을 부여한 뒤, test set 25%, train set 75%로 나누어 학습을 진행한다. 
"""

from sklearn.model_selection import train_test_split

x = tf_idf_vect ## 토큰화한 리뷰 tf-idf-vect값
y = df_senti['긍부정라벨']
x_train, x_test, y_train, y_test = train_test_split(x, y, test_size = 0.25, random_state=1) #25:75 비율로 text, train set 나누기

## train set
x_train.shape, y_train.shape

## test set
x_test.shape, y_test.shape

"""### 모델 학습하기 """

## 로지스틱 회귀
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import accuracy_score, precision_score, recall_score, f1_score

# fit in training set
lr = LogisticRegression(random_state = 0)
lr.fit(x_train, y_train)

# predict in test set
y_pred = lr.predict(x_test)

# 결과 평가하기
print('정확도: %.2f' % accuracy_score(y_test, y_pred)) #acuracy
print('정밀도: %.2f' % precision_score(y_test, y_pred)) #precision (Positive로 예측한 전체 건수에서 옳게 예측한 건수의 비율)
print('재현율: %.2f' % recall_score(y_test, y_pred)) #recall (실제 Positive인 전체 건수에서 옳게 예측한 건수의 비율)
print('F1: %.2f' % f1_score(y_test, y_pred)) #F1 value (재현율과 정밀도의 균형을 나타내는 수치)

"""(재현율과 정밀도가 둘다 높음) 

[참고블로그](https://teddylee777.github.io/scikit-learn/scikit-learn-logistic-regression-and-metrics)
"""

from sklearn.metrics import confusion_matrix
import matplotlib.pyplot as plt
import seaborn as sns

## 오차행렬
confu = confusion_matrix(y_true = y_test, y_pred = y_pred)

plt.figure(figsize=(4, 3))
sns.heatmap(confu, annot=True, annot_kws={'size':15}, cmap='OrRd', fmt='.10g')
plt.title('Confusion Matrix')
plt.show()

"""* 실제 F인데 예측 T로 하는 경우 688
* <u>실제 F이고 예측 F로 하는 경우 186 </u>
* 실제 T인데 예측 F로 하는 경우 51
* <u>실제 T이고 예측 T로 하는 경우 5389</u>


긍정(1)으로 예측하는 경우가 부정(0)으로 예측하는 경우보다 훨씬 많음! (샘플데이터의 불균형. 3:7 -> 2.5:7.5로 바꿔줌.) 
처음에 긍부정 라벨을 부여할 때 3이상은 긍정으로, 3미만은 부정으로 부여하였는데, 이때 긍정라벨이 훨씬 많아진 것 같다.
이후 3초과 긍정, 3이하 부정으로 바꿔서 실시했으나, 여전히 긍정 라벨이 많다.

train세트와 test세트의 비율 조정, 긍부정라벨 자체의 개수 조정으로 긍부정 리뷰 개수의 불균형을 조금이라도 해소하려했지만 모델이 여전히 지나치게 긍정(1)으로 예측하기 때문에 부정리뷰에 대한 예측 정확성이 현저히 떨어지는 모습을 보인다. 따라서  긍정리뷰와 부정리뷰의 개수가 같도록 샘플데이터를 재조정한 후, 다시 학습을 진행해보았다.

긍정리뷰를 부정리뷰 개수에 맞추면 전체 샘플데이터 개수는 대폭 줄어들 수 밖에 없지만 예측이 지나치게 편향되어있기 때문에 개수를 맞추는 샘플링 조정이 필요하다고 판단했다.

* 샘플링 재조정
"""

# 부정리뷰가 6408 있기 때문에 부정리뷰 개수에 맞춰서 긍정리뷰를 랜덤으로 추출했다.
positive_random_idx = df_senti[df_senti['긍부정라벨']==1].sample(8000, random_state=12).index.tolist() # 긍정리뷰 인덱스 랜덤 추출
negative_idx = df_senti[df_senti['긍부정라벨']==0].index.tolist() # 부정리뷰 인덱스 다 가져오기

random_idx = positive_random_idx + negative_idx
x = tf_idf_vect[random_idx]
y = df_senti['긍부정라벨'][random_idx]
x_train, x_test, y_train, y_test = train_test_split(x, y, test_size=0.25, random_state=1)

x_train.shape, y_train.shape

x_test.shape, y_test.shape

"""### 모델학습 재진행"""

lr2 = LogisticRegression(random_state = 0)
lr2.fit(x_train, y_train)
y_pred = lr2.predict(x_test)

# 결과 평가하기

print('accuracy: %.2f' % accuracy_score(y_test, y_pred))
print('precision: %.2f' % precision_score(y_test, y_pred))
print('recall: %.2f' % recall_score(y_test, y_pred))
print('F1: %.2f' % f1_score(y_test, y_pred))

# 오차행렬

confu = confusion_matrix(y_true = y_test, y_pred = y_pred)

plt.figure(figsize=(4, 3))
sns.heatmap(confu, annot=True, annot_kws={'size':15}, cmap='OrRd', fmt='.10g')
plt.title('Confusion Matrix')
plt.show()

"""* 실제 F인데 예측 T로 하는 경우 289
* <u>실제 F이고 예측 F로 하는 경우 574 </u>
* 실제 T인데 예측 F로 하는 경우 158
* <u>실제 T이고 예측 T로 하는 경우 681</u>

모델이 이제 긍정(1)과 부정(0)을 모두 균형있게 맞히는 것을 확인했다.

### **긍부정 키워드 분석**
"""

lr2.coef_

len(lr2.coef_[0])

# 먼저 로지스틱 회귀 모델에 각 단어의 coeficient를 시각화해보았다.

plt.figure(figsize=(10, 6))
plt.bar(range(len(lr2.coef_[0])), lr2.coef_[0])
plt.show()

lr.coef_

print(sorted(((value, index) for index, value in enumerate(lr2.coef_[0])), reverse = True)[:5])
print(sorted(((value, index) for index, value in enumerate(lr2.coef_[0])), reverse = True)[-5:])
# enumerate: 인덱스 번호와 컬렉션의 원소를 tuple형태로 반환함

coef_pos_index = sorted(((value, index) for index, value in enumerate(lr2.coef_[0])), reverse = True) # 긍정 키워드가 앞 순서로 오도록 정렬
coef_neg_index = sorted(((value, index) for index, value in enumerate(lr2.coef_[0])), reverse = False) # 부정 키워드가 앞 순서로 오도록 정렬
coef_pos_index[:20]

"""* **긍정 키워드/부정 키워드 리스트 살펴보기**
---
index를 단어로 다시 변환해서 긍정 키워드와 부정 키워드 각각 Top 20를 확인해봤다.
"""

# 긍정 키워드
for coef in coef_pos_index[:20]:
    print(invert_index_vectorizer[coef[1]], coef[0])

"""긍정 키워드 리스트에는 최고, 만족, 친절, 강추, 추천, 감동 등의 긍정적인 반응에 대한 키워드들이 다수 나타났다.

특히 긍정 키워드는 소비자 본인의 긍정적인 느낌를 나타내는 '최고', '만족', '강추' 키워드가 상위권에 위치했다.

음식점 자체에 대한 평가를 나타내는 '친절', '분위기', '다양', '맛집', '가성(비)' 등의 키워드로는 서비스와 공간의 분위기, 메뉴의 다양성과 맛, 가격이 음식점을 긍정적으로 평가하는 데 중요한 요인이 된다고 짐작할 수 있다.
"""

# 부정 키워드
for coef in coef_neg_index[:20]:
    print(invert_index_vectorizer[coef[1]], coef[0])

"""부정 키워드 리스트에는 음식점에 대한 구체적인 평가와 관련된 부정어들이 상위권에 나타났다.

'불친절'은 그 중에서도 가장 부정적인 단어로 나타났고, 이를 통해 서비스의 부족함이 음식점에 대한 부정적인 평가가 있게 하는 큰 요인이 될 수 있다는 것을 확인했다.

이외에도 '위생', '냄새', '불편' 등의 키워드를 통해 위생과 편리성의 미흡함 또한 음식점의 부정적 평가에 중요한 요인이 됨을 짐작할 수 있다.

## 7️⃣ WordCloud  

* 위에서 분석한 긍부정 키워드 리스트에서 150단어를 뽑아 워드클라우드로 시각화해보았다.
"""

# Commented out IPython magic to ensure Python compatibility.
# !pip install wordcloud
from wordcloud import WordCloud
# %matplotlib inline

#한글폰트 설정
# !sudo apt-get install -y fonts-nanum
# !sudo fc-cache -fv
# !rm ~/.cache/matplotlib -rf

plt.rc('font', family='NanumBarunGothic')

"""### **긍부정 키워드 리스트에서 단어 뽑기**"""

#긍정
pos_key = []
pos_value = []
for coef in coef_pos_index[:150]:   #150단어 뽑기
    pos_key.append(invert_index_vectorizer[coef[1]])
    pos_value.append(coef[0])
pos_wc = dict(zip(pos_key, pos_value))  #딕셔너리로 변환
#관련없는 단어 삭제
pos_remove = ['리조', '모듬', '지하', '마시', '세트', '태국', '흑석동', '간식', '서울대', '인도', '장승', '낭시', '맘모스', '쎄오', '아바타', '오미', 
              '이곳', '나용', '바로우', '이용', '관악구', '그라', '다섯', '베리', '베트남', '서울', '아들', '여기', '주심', '호남']
for x in pos_remove:
    del(pos_wc[x])
pos_wc

#부정
neg_key = []
neg_value = []
for coef in coef_neg_index[:150]:   #150단어 뽑기
    neg_key.append(invert_index_vectorizer[coef[1]])
    neg_value.append(coef[0])
for v in range(len(neg_value)):     #절댓값 처리(음수를 양수로)
    neg_value[v] = abs(neg_value[v])
neg_wc = dict(zip(neg_key, neg_value))  #딕셔너리로 변환
#관련없는 단어 삭제
neg_remove = ['건지', '예전', '전화', '건데', '누가', '스타', '안감', '아줌마', '이건', '그게', '기사', '남자', '상황', '손님', '이해', '카드', 
              '평점', '조각', '사용', '시장', '이걸', '유튜브', '전문점', '걸까요', '그건', '말씀', '오후', '점수', '가계', '나머진', '김밥천국', 
              '마트', '사진', '소소', '스키', '이제', '자기', '자체', '타용', '한잔', '대비', '음식점']
for x in neg_remove:
    del(neg_wc[x])
neg_wc

"""### **워드클라우드 만들기**"""

from IPython.display import set_matplotlib_formats
set_matplotlib_formats('retina')
wordcloud = WordCloud(font_path = 'NanumBarunGothic.ttf', 
                      relative_scaling = 0.2,
                      max_font_size = 600, 
                      background_color='white',
                      colormap = 'summer',
                      width=2000, height=1000).generate_from_frequencies(pos_wc)

plt.figure(figsize = (12,8))
plt.imshow(wordcloud)
plt.axis('off')
plt.show()

"""긍정 워드클라우드는 식당에 대한 칭찬과 음식 이름 등으로 구성되어 있다."""

wordcloud = WordCloud(font_path = 'NanumBarunGothic.ttf', 
                      relative_scaling = 0.2,
                      max_font_size = 600,
                      background_color='white',
                      colormap = "rocket_r", 
                      width=2000, height=1000).generate_from_frequencies(neg_wc) 

plt.figure(figsize = (12,8))                
plt.imshow(wordcloud) 
plt.axis('off') 
plt.show()

"""반면, 부정 워드클라우드에서는 식당의 문제점에 대한 불만을 확인할 수 있다.

## 8️⃣ 중앙대 주변 최고의 맛집은??

### 추천/비추천 식당 선정을 위해 필요한 데이터 불러오기
"""

res_reviews = pd.DataFrame({'식당 이름': df['식당 이름'],
                            '주소': df['주소'],
                            '리뷰': total_corpus})
res_reviews

"""###  추천 식당 선정
* 추천 식당 선정 기준은 리뷰에 긍정 키워드가 등장한 횟수이다.
* 위에서 분석한 긍정 키워드 리스트에서 포함될 긍정 키워드 5개를 선정했다.
"""

# 포함하고자 하는 긍정 키워드 리스트
posi_list = ['최고', '강추', '하트', '친절', '맛집']

# 긍정 키워드 리스트가 포함된 리뷰 찾기
join1 = '|'.join(posi_list)
posi_reviews = res_reviews[res_reviews['리뷰'].str.contains(join1)]
posi_reviews

# 식당 이름 기준으로 리뷰 수 세기
# 망고플레이트의 경우 주소가 '동작/사당' 또는 '관악구'로 되어 있어 동일한 식당인데 다른 식당으로 분류되는 경우가 생겨 주소를 통일하는 과정이 필요하다.

count1 = posi_reviews.groupby(['식당 이름', '주소']).size().reset_index(name='count')
count1.tail()

# 식당 주소 통일

count2 = count1.groupby('식당 이름').agg(address_sum=('주소',list),
                                         count=('count', 'sum')).reset_index()

for i in range (count2.shape[0]) :
    if len(count2['address_sum'][i]) > 1 :
        count2.loc[i, '주소'] = count2.loc[i, 'address_sum'][1]
    else :
        count2.loc[i, '주소'] = count2.loc[i, 'address_sum'][0]

count2 = count2.drop(['address_sum'], axis=1)
count2 = count2.rename(columns={'count' : '긍정 키워드 등장 리뷰 수'})
count2 = count2[['식당 이름', '주소', '긍정 키워드 등장 리뷰 수']]
count2

# 동작구에 위치한 긍정 키워드 등장 리뷰 수가 많은 식당 상위 10개

contains_donjak1 = count2['주소'].str.contains('동작구 | 동작/사당')
dongjak_posi = count2[contains_donjak1]

dongjak_posi_rank = dongjak_posi.sort_values(by=['긍정 키워드 등장 리뷰 수'], axis=0, ascending=False)
dongjak_posi_rank[:10]

# 관악구에 위치한 긍정 키워드 등장 리뷰 수가 많은 식당 상위 10개

contains_gwanak1 = count2['주소'].str.contains('관악구')
gwanak_posi = count2[contains_gwanak1]

gwanak_posi_rank = gwanak_posi.sort_values(by=['긍정 키워드 등장 리뷰 수'], axis=0, ascending=False)
gwanak_posi_rank[:10]

"""###  비추천 식당 선정
* 비추천 식당 선정 기준은 리뷰에 부정 키워드가 등장한 횟수이다.
* 위에서 분석한 부정 키워드 리스트에서 포함될 부정 키워드 5개를 선정했다.
"""

# 포함하고자 하는 부정 키워드 리스트
nega_list = ['불친절', '최악', '실망', '비추', '별로']

# 부정 키워드 리스트가 포함된 리뷰 찾기
join1 = '|'.join(nega_list)
nega_reviews = res_reviews[res_reviews['리뷰'].str.contains(join1)]
nega_reviews

# 식당 이름 기준으로 리뷰 수 세아리기
count3 = nega_reviews.groupby(['식당 이름', '주소']).size().reset_index(name='count')

# 식당 주소 통일
# 망고플레이트의 경우 주소가 '동작/사당' 또는 '관악구'로 되어 있어 동일한 식당인데 다른 식당으로 분류되는 경우가 생겨 주소를 통일하는 과정이 필요하다.

count4 = count3.groupby('식당 이름').agg(address_sum=('주소',list),
                                         count=('count', 'sum')).reset_index()

for i in range (count4.shape[0]) :
    if len(count4['address_sum'][i]) > 1 :
        count4.loc[i, '주소'] = count4.loc[i, 'address_sum'][1]
    else :
        count4.loc[i, '주소'] = count4.loc[i, 'address_sum'][0]

count4 = count4.drop(['address_sum'], axis=1)
count4 = count4.rename(columns={'count' : '부정 키워드 등장 리뷰 수'})
count4 = count4[['식당 이름', '주소', '부정 키워드 등장 리뷰 수']]
count4

# 동작구에 위치한 부정 키워드 등장 리뷰 수가 많은 식당 상위 10개

contains_donjak2 = count4['주소'].str.contains('동작구 | 동작/사당')
dongjak_nega = count4[contains_donjak2]

dongjak_nega_rank = dongjak_nega.sort_values(by=['부정 키워드 등장 리뷰 수'], axis=0, ascending=False)
dongjak_nega_rank[:10]

# 관악구에 위치한 부정 키워드 등장 리뷰 수가 많은 식당 상위 10개

contains_gwanak2 = count4['주소'].str.contains('관악구')
gwanak_nega = count4[contains_gwanak2]

gwanak_nega_rank = gwanak_nega.sort_values(by=['부정 키워드 등장 리뷰 수'], axis=0, ascending=False)
gwanak_nega_rank[:10]

"""### 추천 비추천 식당 지도에 나타내기"""

restaurant_list = pd.read_excel('추천비추천식당.xlsx')

import json
import folium 
from folium import plugins

"""👍 추천식당"""

# 동작구 추천 식당 10곳 : 클릭하면 식당이름이 나타난다.

dongjak_map1 = folium.Map(
              location =[37.5046593, 126.950319],
              zoom_start = 15)

folium.CircleMarker([37.5046593, 126.956319],
                          radius = 50,
                          color = 'steelblue',
                          popup = 'Chung-Ang Univ.',
                          fill_color = 'steelblue').add_to(dongjak_map1) 

for i in range(0, 10): folium.Marker(
                            location = [restaurant_list.loc[i]['위도'], restaurant_list.loc[i]['경도']],
                            popup = restaurant_list.loc[i]['식당이름'],
                            tooltip = restaurant_list.loc[i]['리뷰 수'],
                            icon = folium.Icon(color = 'darkblue', icon = 'thumbs-up', prefix='fa')).add_to(dongjak_map1)
dongjak_map1

# 관악구 추천 식당 10곳  : 클릭하면 식당이름이 나타난다.

gwanak_map1 = folium.Map(
              location =[37.4813491, 126.952009],
              zoom_start = 16)

folium.CircleMarker([37.5046593, 126.956319],
                          radius = 50,
                          color = 'steelblue',
                          popup = 'Chung-Ang Univ.',
                          fill_color = 'steelblue').add_to(gwanak_map1) 

for i in range(10, 20): folium.Marker(
                            location = [restaurant_list.loc[i]['위도'], restaurant_list.loc[i]['경도']],
                            popup = restaurant_list.loc[i]['식당이름'],
                            tooltip = restaurant_list.loc[i]['리뷰 수'],
                            icon = folium.Icon(color = 'darkblue', icon = 'thumbs-up', prefix='fa')).add_to(gwanak_map1)
gwanak_map1

"""👎 비추천 식당"""

# 동작구 비추천 식당 10곳 : 클릭하면 식당이름이 나타난다.

dongjak_map2 = folium.Map(
              location =[37.5046593, 126.955319],
              zoom_start = 15)

folium.CircleMarker([37.5046593, 126.956319],
                          radius = 50,
                          color = 'brown',
                          popup = 'Chung-Ang Univ.',
                          fill_color = 'brown').add_to(dongjak_map2) 

for i in range(20, 30): folium.Marker(
                            location = [restaurant_list.loc[i]['위도'], restaurant_list.loc[i]['경도']],
                            popup = restaurant_list.loc[i]['식당이름'],
                            tooltip = restaurant_list.loc[i]['리뷰 수'],
                            icon = folium.Icon(color = 'darkred', icon = 'thumbs-down', prefix='fa')).add_to(dongjak_map2)
dongjak_map2

# 관악구 비추천 식당 10곳 : 클릭하면 식당이름이 나타난다.

gwanak_map2 = folium.Map(
              location =[37.4813491, 126.952009],
              zoom_start = 16)

folium.CircleMarker([37.5046593, 126.956319],
                          radius = 50,
                          color = 'brown',
                          popup = 'Chung-Ang Univ.',
                          fill_color = 'brown').add_to(gwanak_map2)

for i in range(30, 40): folium.Marker(
                            location = [restaurant_list.loc[i]['위도'], restaurant_list.loc[i]['경도']],
                            popup = restaurant_list.loc[i]['식당이름'],
                            tooltip = restaurant_list.loc[i]['리뷰 수'],
                            icon = folium.Icon(color = 'darkred', icon = 'thumbs-down', prefix='fa')).add_to(gwanak_map2)
gwanak_map2