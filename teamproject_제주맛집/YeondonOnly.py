import pandas as pd
from toimport import *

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
sheet.append(['업소명','업소주소','업소url','업소리뷰수'])  # 헤더 넣어주기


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

    # ↓식당 한 곳만 검색할 때는 필요 없는데 시간을 잡아먹어서 일단 블러처리함, 나중에 1페이지 이상 나오는 검색결과도 필요할때 다시 해제하기
    # # 페이지 버튼 활성화 (더보기 누르기 전까지 숨겨져있음)
    # more_page = driver.find_element_by_id("info.search.place.more") # 더보기 버튼
    # more_page.send_keys(Keys.ENTER) 
    # time.sleep(1)


    # next_btn = driver.find_element_by_id("info.search.page.next") # 다음 페이지 버튼
    # next_class = next_btn.get_attribute('class')

    # 업소명, 업소주소, 업소url 가져오기
    # while 'disabled' not in str(next_class): # 다음 페이지 버튼이 활성화 돼있는 동안
    for i in range(1):
        # 페이지 수가 1장을 넘지 않으면 검색결과가 있어도 except로 넘어가 버려서 수정
        try:
            page_btn = driver.find_element_by_id("info.search.page.no"+str(i)) # 페이지 버튼
            print(page_btn.isnull())
            page_btn.send_keys(Keys.ENTER)
            time.sleep(1)
        except:
            print('페이지 에러')
        try:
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
                place_review = stores_info.select_one('a > em').text                
                sheet.append([place_name,place_address,place_detail,place_review])

            next_btn.send_keys(Keys.ENTER)
            next_btn = driver.find_element_by_id("info.search.page.next")
            next_class = next_btn.get_attribute('class')
        except:
            print("End of page")
            
driver.quit()

df_k = pd.DataFrame(sheet.values)
df_k.columns = df_k.iloc[0, :]
df_k = df_k.iloc[1:, :]
print(df_k) # 업소리스트 데이터 프레임
df_k.reset_index(inplace=True)
df_k.to_excel("도두동_해녀와바다.xlsx",index=False)


# # 네이버 연돈

# df=pd.read_excel("카카오맵리뷰크롤링_업소리스트.xlsx")
# df['naver_map_url'] = '' # 미리 url을 담을 column을 만들어줌

# df['로']=[each_Address.split(' ')[2]for each_Address in df['업소주소']]
# df['업소명']=df['로'] + ' '+ df['업소명']

# # ## method1 
# # ## '00로' 붙여서 url 검색하기

# # # #크롬 드라이버 설정
# chromedriver = '/Users/kimberlyjojohirn/Downloads/chromedriver' #Local jypyter
# driver = webdriver.Chrome(chromedriver)

# # for i, keyword in enumerate(df['업소명'].tolist()):
# #     print("이번에 찾을 키워드 :", i, f"/ {df.shape[0]} 행", keyword)
# keyword=df['업소명'][0]
# try:
#     naver_map_search_url = f'https://map.naver.com/v5/search/{keyword}/place' # 검색 url 만들기
#     driver.get(naver_map_search_url) # 검색 url 접속, 즉 검색하기
    
#     time.sleep(4) # 중요함
#     cu = driver.current_url # 검색이 성공된 플레이스에 대한 개별 페이지
    
#     res_code = re.findall(r"place/(\d+)", cu)
#     final_url = 'https://pcmap.place.naver.com/restaurant/'+res_code[0]+'/review/visitor#'
    
#     print(final_url)
#     df['naver_map_url'][0]=final_url
    
# except IndexError:
#     df['naver_map_url'][0]= ''
#     print('none')
         
# df.to_csv('url_completed.csv', encoding = 'utf-8-sig')

# # ## method1 + method2 

# df1=pd.read_csv('url_completed.csv', encoding = 'utf-8-sig')
# df1.drop(['Unnamed: 0', '업소명', '업소url', '로'],axis=1, inplace=True)
# df1.dropna()

# df.to_csv('url_completed_final.csv', encoding = 'utf-8-sig')
# df = pd.read_csv('url_completed_final.csv') #null값 처리 완료 데이터
# print(df['업소명'])

# # 수집할 정보들
# rating_list = [] # 평점
# user_review_id = {} # 유저의 id
# review_json = {} # 리뷰
# image_json = {} # 이미지

# # for i in range(len(df)):
# for i in range(1):    
#     print('======================================================')
#     print(str(i)+'번째 식당')
    
#     # 식당 리뷰 개별 url 접속
#     driver.get(df['naver_map_url'][i])
#     thisurl = df['naver_map_url'][i]
#     time.sleep(2)
#     # 더보기 버튼 다 누르기
#     # 더보기 버튼 누르기까지 10개
#     # 더보기 버튼 누르면 10개 추가됨
#     # 5번만 더보자
    
#     for _ in range(5):
#         try:
#             time.sleep(1)
#             driver.find_element_by_tag_name('body').send_keys(Keys.END)
#             time.sleep(3)
#             driver.find_element_by_css_selector('#app-root > div > div > div.place_detail_wrapper > div:nth-child(5) > div:nth-child(4) > div.place_section.cXO6M > div._2kAri > a').click()
#             time.sleep(3)
#             driver.find_element_by_tag_name('body').send_keys(Keys.END)
#             time.sleep(1)
            
#         except NoSuchElementException:
#             print('-더보기 버튼 모두 클릭 완료-')
#             break

    
#     # 파싱
#     html = driver.page_source
#     soup = BeautifulSoup(html, 'lxml')
#     time.sleep(1)
    
#     # 식당 구분
#     restaurant_name = df['업소명'][i]
#     print('식당 이름 : '+restaurant_name)
    
#     user_review_id[restaurant_name] = {}
#     review_json[restaurant_name] = {}
#     image_json[restaurant_name] = {}
    
#     try:
#         restaurant_classificaton = soup.find_all('span',attrs = {'class':'_3ocDE'})[0].text
#     except:
#         restaurant_classificaton = 'none'
#     print('식당 구분 : '+restaurant_classificaton)
#     print('----------------------------------------------')
    
#     try:
#         ul_review = soup.find('ul', attrs = {'class':'_1jVSG'})

#         one_review = ul_review.find_all('li', attrs = {'class':'_3FaRE'})
#         review_num = len(one_review) # 특정 식당의 리뷰 총 개수
#         print('리뷰 총 개수 : '+str(review_num))

#         for i in range(len(one_review)):

#             # user id
#             href = one_review[i].find_all(name='a', attrs={"class":"_6jx3q"})



#             for z in href:
#                 user_url=z.get('href')
#                 print('user_url =' + user_url)

#             # user code
#             user_code = re.findall(r"my/(\w+)", user_url)[0]
#             print('user_code = '+user_code)

#             # review 1개에 대한 id 만들기 
#             res_code = re.findall(r"restaurant/(\d+)", thisurl)[0]
#             review_id = str(res_code)+"_"+user_code
#             print('review_id = '+review_id)

#             # rating, 별점
#             try:
#                 rating = one_review[i].find('div', attrs = {'class':'_3-LAD'}).text
#                 #rating = pre_rating.find('span', attrs = {'class':'_1fvo3 Sv1wj'}).text
#                 print('rating = '+ rating)
#             except NoSuchElementException:
#                 rating=""
#                 print('rating = NaN')

#             # review 내용
#             try : 
#                 review_content = one_review[i].find('span', attrs = {'class':'WoYOw'}).text

#             except: # 리뷰가 없다면
#                 review_content = ""
#             print('리뷰 내용 : '+review_content)

#             #리뷰정보
#             # user_review_id
#             user_review_id[restaurant_name][user_code] = review_id

#             # review_json
#             review_json[restaurant_name][review_id] = review_content

#             # image_json
#             #image_json[restaurant_name][review_id] = img_url

#             # rating_df_list
#             naver_review = user_code, restaurant_name, rating, review_content
#             rating_list.append(naver_review)

#     except NoSuchElementException:
#             none_review = "네이버 리뷰 없음"
#             print(none_review)
#             review_num = 0
#             #리뷰정보 = restaurant_name, restaurant_classification, review_num, none_review

#             # rating_df_list
#             naver_review = user_code, restaurant_name, review_num, none_review
#             rating_list.append(naver_review)
            
            
#     print('\n')


# rating_df1 = pd.DataFrame(rating_list)
# rating_df1.columns = ['UserID','ItemID','Rating', 'Review']
# rating_df1.to_csv('네이버_0~27.csv', encoding='utf-8-sig')
# rating_df1


# rating_final=rating_df1
# rating_final['Rating']=[z.split('최근')[0]for z in rating_final['Rating']]

# rating_final['Rating']=[z.replace('별점', ' ') for z in rating_final['Rating']]

# rating_final.to_csv('연돈.csv', encoding='utf-8-sig')
# print(rating_final)