
from toimport import *

df=pd.read_excel('teamproject/kakao.xlsx')
df=df[:1]
df['naver_map_url'] = '' # 미리 url을 담을 column을 만들어줌

df['로']=[each_Address.split(' ')[2]for each_Address in df['업소주소']]
df['업소명']=df['로'] + ' '+ df['업소명']

# ## method1 
# ## '00로' 붙여서 url 검색하기

# # #크롬 드라이버 설정
chromedriver = '/Users/kimberlyjojohirn/Downloads/chromedriver' #Local jypyter
driver = webdriver.Chrome(chromedriver)

# for i, keyword in enumerate(df['업소명'].tolist()):
#     print("이번에 찾을 키워드 :", i, f"/ {df.shape[0]} 행", keyword)
keyword=df['업소명'][0]
try:
    naver_map_search_url = f'https://map.naver.com/v5/search/{keyword}/place' # 검색 url 만들기
    driver.get(naver_map_search_url) # 검색 url 접속, 즉 검색하기
    
    time.sleep(4) # 중요함
    cu = driver.current_url # 검색이 성공된 플레이스에 대한 개별 페이지
    
    res_code = re.findall(r"place/(\d+)", cu)
    final_url = 'https://pcmap.place.naver.com/restaurant/'+res_code[0]+'/review/visitor#'
    
    print(final_url)
    df['naver_map_url'][0]=final_url
    
except IndexError:
    df['naver_map_url'][0]= ''
    print('none')
         
df.to_csv('url_completed.csv', encoding = 'utf-8-sig')

# ## method2
# ## 그냥 업소명 검색하기 

# df=pd.read_excel('teamproject/kakao.xlsx')
# df['naver_map_url'] = '' # 미리 url을 담을 column을 만들어줌

# #크롬 드라이버 설정
# chromedriver = '/Users/kimberlyjojohirn/Downloads/chromedriver' #Local jypyter
# driver = webdriver.Chrome(chromedriver)

# for i, keyword in enumerate(df['업소명'].tolist()):
#     print("이번에 찾을 키워드 :", i, f"/ {df.shape[0]} 행", keyword)
    
#     try:
#         naver_map_search_url = f'https://map.naver.com/v5/search/{keyword}/place' # 검색 url 만들기
#         driver.get(naver_map_search_url) # 검색 url 접속, 즉 검색하기
        
#         time.sleep(4) # 중요함
#         cu = driver.current_url # 검색이 성공된 플레이스에 대한 개별 페이지
        
#         res_code = re.findall(r"place/(\d+)", cu)
#         final_url = 'https://pcmap.place.naver.com/restaurant/'+res_code[0]+'/review/visitor#'
        
#         print(final_url)
#         df['naver_map_url'][i]=final_url
        
#     except IndexError:
#         df['naver_map_url'][i]= ''
#         print('none')
         
# df.to_csv('url_completed_2.csv', encoding = 'utf-8-sig')

# ## method1 + method2 

df1=pd.read_csv('url_completed.csv', encoding = 'utf-8-sig')
# df2=pd.read_csv('url_completed_2.csv', encoding = 'utf-8-sig')
df1.drop(['Unnamed: 0', '업소명', '업소url', '로'],axis=1, inplace=True)
# df2.drop(['Unnamed: 0','업소url'],axis=1, inplace=True)
# df1['업소명']=df2['업소명']
df1.dropna()

# df_total=pd.concat([df1, df2])
# df_total.drop_duplicates(subset=['업소주소','naver_map_url'], keep='first', inplace=True)
# df_total.dropna(subset=['naver_map_url'], inplace=True)
# df_total.to_csv('url_completed_final.csv', encoding = 'utf-8-sig')
# df_total

df.to_csv('url_completed_final.csv', encoding = 'utf-8-sig')
df = pd.read_csv('url_completed_final.csv') #null값 처리 완료 데이터
print(df['업소명'])

# #크롬 드라이버 설정
# driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id
review_json = {} # 리뷰
image_json = {} # 이미지

# for i in range(len(df)):
for i in range(1):    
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
            naver_review = user_code, restaurant_name, review_num, none_review
            rating_list.append(naver_review)
            
            
    print('\n')



#크롬 드라이버 설정
driver = webdriver.Chrome(executable_path=r'/Users/kimberlyjojohirn/Downloads/chromedriver')

# 수집할 정보들
rating_list = [] # 평점
user_review_id = {} # 유저의 id 
review_json = {} # 리뷰
image_json = {} # 이미지

# for i in range(0,27):
for i in range(1):    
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
            naver_review = user_code, restaurant_name, 'NaN', none_review
            rating_list.append(naver_review)
            
            
    print('\n')

rating_df1 = pd.DataFrame(rating_list)
rating_df1.columns = ['UserID','ItemID','Rating', 'Review']
rating_df1.to_csv('네이버_0~27.csv', encoding='utf-8-sig')
rating_df1

#크롬 드라이버 설정
# driver = webdriver.Chrome(executable_path=r'C:/dev_python/Webdriver/chromedriver')

# # 수집할 정보들
# rating_list = [] # 평점
# user_review_id = {} # 유저의 id - 추천시스템에서는 필수
# review_json = {} # 리뷰
# image_json = {} # 이미지

# for i in range(29,478):
    
#     print('======================================================')
#     print(str(i)+'번째 식당')
    
#     # 식당 리뷰 개별 url 접속
#     driver.get(df['naver_map_url'][i])
#     thisurl = df['naver_map_url'][i]
#     time.sleep(2)
#     # 더보기 버튼 다 누르기
#     # 더보기 버튼 누르기까지 10개
#     # 더보기 버튼 누르면 10개 추가됨
#     while True:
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


# rating_df2 = pd.DataFrame(rating_list)
# rating_df2.columns = ['UserID','ItemID','Rating', 'Review']
# rating_df2.to_csv('네이버_29~49.csv', encoding='utf-8-sig')
# rating_df2


# rating_final=pd.concat([rating_df1, rating_df2])
# rating_final['Rating']=[z.split('최근')[0]for z in rating_final['Rating']]

# rating_final['Rating']=[z.replace('별점', ' ') for z in rating_final['Rating']]

# rating_final.to_csv('네이버리뷰크롤링_final.csv', encoding='utf-8-sig')
# rating_final


rating_final=rating_df1
rating_final['Rating']=[z.split('최근')[0]for z in rating_final['Rating']]

rating_final['Rating']=[z.replace('별점', ' ') for z in rating_final['Rating']]

rating_final.to_csv('연돈.csv', encoding='utf-8-sig')
print(rating_final)