import pandas as pd

df = pd.read_csv('restaurant.csv',encoding='cp949')  
print(df.columns)
print(df[['번호','사업장명','좌표정보(x)','좌표정보(y)']])