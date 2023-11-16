**Reading excel file**
```
df=pd.read_excel(_Path_,sheet_name="_Name_",skiprows=_n_)
```
Writing excel file
``` 
df.to_excel("_Path_",sheet_name="_name_", index=False)
```
Creating pandas dataframe
``` 
df=pd.DataFrame(_list_)
```
Sorting values
``` 
Multiple columns
df=df.sort_values(by=['_column name_'],ascending=False)
Single column
df=df.sort_values('column name',ascending=False)
```
Filtering values:
```
#excluding a certain value

df=df[df["_Column Name_"]!=("_Certain Value_")] 
```
#including a list of values
``` 
df=df[df["_Column Name_"].isin(["a","b","c","d"])]
```
Making a dataframe unique
``` 
Unique_List=df["Report Legacy Key"].unique()
```
Count unique values in a dataframe
```
Unique_Values=df["Report Legacy Key"].nunique()
```
Make a number round
``` 
Rounded_Number=round(_Number_)
```
Convert text into integer
``` 
Integer=int(_Text_)
```
Convert integer to text for pandas dataframe
``` 
df = df['_Column_'].astype(str)
```
Input box
``` 
Answer=input(_"Question text"_)
```
If/else statement
``` 
If _Condition_:
     Operation
else:
     operation
``` 
Convert a set into list
``` 
New_list=list(_set_)
```
Take first n numbers from a regular list
```
Final_Unique_List = list[:_Number_]
```
Take first n numbers from a pandas df
``` 
df=df.head(_number_)
```
Insert a pivot table
``` 
Pivot_Table = df.pivot_table(
    values="_Column to sum_",
    index=["Row1", "Row2", "Row3", "Row4"],
    aggfunc="sum")
```
Convert pivot table to normal pandas dataframe
``` 
df = Pivot_Table.reset_index()
```
Convert pandas dataframe to normal list
``` 
df=df.values.tolist()
```
Initializing web browser
```
from selenium import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time

options = Options()
options.add_experimental_option("detach", True)
driver = webdriver.Edge(options=options)

# Open Google
driver.get("https://google.com")
driver.maximize_window()
time.sleep(5)
```
finding elements, sending keys
```
element=driver.find_element(By.XPATH, '#username-input')
element.send_keys("text")
Next_Button.click()
```
Dropping columns from df
```
df=df.drop(["Column A","Column B","Column C"],axis=1)
```
Resetting index and starting from 1
```
df=df.reset_index(drop=true)
df.index +=1
```
Get users home directory
```
import os
home_dir=os.path.expanduser("~")
```
Writing different df to single excel file, different sheets
```
with pd.ExcelWriter("_Path_",engine='openpyxl') as writer:
    df1.to_excel(writer,sheet_name="Deal Summary")
    df2.to_excel(writer,sheet_name="Upcoming Activities",index=False)
    df3.to_excel(writer,sheet_name="Pricing Models - Strategy",index=False)
    df4.to_excel(writer,sheet_name="Admin - Issues",index=False)
    df5.to_excel(writer,sheet_name="PTO",index=False)
```
