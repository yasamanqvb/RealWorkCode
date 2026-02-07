import tkinter as tk
from tkinter import filedialog
import pandas as pd
from datetime import datetime
import sys
import os
from PIL import Image,ImageTk



# IMPORT DATA

print('Please Import Excel File')

root= tk.Tk()    
root.geometry('500x600')
root.title("Payment")
imge= Image.open("img.png")
photo=ImageTk.PhotoImage(imge)

lab=tk.Label(image=photo)
lab.pack()

label_0 = tk.Label(root, text="Data Team Payment", relief="solid", width=20, font=("arial", 19, "bold"))
label_0.place(x=90, y=190)


PayType = tk.StringVar()
PayCode = tk.StringVar()
MaxDays = tk.StringVar()
var_r = tk.StringVar()

label_2 = tk.Label(root, text="Your Code:", width=20, font=("bold", 10))
label_2.place(x=80, y=330)

entry_2 = tk.Entry(root, textvar=PayCode)
entry_2.place(x=240, y=330)

label_3 = tk.Label(root, text="Incentive Period :", width=20, font=("bold", 10))
label_3.place(x=5, y=450)

def getType ():
    global payment_type, payment_code, incentive_period, max_days
    payment_type = PayType.get()
    payment_code = PayCode.get()
    max_days = int(MaxDays.get())
    incentive_period = var_r.get()


r1 = tk.Radiobutton(root, text='Hourly', variable=var_r, value="Hourly").place(x=150, y=450)
r2 = tk.Radiobutton(root, text='Daily', variable=var_r, value="Daily").place(x=215, y=450)
r3 = tk.Radiobutton(root, text='Weekly', variable=var_r, value="Weekly").place(x=280, y=450)
r4 = tk.Radiobutton(root, text='3 Days', variable=var_r, value="3 Days").place(x=345, y=450)
r5 = tk.Radiobutton(root, text='4 Days', variable=var_r, value="4 Days").place(x=410, y=450)

label_4 = tk.Label(root, text="Payment Type :", width=20, font=("bold", 10))
label_4.place(x=75, y=270)

list1 = ['Incentive','Reactivation']
droplist = tk.OptionMenu(root, PayType, *list1)
PayType.set("Select Type")
droplist.config(width=15)
droplist.place(x=230, y=270)


label_5 = tk.Label(root, text="Max Days :", width=20, font=("bold", 10))
label_5.place(x=75, y=380)

list1 = ['1','2','3','4','5','6','7']
droplist = tk.OptionMenu(root, MaxDays, *list1)
MaxDays.set("x Days")
droplist.config(width=15)
droplist.place(x=230, y=380)

def getList ():
    global df_list
    
    print('Please Import List Excel File :-)')
    import_file_path = filedialog.askopenfilename()
    print('Importing...')
    print('Please Wait :)')  
    missing_values = ["n/a","na","--","nan",".","-","- ","_"]
    df_list = pd.read_excel (import_file_path, na_values = missing_values)
    print('File Imported')
    print('Please Import Rides Excel File :-)')
    
 
def getRide ():
    global df_ride
     
    import_file_path = filedialog.askopenfilename()
    print('Importing...')
    print('Please Wait :)')  
    missing_values = ["n/a","na","--","nan",".","-","- ","_"]
    df_ride = pd.read_excel (import_file_path, na_values = missing_values)
    print('File Imported')
    print('Please Import Scheme Excel File :-)')

def getScheme ():
    global df_scheme
    
    import_file_path = filedialog.askopenfilename()
    print('Importing...')
    print('Please Wait :)')  
    missing_values = ["n/a","na","--","nan",".","-","- ","_"]
    df_scheme = pd.read_excel (import_file_path, na_values = missing_values,skipinitialspace=True)
    print('File Imported')
    print('Click Run And Close The Importer Window')

Get_Type = tk.Button(root, text='Run', width=15, bg='green', fg='white', command=getType).place(x=200, y=550)
Get_List = tk.Button(root, text='Import List', width=15, bg='brown', fg='white', command=getList).place(x=70, y=500)
Get_Ride = tk.Button(root, text='Import Rides', width=15, bg='brown', fg='white', command=getRide).place(x=200, y=500)
Get_Scheme = tk.Button(root, text='Import Scheme', width=15, bg='brown', fg='white', command=getScheme).place(x=330, y=500)

root.mainloop()

def createFolder(directory):
    try:
        if not os.path.exists(directory):
            os.makedirs(directory)
    except OSError:
        print ('Error: Creating directory. ' +  directory)

today = datetime.today().strftime('%Y-%m-%d')
createFolder('./Payment_{} {} ({})/'.format(payment_type,incentive_period,today))

del Get_List
del Get_Ride
del Get_Scheme
del Get_Type

df_list.columns = df_list.columns.str.strip()
df_list['Type'] = df_list['Type'].str.strip()
df_list['Model'] = df_list['Model'].str.strip()
df_list['City Group'] = df_list['City Group'].str.strip()
df_list['Area Code'] = df_list['Area Code'].str.strip()

df_ride.columns = df_ride.columns.str.strip()


df_scheme.columns = df_scheme.columns.str.strip()
df_scheme['Type'] = df_scheme['Type'].str.strip()
df_scheme['Model'] = df_scheme['Model'].str.strip()
df_scheme['City Group'] = df_scheme['City Group'].str.strip()

df = df_list.merge(df_ride, how='left')


if payment_type=="Incentive":
        
    df['Target 1']=float('NaN')
    df['Target 2']=float('NaN')
    df['Reward 1']=float('NaN')
    df['Reward 2']=float('NaN')
    df['Limit']=float('NaN')
    df['Description']=float('NaN')
    
    Types = list(df['Type'].unique())
    Models = list(df['Model'].unique())
    City_Groups = list(df['City Group'].unique())
    Buckets = list(df['Bucket'].unique())
    Ways = list(df['Way'].unique())
    
    
    for Type in Types:
        for Model in Models:
            for city_g in City_Groups:
                for Bucket in Buckets:
                    for way in Ways:
                        df['Target 1'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Target 1'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Target 2'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Target 2'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Reward 1'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Reward 1'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Reward 2'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Reward 2'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Limit'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Limit'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Description'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Group']=='A')&(df['Way']==way)] = list(df_scheme['Description'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        
    
    df['Payment'] = float('NaN')
    
    df['Payment'][(df['Group']=='A')&(df['Model']=='Test')&(df['Rides']>=df['Target 1'])] = (df['Reward 1'])*(df['Rides']-df['Target 1']+1)
    df['Payment'][(df['Group']=='A')&(df['Model']=='Test')&(df['Rides']>=df['Limit'])] = (df['Reward 1'])*(df['Limit']-df['Target 1']+1)
    df['Payment'][(df['Group']=='A')&(df['Model']=='Normal')&(df['Rides']>=df['Target 1'])&(df['Rides']<df['Target 2'])] = df['Reward 1']
    df['Payment'][(df['Group']=='A')&(df['Model']=='Normal')&(df['Rides']>=df['Target 2'])] = df['Reward 2']
    
    Dual_Apper = df_scheme[df_scheme['App'].isna()==False]
    
    for i in range(len(Dual_Apper)):
        df['Payment'][(df['Type']==Dual_Apper.iloc[i]['Type'])&(df['City Group']==Dual_Apper.iloc[i]['City Group'])&(df['Model']==Dual_Apper.iloc[i]['Model'])&(df['Bucket']==Dual_Apper.iloc[i]['Bucket'])&(df['App'].isna()==False)] = (1-Dual_Apper.iloc[i]['App'])*df['Payment']
        df['Payment'][(df['Type']==Dual_Apper.iloc[i]['Type'])&(df['City Group']==Dual_Apper.iloc[i]['City Group'])&(df['Model']==Dual_Apper.iloc[i]['Model'])&(df['Bucket']==Dual_Apper.iloc[i]['Bucket'])&(df['App'].isna()==True)] = (1+Dual_Apper.iloc[i]['App'])*df['Payment']
    
    
    Update = df_scheme[df_scheme['Update'].isna()==False]
    
    for i in range(len(Update)):
        df['Payment'][(df['Type']==Update.iloc[i]['Type'])&(df['City Group']==Update.iloc[i]['City Group'])&(df['Model']==Update.iloc[i]['Model'])&(df['Bucket']==Update.iloc[i]['Bucket'])&(df['Update'].isna()==False)] = (1+Update.iloc[i]['Update'])*df['Payment']



elif payment_type=="Reactivation":
    
    df['Target 1']=float('NaN')
    df['Target 2']=float('NaN')
    df['Target 3']=float('NaN')
    df['Reward 1']=float('NaN')
    df['Reward 2']=float('NaN')
    df['Reward 3']=float('NaN')
    df['Limit']=float('NaN')
    df['Description']=float('NaN')
    
    Types = list(df['Type'].unique())
    Models = list(df['Model'].unique())
    City_Groups = list(df['City Group'].unique())
    Buckets = list(df['Bucket'].unique())
    Ways = list(df['Way'].unique())
    
    for Type in Types:
        for Model in Models:
            for city_g in City_Groups:
                for Bucket in Buckets:
                    for way in Ways:
                        df['Target 1'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Target 1'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Target 2'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Target 2'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Target 3'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Target 3'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Reward 1'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Reward 1'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Reward 2'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Reward 2'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Reward 3'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Reward 3'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Limit'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Way']==way)] = list(df_scheme['Limit'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        df['Description'][(df['Type']==Type)&(df['Model']==Model)&(df['City Group']==city_g)&(df['Bucket']==Bucket)&(df['Group']=='A')&(df['Way']==way)] = list(df_scheme['Description'][(df_scheme['Type']==Type)&(df_scheme['Model']==Model)&(df_scheme['City Group']==city_g)&(df_scheme['Bucket']==Bucket)&(df_scheme['Way']==way)])
                        
    
    df['Payment'] = float('NaN')
    
    df['Payment'][(df['Group']=='A')&(df['Model']=='Test')&(df['Rides']>=df['Target 1'])] = (df['Reward 1'])*(df['Rides']-df['Target 1']+1)
    df['Payment'][(df['Group']=='A')&(df['Model']=='Test')&(df['Rides']>=df['Limit'])] = (df['Reward 1'])*(df['Limit']-df['Target 1']+1)
    df['Payment'][(df['Group']=='A')&(df['Model']=='Normal')&(df['Rides']>=df['Target 1'])&(df['Rides']<df['Target 2'])] = df['Reward 1']
    df['Payment'][(df['Group']=='A')&(df['Model']=='Normal')&(df['Rides']>=df['Target 2'])&(df['Rides']<df['Target 3'])] = df['Reward 2']
    df['Payment'][(df['Group']=='A')&(df['Model']=='Normal')&(df['Rides']>=df['Target 3'])] = df['Reward 3']
    
    Dual_Apper = df_scheme[df_scheme['App'].isna()==False]
    
    for i in range(len(Dual_Apper)):
        df['Payment'][(df['Type']==Dual_Apper.iloc[i]['Type'])&(df['City Group']==Dual_Apper.iloc[i]['City Group'])&(df['Model']==Dual_Apper.iloc[i]['Model'])&(df['Bucket']==Dual_Apper.iloc[i]['Bucket'])&(df['App'].isna()==False)] = (1-Dual_Apper.iloc[i]['App'])*df['Payment']
        df['Payment'][(df['Type']==Dual_Apper.iloc[i]['Type'])&(df['City Group']==Dual_Apper.iloc[i]['City Group'])&(df['Model']==Dual_Apper.iloc[i]['Model'])&(df['Bucket']==Dual_Apper.iloc[i]['Bucket'])&(df['App'].isna()==True)] = (1+Dual_Apper.iloc[i]['App'])*df['Payment']

    Update = df_scheme[df_scheme['Update'].isna()==False]
    
    for i in range(len(Update)):
        df['Payment'][(df['Type']==Update.iloc[i]['Type'])&(df['City Group']==Update.iloc[i]['City Group'])&(df['Model']==Update.iloc[i]['Model'])&(df['Bucket']==Update.iloc[i]['Bucket'])&(df['Update'].isna()==False)] = (1+Update.iloc[i]['Update'])*df['Payment']

df_win = df[['ID','Phone','Rides','Payment','Area Code','Type','Model','City Group','Bucket','App','Description','Way']][df['Payment'].isna()==False]
### CODE
df_win['Code'] = df_win['Area Code']+"_"+df_win['Type']+"_"+df_win['Model']+"_"+df_win['Bucket']+"_{}".format(payment_code)
df_win.sort_values(["Code","ID"], axis=0, ascending=True, inplace=True) 
df_win['Today Date'] = today
df_win['Payment Type'] = payment_type
clist = ['Today Date','Phone','ID','Rides','Payment','Description','Area Code','Payment Type','Code','Type','Model','Bucket','City Group','App','Way']
df_win = df_win[clist]
df_win.reset_index(drop=True, inplace=True)
###############################################################################



Table_Drivers = df['ID'].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).count()
Table_Drivers = Table_Drivers.reset_index()
Table_Drivers.rename(columns={"ID":"Drivers"}, inplace=True)


Table_Rides = df['Rides'].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).sum()
Table_Rides = Table_Rides.reset_index()

Table = pd.merge(Table_Drivers,Table_Rides,how='outer',on=['Type','Model','City Group','Group','Bucket','Way'])

Table_Booking = df['ID'][df['Rides'].isna()==False].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).count()
Table_Booking = Table_Booking.reset_index()
Table_Booking.rename(columns={"ID":"Booking Drivers"}, inplace=True)

Table = pd.merge(Table,Table_Booking,how='outer',on=['Type','Model','City Group','Group','Bucket','Way'])


Table_Winners = df['ID'][df['Payment'].isna()==False].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).count()
Table_Winners = Table_Winners.reset_index()
Table_Winners.rename(columns={"ID":"Winners"}, inplace=True)
Table_Winners.set_index('Group',inplace=True)

Table = pd.merge(Table,Table_Winners,how='outer',on=['Type','Model','City Group','Group','Bucket','Way'])

Table_Cost = df['Payment'][df['Payment'].isna()==False].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).sum()/100000
Table_Cost = Table_Cost.reset_index()
Table_Cost.rename(columns={"Payment":"Total Cost"}, inplace=True)
Table_Cost.set_index('Group',inplace=True)

Table = pd.merge(Table,Table_Cost,how='outer',on=['Type','Model','City Group','Group','Bucket','Way'])


if (payment_type=="Incentive"):
    DAYS = ["Day {}".format(i) for i in range(1,max_days+1)]
    Table_Avg_BD = df[DAYS].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).sum()
    Table_Avg_BD['Drivers'] = df['ID'].groupby([df['Type'],df['Model'],df['City Group'],df['Group'],df['Bucket'],df['Way']]).count()
    Table_Avg_BD = Table_Avg_BD.reset_index()
    if (incentive_period=="Daily")|(incentive_period=="Hourly"):
        Table_Avg_BD['Average Booking/BD On Bucketing Days'] = (Table_Avg_BD[DAYS].sum(axis=1))/(max_days*Table_Avg_BD['Drivers'])
    else:
        Table_Avg_BD['Average Booking/BD On Bucketing Days'] = (Table_Avg_BD[DAYS].sum(axis=1))/(Table_Avg_BD['Drivers'])
    for i in range(1,max_days+1):
        del Table_Avg_BD["Day {}".format(i)] 
    del Table_Avg_BD['Drivers']


Table = pd.merge(Table,Table_Avg_BD,how='outer',on=['Type','Model','City Group','Group','Bucket','Way'])


Table['Conversion 1'] = float('NaN') 
Table['Conversion 1'][Table['Group']=='A'] = Table['Winners']/Table['Drivers']

Table['Conversion 2'] = float('NaN') 
Table['Conversion 2'][Table['Group']=='A'] = Table['Winners']/Table['Booking Drivers']


SCHEME = Table
SCHEME.set_index(['Type','Model','City Group','Bucket','Way'],inplace=True,drop=True)
SCHEME = Table.pivot(columns='Group')

del SCHEME[("Conversion 1","B")]
del SCHEME[("Conversion 2","B")]
del SCHEME[("Winners","B")]
del SCHEME[("Total Cost","B")]

SCHEME[('Booking/BD Actual','A')] = float("NaN")
SCHEME[('Booking/BD Actual','A')] = SCHEME[('Rides','A')]/SCHEME[('Booking Drivers','A')]
SCHEME[('Booking/BD Actual','B')] = float("NaN")
SCHEME[('Booking/BD Actual','B')] = SCHEME[('Rides','B')]/SCHEME[('Booking Drivers','B')]

if (payment_type=="Incentive"):
    SCHEME[("Incremental New","")] = float("NaN")
    SCHEME[("Incremental New","")] = SCHEME[("Drivers","A")] * ( (SCHEME[("Rides","A")]/SCHEME[("Drivers","A")]) - (SCHEME[("Rides","B")] / SCHEME[("Drivers","B")] / SCHEME[("Average Booking/BD On Bucketing Days","B")]) * (SCHEME[("Average Booking/BD On Bucketing Days","A")]) )
    SCHEME[("Cost/Incr New","")] = float("NaN")
    SCHEME[("Cost/Incr New","")] = SCHEME[("Total Cost","A")] / SCHEME[("Incremental New","")]

SCHEME[("Incremental Old","")] = float("NaN")
SCHEME[("Incremental Old","")] = SCHEME[("Drivers","A")] * ( (SCHEME["Rides","A"] / SCHEME["Drivers","A"]) - (SCHEME["Rides","B"] / SCHEME["Drivers","B"]) )
SCHEME[("Cost/Incr Old","")] = float("NaN")
SCHEME[("Cost/Incr Old","")] = SCHEME[("Total Cost","A")] / SCHEME[("Incremental Old","")]

if (payment_type=="Incentive"):
    clist = [("Drivers","A"),("Drivers","B"),("Average Booking/BD On Bucketing Days","A"),("Average Booking/BD On Bucketing Days","B"),("Booking/BD Actual","A"),("Booking/BD Actual","B"),("Incremental New",""),("Rides","A"),("Rides","B"),("Incremental Old",""),("Booking Drivers","A"),("Booking Drivers","B"),("Winners","A"),("Total Cost","A"),("Cost/Incr Old",""),("Cost/Incr New",""),("Conversion 1","A"),("Conversion 2","A")]
    SCHEME = SCHEME[clist]
    SCHEME.reset_index(drop=False, inplace=True)


if (payment_type=="Reactivation"):
    clist = [("Drivers","A"),("Drivers","B"),("Booking/BD Actual","A"),("Booking/BD Actual","B"),("Rides","A"),("Rides","B"),("Incremental Old",""),("Booking Drivers","A"),("Booking Drivers","B"),("Winners","A"),("Total Cost","A"),("Cost/Incr Old",""),("Conversion 1","A"),("Conversion 2","A")]
    SCHEME = SCHEME[clist]
    SCHEME.reset_index(drop=False, inplace=True)




df.sort_values(["ID"], axis=0, ascending=True, inplace=True)
df.reset_index(drop=False, inplace=True) 
SCHEME.sort_values(["City Group", "Type", "Model", "Bucket","Way"], axis=0, ascending=True, inplace=True) 

scrript_path = os.path.dirname(os.path.realpath(sys.argv[0]))

df.to_excel(r'{}\Payment_{} {} ({})\Data.xlsx'.format(scrript_path,payment_type,incentive_period,today), sheet_name='Data')
df_win.to_excel(r'{}\Payment_{} {} ({})\Winners.xlsx'.format(scrript_path,payment_type,incentive_period,today), sheet_name='Winners')
SCHEME.to_excel(r'{}\Payment_{} {} ({})\Table.xlsx'.format(scrript_path,payment_type,incentive_period,today), sheet_name='Table')




Table_Drivers_City = df['ID'].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).count()
Table_Drivers_City = Table_Drivers_City.reset_index()
Table_Drivers_City.rename(columns={"ID":"Drivers"}, inplace=True)


Table_Rides_City = df['Rides'].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).sum()
Table_Rides_City = Table_Rides_City.reset_index()

Table_City = pd.merge(Table_Drivers_City,Table_Rides_City,how='outer',on=['Type','Area Code','Group','Model','Bucket'])

Table_Booking_City = df['ID'][df['Rides'].isna()==False].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).count()
Table_Booking_City = Table_Booking_City.reset_index()
Table_Booking_City.rename(columns={"ID":"Booking Drivers"}, inplace=True)

Table_City = pd.merge(Table_City,Table_Booking_City,how='outer',on=['Type','Area Code','Group','Model','Bucket'])


Table_Winners_City = df['ID'][df['Payment'].isna()==False].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).count()
Table_Winners_City = Table_Winners_City.reset_index()
Table_Winners_City.rename(columns={"ID":"Winners"}, inplace=True)
Table_Winners_City.set_index('Group',inplace=True)

Table_City = pd.merge(Table_City,Table_Winners_City,how='outer',on=['Type','Area Code','Group','Model','Bucket'])

Table_Cost_City = df['Payment'][df['Payment'].isna()==False].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).sum()/100000
Table_Cost_City = Table_Cost_City.reset_index()
Table_Cost_City.rename(columns={"Payment":"Total Cost"}, inplace=True)
Table_Cost_City.set_index('Group',inplace=True)

Table_City = pd.merge(Table_City,Table_Cost_City,how='outer',on=['Type','Area Code','Group','Model','Bucket'])


if (payment_type=="Incentive"):
    DAYS = ["Day {}".format(i) for i in range(1,max_days+1)]
    Table_Avg_BD_City = df[DAYS].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).sum()
    Table_Avg_BD_City['Drivers'] = df['ID'].groupby([df['Type'],df['Area Code'],df['Group'],df['Model'],df['Bucket']]).count()
    Table_Avg_BD_City = Table_Avg_BD_City.reset_index()
    if (incentive_period=="Daily")|(incentive_period=="Hourly"):
        Table_Avg_BD_City['Average Booking/BD On Bucketing Days'] = (Table_Avg_BD_City[DAYS].sum(axis=1))/(max_days*Table_Avg_BD_City['Drivers'])
    else:
        Table_Avg_BD_City['Average Booking/BD On Bucketing Days'] = (Table_Avg_BD_City[DAYS].sum(axis=1))/(Table_Avg_BD_City['Drivers'])
    for i in range(1,max_days+1):
        del Table_Avg_BD_City["Day {}".format(i)] 
    del Table_Avg_BD_City['Drivers']


Table_City = pd.merge(Table_City,Table_Avg_BD_City,how='outer',on=['Type','Area Code','Group','Model','Bucket'])





DAILY = Table_City
DAILY.set_index(['Type','Area Code','Model','Bucket'],inplace=True,drop=True)
DAILY = Table_City.pivot(columns='Group')

#del DAILY[("Conversion 1","B")]
#del DAILY[("Conversion 2","B")]
del DAILY[("Winners","B")]
del DAILY[("Total Cost","B")]



if (payment_type=="Incentive"):
    DAILY[("Incremental New","")] = float("NaN")
    DAILY[("Incremental New","")] = DAILY[("Drivers","A")] * ( (DAILY[("Rides","A")]/DAILY[("Drivers","A")]) - (DAILY[("Rides","B")] / DAILY[("Drivers","B")] / DAILY[("Average Booking/BD On Bucketing Days","B")]) * (DAILY[("Average Booking/BD On Bucketing Days","A")]) )
#    DAILY[("Cost/Incr New","")] = float("NaN")
#    DAILY[("Cost/Incr New","")] = DAILY[("Total Cost","A")] / DAILY[("Incremental New","")]

DAILY[("Incremental Old","")] = float("NaN")
DAILY[("Incremental Old","")] = DAILY[("Drivers","A")] * ( (DAILY["Rides","A"] / DAILY["Drivers","A"]) - (DAILY["Rides","B"] / DAILY["Drivers","B"]) )
#DAILY[("Cost/Incr Old","")] = float("NaN")
#DAILY[("Cost/Incr Old","")] = DAILY[("Total Cost","A")] / DAILY[("Incremental Old","")]
#DAILY.reset_index(drop=False, inplace=True)
#del DAILY['Bucket']

DAILY = DAILY.groupby(level=[0,1,2]).sum()
#DAILY.index = DAILY.index.droplevel(-1)
if (payment_type=="Incentive"):
    DAILY[("Cost/Incr New","")] = float("NaN")
    DAILY[("Cost/Incr New","")] = DAILY[("Total Cost","A")] / DAILY[("Incremental New","")]
    
DAILY[("Cost/Incr Old","")] = float("NaN")
DAILY[("Cost/Incr Old","")] = DAILY[("Total Cost","A")] / DAILY[("Incremental Old","")]

DAILY['Conversion 1'] = float('NaN') 
DAILY['Conversion 1'] = DAILY['Winners','A']/DAILY[('Drivers','A')]

DAILY['Conversion 2'] = float('NaN') 
DAILY['Conversion 2'] = DAILY['Winners','A']/DAILY[('Booking Drivers','A')]

#del DAILY[("Conversion 1","B")]
#del DAILY[("Conversion 2","B")]

DAILY[('Booking/BD Actual','A')] = float("NaN")
DAILY[('Booking/BD Actual','A')] = DAILY[('Rides','A')]/DAILY[('Booking Drivers','A')]
DAILY[('Booking/BD Actual','B')] = float("NaN")
DAILY[('Booking/BD Actual','B')] = DAILY[('Rides','B')]/DAILY[('Booking Drivers','B')]

if (payment_type=="Incentive"):
    clist = [("Drivers","A"),("Drivers","B"),("Average Booking/BD On Bucketing Days","A"),("Average Booking/BD On Bucketing Days","B"),("Booking/BD Actual","A"),("Booking/BD Actual","B"),("Incremental New",""),("Rides","A"),("Rides","B"),("Incremental Old",""),("Booking Drivers","A"),("Booking Drivers","B"),("Winners","A"),("Total Cost","A"),("Cost/Incr Old",""),("Cost/Incr New",""),("Conversion 1",""),("Conversion 2","")]
    DAILY = DAILY[clist]
    DAILY.reset_index(drop=False, inplace=True)


if (payment_type=="Reactivation"):
    clist = [("Drivers","A"),("Drivers","B"),("Booking/BD Actual","A"),("Booking/BD Actual","B"),("Rides","A"),("Rides","B"),("Incremental Old",""),("Booking Drivers","A"),("Booking Drivers","B"),("Winners","A"),("Total Cost","A"),("Cost/Incr Old",""),("Conversion 1",""),("Conversion 2","")]
    DAILY = DAILY[clist]
    DAILY.reset_index(drop=False, inplace=True)



DAILY.to_excel(r'{}\Payment_{} {} ({})\Daily.xlsx'.format(scrript_path,payment_type,incentive_period,today), sheet_name='Table')



























































































































