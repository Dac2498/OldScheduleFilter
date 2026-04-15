import os
import pandas
from datetime import datetime
import warnings
import xlsxwriter
from win32com import client
from pdf2image import convert_from_path



warnings.filterwarnings("ignore")


workingPath = ""

print("                      .=##=                       \n"+
      "                      .=##=                       \n"+
      "                      .=##=                       \n"+
      "                      .=##=                       \n"+
      "              .:::..  .=##=   ..::..              \n"+
      "              .-###-. .=##=  .-##*-.              \n"+
      "               .-###-..=##=..-###:.               \n"+
      "                .:###-.:--:.=##*:.                \n"+
      "                  .*##=.  .=##*.                  \n"+
      "                  .:*##=..=##*..                  \n"+
      "                    .*##==##*..                   \n"+
      "            .-----.. .+####=. ..-----..           \n"+
      "            .:*###*:. .+##=...:*###*:.            \n"+
      "              .=####=. .+=. .=####=..             \n"+
      "               .:*###*:.  .:*###*:                \n"+
      "                 .=####-..=####=..                \n"+
      "                  .:*###**###*:.                  \n"+
      "                    .=######=.                    \n"+
      "                     .:*##*:.                     \n"+
      "                      :*##*:.                     \n"+
      "                      :*##*:.                     \n"+
      "                      :*##*:.                     \n"+
      "                      :*##*:.                     \n"+
      "                      :*##*:                      \n"+
      "                      :*##*:                     \n")

print("DisFilterV1.2 -Clear. Published 10/24/24.\nWritten by Drew Campbell.\n\n")

def main():
    valid = None
    state = 0
    path = initialize_path()
    folder = path[2]
    for filename in os.listdir(folder):
        file_path = os.path.join(folder, filename)
        try:
            if os.path.isfile(file_path) or os.path.islink(file_path):
                os.unlink(file_path)
            elif os.path.isdir(file_path):
                shutil.rmtree(file_path)
        except Exception as e:
            print('Failed to delete %s. Reason: %s' % (file_path, e))
    print("folder cleared at:", folder,"\n")
            
    while valid is None:        
        
        print("25LiveFile:")
        sourceName25Live = choose_file(path[3],"(25Live)")
        csvFile25 = convert(path[3],sourceName25Live)
        print("BannerFile:")
        sourceNameBanner = choose_file(path[1],"(Banner)")
        csvFileBan = convert(path[1],sourceNameBanner)
        while True:
            index = input("\nEnter the Floor number you want to export.\n")
            if index.isdigit():
                index = eval(index)
                
                if index <= 3 and index > 0 :
                    floor = index
                    break
                else:
                    print("invalid response, try again\n")
            else:
                print("invalid response, try again\n")
        fileOut25 = manipulate(csvFile25,floor)
        fileOutBan = manipulate(csvFileBan,floor)
        fileOut = combine(fileOut25,fileOutBan)
        valid = fileOut[0]
    state = saveOut(fileOut,path[2],fileOut25[1],fileOut25[2],sourceName25Live)
    if state[0] == 1:
        prettyUp(state[1])
    out(state[0])

def prettyUp(path):
    import pandas.io.formats.excel
    pandas.io.formats.excel.ExcelFormatter.header_style = None

    data = pandas.read_csv(path)

    dirPath = os.path.split(path)[0]
    name = os.path.split(path)[1]
    name = name.split(".")[0]

    writer = pandas.ExcelWriter((dirPath + "\\(Styled)" + name + ".xlsx"), engine = "xlsxwriter")
    data.to_excel(writer, sheet_name = "Sheet1", index = False)
    print("Styled sheet created in results folder named:\n","(Styled)" + name + ".xlsx")

    #style
    #sty = {'bg_color': '#FFC7CE',
           #'font_color': '#9C0006',
           #'border' : 1,
           #'align' : 'center'}
        
    #define writer
    workbook = writer.book
    worksheet = writer.sheets["Sheet1"]

    time_format = workbook.add_format({
        'align': 'center',
        'bg_color': '#D9D9D9',
        'right': 2,
        'left': 2,
        'font':'Lucida Bright',
        'font_size':10,
        
        'border_color':'#939598'})
    
    class_format = workbook.add_format({
        'align': 'center',
        'bg_color': '#D9D9D9',
        'right': 2,
        'left': 2,
        'font':'Lucida Bright',
        'font_size':14,
        'bold':True,
        'border_color':'#939598'})
    none_format = workbook.add_format({
        'align': 'center',
        'bg_color': 'FFFFFF',
        'right': 2,
        'left': 2,
        'font':'Lucida Bright',
        'font_size':10,
        'border_color':'FFFFFF'})
    
    room_format = workbook.add_format({
        'align': 'center',
        'bg_color': '#D9D9D9',
        'right': 2,
        'left': 2,
        'bottom':2,
        'font':'Lucida Bright',
        'font_size':10,
        'border_color':'#939598'})
    
    title_format = workbook.add_format({
        'align': 'center',
        'bg_color': '#006648',
        'border': 2,
        'font':'Lucida Bright',
        'font_size':16,
        'font_color':'FFFFFF',
        'bold':True,
        'border_color':'#000000'})
    

 
    worksheet.set_column(0, 4,34, none_format)
        #apply style
    for col in range(5):
        worksheet.write(0,col,list(data)[col],title_format)
        
        for row in range(len(data)):
            match row%3:
                case 0:
                    finFormat = time_format
                case 1:
                    finFormat = class_format
                case 2:
                    finFormat = room_format   
            
            if str(data.iloc[row,col]) != "nan":
                cellVal = str(data.iloc[row,col])
            else:
                cellVal = None
                finFormat = none_format

            worksheet.write(row+1,col,cellVal,finFormat)



  

    writer.close()
    print("Style applied.")
    # Convert into PDF File 
    excel = client.Dispatch("Excel.Application")
    sheets = excel.Workbooks.Open(dirPath + "\\(Styled)" + name + ".xlsx")
    work_sheets = sheets.Worksheets[0]
    work_sheets.PageSetup.Zoom = False
    work_sheets.PageSetup.FitToPagesTall = 1
    work_sheets.PageSetup.FitToPagesWide = 1
    work_sheets.PageSetup.TopMargin = 0
    work_sheets.PageSetup.BottomMargin = 0
    work_sheets.PageSetup.LeftMargin = 0
    work_sheets.PageSetup.RightMargin = 0
    work_sheets.PageSetup.CenterHorizontally = True
    work_sheets.PageSetup.CenterVertically = True
    work_sheets.PageSetup.Orientation = 2
    work_sheets.PageSetup.PaperSize = 5

  
    
    work_sheets.ExportAsFixedFormat(0, dirPath + "\\(PDF)" + name + ".pdf",IgnorePrintAreas=True) 
    print("PDF Created.")
    excel.quit()
    refPath = dirPath.replace("2_Results","zz_Information")
    refPath += "\\poppler-24.08.0\\Library\\bin"

    #convert into JPG
    image = convert_from_path( dirPath + "\\(PDF)" + name + ".pdf", poppler_path = refPath, size = (3840,2160))
    image[0].save( dirPath + "\\(JPEG 4k)" + name + ".jpg",'JPEG')
    print("Image Created.")
    
def initialize_path():
    #get path to folder dynamically.
    # determine input file folder path
    #determine output file folder path
    workingPath = (os.path.abspath(os.getcwd()))
    dirPath = os.path.split(workingPath)[0]
    inFol1 = dirPath+"\\1_File_to_Change(Banner)"
    inFol2 = dirPath+"\\1_File_to_Change(25Live)"
    outFol = dirPath+"\\2_Results"
    print("Folder Directory located at:\n"+dirPath+"\n")
   



    return dirPath,inFol1,outFol,inFol2



# Load file into program
    #Scan Import folder. offer choice if multiple options.
def choose_file(inputFilePath,fol):
    allowedFileTypes = ["xlsx","xls","csv"]

    while True:    
        listOfFiles = os.listdir(inputFilePath)
        holderList = []

        #Weed out inconpatible files
        for i in range(len(listOfFiles)):
            splList = listOfFiles[i].split(".")
            if splList[1]in allowedFileTypes:
                holderList.append(listOfFiles[i])

        listOfFiles = holderList

        
        #determine how many files. if 0, throw error

        if len(listOfFiles)==0:
            input("No convertable files in 1_File_to_Change"+fol+". Please put your file in the folder.\nPress Enter to Continue...\n")
        #if one, convert it.    
        elif len(listOfFiles) == 1:
            print("File to convert is: ", listOfFiles[0],"\n")
            return(listOfFiles[0])
        #if multiple, prompt user choice.
        elif len(listOfFiles) >1 :
            print("Multiple files found. Which would you like to use?\n")
            for i in range(len(listOfFiles)):
                print(i+1,": ",listOfFiles[i])
            
            while True:
                index = input("Enter number and press Enter...\n")
                if index.isdigit():
                    index = eval(index)
                    
                    if index <= len(listOfFiles) and index > 0 :
                        print("\nFile to convert is: ", listOfFiles[index-1])
                        return listOfFiles[index-1]
                    else:
                        print("invalid response, try again\n")
                else:
                    print("invalid response, try again\n")
           

    


# Convert file to appropriate type
def convert(folderPath,fileName):
    extension = fileName.split(".")[1]

    if extension == "csv":
        print("File already in .csv format.\n")
        return pandas.read_csv(folderPath+"\\"+fileName).to_csv()
    else:
        print("File in Excel Format. Converting to csv.\n")
        return pandas.read_excel(folderPath+"\\"+fileName, sheet_name="Sheet1").to_csv()

        
# manipulate data
def manipulate(data,index):
    floor = 1
    outList = []
    dayLists = [[],[],[],[],[]]
    weekRange = ""
    #verify file
    if "2024" not in data:
        input("This file doesn't seem like a 25Live export. Please verify the file.\nPress Enter to Continue...")
        return None,"",index
    else:

        #split csv into array for manip.
        lineList = data.split("\n")
        #sort into 5 day lists, one for each day
        for i in range(len(lineList)-1):
            lineList[i]=lineList[i].replace("\r","")
            lineList[i]=lineList[i].split(",")
            lineList[i].pop(0)
            dayLists[0].append(lineList[i][0])
            dayLists[1].append(lineList[i][1])
            dayLists[2].append(lineList[i][2])
            dayLists[3].append(lineList[i][3])
            dayLists[4].append(lineList[i][4])

        #remove white space in random places
        weekRange = dayLists[0][0].replace(" ","")

        
        for day in range(len(dayLists)):
            
            dayLists[day].pop(0)
            holder=[]
            for item in range(len(dayLists[day])):
                if dayLists[day][item] == "":
                    holder.append(item)
            holder.reverse()       
            for i in range(len(holder)):
                dayLists[day].pop(holder[i])
 
        #choose floor

        #Make changes to data as needed

                #validate data
            validate = False
            while validate == False:
                for x in range(1,len(dayLists[day])):
                    #check room. if multiple, add to room line, then break and restart the loop

                    if x%3 == 1:

                        if "HA" in dayLists[day][x]:

                            dayLists[day][x-1] = dayLists[day][x-1]+" & "+dayLists[day][x]

                            dayLists[day].pop(x)

                            
                            break
                        
                    if x == len(dayLists[day])-1:

                        validate = True
                    
            

        for i in range(len(dayLists)):
            holder = []
            extra = []
            for j in range(1,len(dayLists[i])):
                
                
                if j%3 == 1:
                    #this is the line with times
                    x=1

                elif j%3 ==2:
                    #this is the line with classes
                    dayLists[i][j] = dayLists[i][j][:8]

                else:
                    #this is the line with location
                    if ("JHALL "+ str(index)) not in dayLists[i][j]:
                        holder.append(j)
            
            holder.reverse()       
            for k in range(len(holder)):
                dayLists[i].pop(holder[k])
                dayLists[i].pop(holder[k]-1)
                dayLists[i].pop(holder[k]-2)
            if dayLists[i][0].endswith(":00"):
                dayLists[i][0] = dayLists[i][0].replace(" 01:00:00","")
                
                dayLists[i][0] = datetime.strptime(dayLists[i][0], '%Y-%m-%d').strftime('%A (%b %d)')
       
        return(dayLists,weekRange,index)
            
               
def combine(live,ban):
    #data format (data,weekRange,index)
    
    data = [[],[],[],[],[]]
    liveD = live[0]
    banD = ban[0]


    for i in range(5):
        liveHold = []
        #bring in date info
        data[i].append(liveD[i][0])
        liveD[i].pop(0)
        banD[i].pop(0)



        
        for j in range(len(liveD[i])):
            if j%3 ==0:
                liveHold=liveD[i][j].split("-")
                
#TODO: CHANG TO FORLOOP
                k=0
                while k < len(banD[i]):
                    if k%3 ==0:
                        hold=banD[i][k].split("-")
                        liveTime =datetime.strptime(liveHold[0],"%I:%M %p")
                        banTime = datetime.strptime(hold[0],"%I:%M %p")
        

                        if liveTime<=banTime:

                           banD[i].insert(k,liveD[i][j+2])
                           banD[i].insert(k,liveD[i][j+1])
                           banD[i].insert(k,liveD[i][j])
                            
                           break
                        else:
                            pass

                    k+=1
        for ele in range(len(banD[i])):
            data[i].append(banD[i][ele])
                    
    return(data)
                         

        

        
    
    outList = [data,live[1],live[2]]
        #for j in range(len(live[

    
        

    #for i in range(len(ban))

    
def saveOut(data,path,val,floor,fName):
    # Export file
    if data is not None:
        fileName = str(datetime.now().time()).replace(".","")
        fileName = fileName.replace(" ","")
        fileName = fileName.replace(":","")
        #delete results folder
        filePath = val+"(Floor"+str(floor)+")"+fileName+".csv"
        print("Csv created in results folder named:\n",filePath)
        data = pandas.DataFrame(data)
        data = data.transpose()
        data.to_csv(path+"\\"+filePath,index = False,header=False)
        return 1,path+"\\"+filePath
    return 0,0




def out(state):
    if state == 0:
        print("File failed conversion. Please try again.")
        main()

    input("\n\n...Conversion complete. Files located in Results folder and input filed deleted.\nWARNING\n"+
          " Results folder will be cleared once the program runs again.\n"+
          " please copy the files needed from the results folder.\n"+
          " Double-click Run.bat to run the program again.\n\n Press enter to close...")
    
    
    
        

main()
