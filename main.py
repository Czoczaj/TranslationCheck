import pandas as pd
import xml.etree.ElementTree as ET
import docx
import zipfile
from striprtf.striprtf import rtf_to_text
from os import walk
import openai

apiKey = "Wouldn't ya like to know?"
###UNPACK FILES###

def unpackTradosFormat2(filePath):
    tree = ET.parse(filePath)
    
    fileRoot = tree.getroot()

    translatedDict = {}
    for i in fileRoot.iter("{urn:oasis:names:tc:xliff:document:1.2}mrk"):
        if(i.attrib["mid"].isdigit()):
            if(not int(i.attrib["mid"]) in list(translatedDict.keys())):
                translatedDict[int(i.attrib["mid"])] = {"source":i.text, "target":""}
            else:
                translatedDict[int(i.attrib["mid"])]["target"] = i.text

    return translatedDict

def unpackTrados(filePath):
    tree = ET.parse(filePath)
    
    fileRoot = tree.getroot()

    translatedDict = {}

    for i in fileRoot.iter("{urn:oasis:names:tc:xliff:document:1.2}seg-source"):
        for child in i:
            translatedDict[int(child.attrib["mid"])] = {"source":child.text, "target":""}


    for i in fileRoot.iter("{urn:oasis:names:tc:xliff:document:1.2}target"):
        for child in i:
            translatedDict[int(child.attrib["mid"])]["target"] = child.text

    return translatedDict

def unpackMq(filePath):
    with zipfile.ZipFile(filePath, "r") as zipRef:
        zipRef.extract("document.mqxliff","./mqUnpackDirectory")
    
    tree = ET.parse("./mqUnpackDirectory/document.mqxliff")

    fileRoot = tree.getroot()
    translatedDict = {}

    for i in fileRoot.iter("{urn:oasis:names:tc:xliff:document:1.2}trans-unit"):
        print(i.attrib["id"])
        segmentDict = {"source":"", "target":""}

        for j in list(i):
            if "source" in j.tag:
                segmentDict["source"] = j.text
                
            if "target" in j.tag:
                segmentDict["target"] = j.text
                
                print(segmentDict)
                translatedDict[i.attrib["id"]] = segmentDict.copy()

    return translatedDict.copy()

def unpackRtf(file):
    text = []
    with open(file,"r") as f:
        text.append(rtf_to_text(f.read(), encoding="uft-8"))
    
    text = text[0].split("\n")

    for i in range(0,len(text)):
        if text[i] == "1 ":
            text = text[i:]
            break
    
    translatedDict = {}

    i = 0
    while i < len(text):
        line = text[i].strip(" ") + "|"
        i+=1
        while i<len(text) and not(text[i].strip(" ").isdigit()):
            line += text[i].strip("\n")
            i += 1
        line = line.split("|")
        
        translatedDict[int(line[0])] = {"source": line[2], "target": line[3]}
    
    return translatedDict

def unpackReviewDocx(file):
    fileDocx = docx.Document(file)

    source = []
    target = []

    for i in fileDocx.tables[0].column_cells(2):
        source.append(i.text)

    for i in fileDocx.tables[0].column_cells(3):
        target.append(i.text)

    translatedDict = {}

    for i in range(0,len(source)):
        translatedDict[i] = {"source": source[i], "target": target[i]}

    translatedDict.pop(0)
    return translatedDict   

def unpackRegularDocx(file):
    fileDocx = docx.Document(file)

    source = []
    target = []

    for table in fileDocx.tables:
        for cellST in zip(table.column_cells(1)[1:],table.column_cells(2)[1:]):
            source.append(cellST[0].text)
            target.append(cellST[1].text)
    
    translatedDict = {}

    for i in range(0,len(source)):
        translatedDict[i+1] = {"source": source[i], "target": target[i]}

    return translatedDict

def unpackCSV(file):
    df = pd.read_csv(file)

    translatedDict = {}

    for i in df.itertuples(True):
        translatedDict[i[0]] = {"source": i[1], "target": i[2]}
    
    translatedDict.pop(0)

    return translatedDict
    
######

def promptToSysString(prompt):
    promptDoc = docx.Document(prompt)
    promptStr = ""
    for i in promptDoc.paragraphs:
        promptStr += i.text + "\n"
    return promptStr

    
def apiPing(sysPrompt,content,apiKey,file,df):
    client = openai.OpenAI(api_key=apiKey)

    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[
            {"role": "system", "content": sysPrompt},
            {"role":"user", "content":str(content)}],
        max_completion_tokens=20000,
    )

    updateDf(file,response.choices[0].message.content,df)

def updateDf(originalFile,aiOutput,df):
    aiOutputL = aiOutput.split("\n")
    for l in aiOutputL:
        if(len(l)):
            l = l.strip()
            print(l)
            if(l[0] == '"'):
                l = l[1:]
            if(l[-1] == '"'):
                l = l[:-1]
            l += " "
            l = l.split(";;")

            if(len(l) < 7):
                l.append([] * (7-len(l)))
            elif(len(l) > 7):
                l = l[:6]

            df.loc[len(df)] = [originalFile, *l]


def determineInput(path,prompt):
        
    df = pd.DataFrame(columns=["File Name","Segment ID","Source","Translation","Error Severity","Error Category","Suggested Correction", "Corrected translation"])
    for i in walk(path):
        for file in i[2]:
            type = file.split(".")[-1]
            match type:
                case "sdlxliff":
                    convertedContent = unpackTradosFormat2(path + "/" + file)
                case "mqxlz":
                    convertedContent = unpackMq(path + "/" + file)
                case "csv":
                    convertedContent = unpackCSV(path + "/" + file)
                case "docx":
                    if("".join(file.split(".")[-2:]) == "reviewdocx"):
                        convertedContent = unpackReviewDocx(path + "/" + file)
                    else:
                        convertedContent = unpackRegularDocx(path + "/" + file)
                case "rtf":
                    convertedContent = unpackRtf(path + "/" + file)
                case _:
                    print("NIE ROZPOZNANO FORMATU PILKU: " + file)
                    convertedContent = {}
            prompt = promptToSysString("./prompt.docx")
            if(len(list(convertedContent.keys())) > 1):
                apiPing(prompt,convertedContent,apiKey,file,df)

    df.to_excel("output.xlsx", index=False) 

determineInput("./input", "")