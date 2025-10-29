import argparse
import base64
import csv
import os
import magic
import sqlite3
import sys
from urllib.parse import unquote
from pathlib import Path

file_magic = magic.Magic(magic_file=os.path.dirname(os.path.realpath(__file__)) + "\\magic.mgc")

# TODO expand this mapping
extensionMapping = {
    "text": ".txt",
    "JPEG": ".jpeg",
    "PDF": ".pdf",
    "MP4": ".mp4",
    "PNG": ".png",
    "HTML": ".html",
    "Zip": ".zip",
    "Word": ".docx",
    "Excel": ".xlsx"
}


def parseDB(dbpath):
    print("Parsing Outlook.sqlite...")
    try:
        connection = sqlite3.connect(dbpath)
        cursor = connection.cursor()
        query = (
            'select m.Record_RecordID, m.PathToDataFile, m.Message_NormalizedSubject, m.Message_HasAttachment, '
            'b.PathToDataFile from Mail as m '
            'join Mail_OwnedBlocks as mob on m.Record_RecordID = mob.Record_RecordID '
            'join Blocks as b on b.BlockID = mob.BlockID')
        cursor.execute(query)
        result = cursor.fetchall()
        connection.close()
        print("Outlook.sqlite parsing complete")
        return result
    except Exception as e:
        print("[ERROR] Unable to parse Outlook.sqlite:")
        print(e)
        sys.exit(1)


def processDbResults(dbpath):
    print("Processing attachments...")
    #print("Processing mails and attachments...")
    #prevRecordId = 0
    for record in dbResults:
        # subject
        subject = "NoSubject" if record[2] is None else record[2]
        # eml
        '''
        if record[0] != prevRecordId:
            extractEML(dbpath + unquote(record[1]), subject[:19])
        prevRecordId = record[0]
        '''
        # attachment
        if record[3] == 1:
            if ".olk15MsgAttachment" in record[4]:
                attFileName = extractAttachment(dbpath + unquote(record[4]))
            else:
                attFileName = "NoAttachment"
            csvList.append([",".join([str(record[0]), record[1], subject, unquote(record[4]), attFileName])])
        else:
            csvList.append([",".join([str(record[0]), record[1], subject, "", ""])])


def extractAttachment(attPath):
    try:
        with open(attPath, "rb") as attInput:
            fileContent = attInput.read()
        lines = fileContent.split(b"\r")

        data = getBase64(lines)
        attFileName = getFileName(lines, data)

        attPathSplit = attPath.split("/")
        attID = attPathSplit[len(attPathSplit) - 1].split(".")[0]
        try:
            outputfile = ".\\attachments\\" + attID + "_" + attFileName
            with open(outputfile, "wb") as output:
                output.write(base64.b64decode(data))
        except:
            iNeedToPutSomethingHereOrElseFormatError = True
            # print("Unable to write attachment " + outputfile)

        return attFileName

    except Exception as e:
        # print("Unable to extract attachment from " + attPath + ":")
        # print("No file embedded") if "not in list" in e else print(e)
        return "AttachmentExtractionError"


def getFileName(lines, data):
    try:
        filenameLine = next(line for line in lines if b"filename" in line)
        if b"UTF-8" in filenameLine:
            return unquote(filenameLine.decode("utf-8")).split("\'\'")[1]
        else:
            return filenameLine.split(b"\"")[1].decode("utf-8")
    except:
        return "NoFilename" + getExtension(data)


# usually, when there is no filename, the structure of the file is different
# and base64 string collection is then incorrect anyway, results in empty file
def getExtension(data):
    typeHumanReadable = magic.from_buffer(data)
    foundExtension = ""
    for key, value in extensionMapping.items():
        if key in typeHumanReadable:
            foundExtension = value
            break
    return foundExtension


# TODO POSSIBLE BUG file may contain multiple base64 files (email in email?)
def getBase64(lines):
    try:
        encodingLine = lines.index(b'Content-transfer-encoding: base64')
        startIndex = encodingLine
        dataStartFound = False
        dataEndFound = False
        for x in (line for line in lines[encodingLine + 1:] if not dataStartFound):
            startIndex += 1
            if x != b'':
                dataStartFound = True
        data = lines[startIndex:]
        '''
        # more often b64 code contains empty line than b64 not going till end of file
        endIndex = startIndex
        for x in (l for l in lines[startIndex+1:] if not dataEndFound):
            if x == b'':
                dataEndFound = True
            else:
                endIndex += 1
        data = lines[startIndex:endIndex] if dataEndFound else lines[startIndex:]
        '''
    except:
        data = lines[lines.index(b'\nContent-Transfer-Encoding: base64') + 2:]
    return b"\r".join(data)


# TODO get info from db + source file linked in db
'''
def extractEML(emlPath, subject):
    try:
        with open(emlPath, "rb") as emlInput:
            fileContent = emlInput.read()
            print("read olk15message file")

    except Exception as e:
        print("Unable to extract eml from " + emlPath + ":")
        print(e)
'''


def createCsv():
    with open(".\\olk15DataExtraction.csv", 'w', encoding="utf-8", newline='') as csvOutput:
        write = csv.writer(csvOutput)
        write.writerow(["MailRecord", "MailPath", "MailSubject", "AttachmentPath", "AttFileName"])
        write.writerows(csvList)
    print("CSV created")


if __name__ == '__main__':
    usage = "olk15DataExtraction.py <path to Data folder>" \
            "\n\nUse --help for more information.\n\n"
    parser = argparse.ArgumentParser(usage=usage, description="Extract eml and attachments from Outlook container",
                                     add_help=True)
    parser.add_argument('datapath', help="Path of UBF8T346G9.Office\\Outlook\\Outlook 15 Profiles\\"
                                         "<profile>\\Data folder")
    args = parser.parse_args()

    csvList = []
    Path(".\\attachments").mkdir(parents=True, exist_ok=True)
    #Path(".\\emails").mkdir(parents=True, exist_ok=True)

    dbResults = parseDB(args.datapath + "\\Outlook.sqlite")
    processDbResults(args.datapath + "\\")
    createCsv()
    print("olk15DataExtraction has finished")
