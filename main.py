import argparse
import csv
import os
import re
from datetime import datetime

import pymongo
from openpyxl import load_workbook

parser = argparse.ArgumentParser()
parser.add_argument("--user")
parser.add_argument("--blocker", action="store_true")
parser.add_argument("--repeatable", action="store_true")
parser.add_argument("--build")
parser.add_argument("--notbuild")
parser.add_argument("--verbose", action="store_true")
parser.add_argument("--db", action="store_true")
parser.add_argument("--keepdups", action="store_true")
args = parser.parse_args()


myclient = pymongo.MongoClient(os.getenv("MONGO_URI", "mongodb://localhost:27017/"))
mydb = myclient["qa_defect_demo"]
mycol = mydb["test"]
mycol2 = mydb["test2"]
mycol3 = mydb["test3"]

if args.db:
    workbook = load_workbook("reports_a.xlsx")
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    headers = next(rows)

    docs = []
    for row in rows:
        doc = {}

        for cell in range(len(headers)):
            f_name = headers[cell]
            val = row[cell]

            if f_name == "Repeatable?" or f_name == "Blocker?":
                temp = re.fullmatch(r"(yes|no|y|n)\b", str(val).strip().lower())

                if temp is None:
                    val = None
                else:
                    temp2 = temp.group(1)
                    if temp2 == "yes" or temp2 == "y":
                        val = "yes"
                    else:
                        val = "no"

            elif f_name == "Build #":
                if isinstance(val, datetime):
                    val = f"{val.month}/{val.day}/{val:%y}"
                else:
                    temp = ""
                    val = " ".join(str(val).lower().split())
                    if isinstance(val, str):
                        for char in val:
                            if char.isdigit() or char == "/" or char == "-":
                                if char == "-":
                                    temp += "/"
                                else:
                                    temp += char
                            else:
                                continue
                        try:
                            temp = datetime.strptime(temp, "%m/%d/%Y")
                            val = f"{temp.month}/{temp.day}/{temp:%y}"
                        except ValueError:
                            val = temp
                    else:
                        val = None

            else:
                val = " ".join(str(val).lower().split())

            doc[f_name] = val

        docs.append(doc)

    results = mycol.insert_many(docs)

    workbook = load_workbook("reports_b.xlsx")
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    headers = next(rows)

    docs = []
    for row in rows:
        doc = {}

        for cell in range(len(headers)):
            f_name = headers[cell]
            val = row[cell]

            if f_name == "Repeatable?" or f_name == "Blocker?":
                temp = re.fullmatch(r"(yes|no|y|n)\b", str(val).strip().lower())

                if temp is None:
                    val = None
                else:
                    temp2 = temp.group(1)
                    if temp2 == "yes" or temp2 == "y":
                        val = "yes"
                    else:
                        val = "no"

            elif f_name == "Build #":
                if isinstance(val, datetime):
                    val = f"{val.month}/{val.day}/{val:%y}"
                else:
                    temp = ""
                    val = " ".join(str(val).lower().split())
                    if isinstance(val, str):
                        for char in val:
                            if char.isdigit() or char == "/" or char == "-":
                                if char == "-":
                                    temp += "/"
                                else:
                                    temp += char
                            else:
                                continue
                        try:
                            temp = datetime.strptime(temp, "%m/%d/%Y")
                            val = f"{temp.month}/{temp.day}/{temp:%y}"
                        except ValueError:
                            val = temp
                    else:
                        val = None

            else:
                val = " ".join(str(val).lower().split())

            doc[f_name] = val

        docs.append(doc)

    results = mycol2.insert_many(docs)


def csv_write(filename, info):
    cols = [
        "_id",
        "Test #",
        "Build #",
        "Category",
        "Test Case",
        "Expected Result",
        "Actual Result",
        "Repeatable?",
        "Blocker?",
        "Test Owner",
    ]
    with open(filename, "w", newline="", encoding="utf-8") as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=cols)
        writer.writeheader()
        for doc in info:
            writer.writerow(doc)


def txt_write(filename, info):

    with open(filename, "w", encoding="utf-8") as file:
        file.write(f"Total: {len(info)}\n")

        for doc in info:
            file.write(f"{doc}\n")


def remove_dupe(info):

    ext = []
    unq = []

    for doc in info:
        re = {}
        for feild in doc:
            if feild == "_id":
                pass
            else:
                re[feild] = doc[feild]

        if re not in ext:
            ext.append(re)
            unq.append(doc)

    return unq


# ------ start of args logic ----------------------------------------------------
if args.user:
    try:
        name = str(args.user).lower()
        query = {"Test Owner": name}
        matches = list(mycol.find(query))
        matches += list(mycol2.find(query))
        if args.keepdups:
            pass
        else:
            matches = remove_dupe(matches)
        txt_write("users.txt", matches)
        csv_write("users.csv", matches)
        if args.verbose:
            for doc in matches:
                print(doc)
    except (pymongo.errors.PyMongoError, OSError, ValueError) as e:
        parser.error(str(e))


if args.blocker and args.repeatable:
    try:
        query = {"Blocker?": "yes", "Repeatable?": "yes"}
        matches = list(mycol.find(query))
        matches += list(mycol2.find(query))
        if args.keepdups:
            pass
        else:
            matches = remove_dupe(matches)
        txt_write("repeatable_blocker.txt", matches)
        if args.verbose:
            for doc in matches:
                print(doc)
    except (pymongo.errors.PyMongoError, OSError, ValueError) as e:
        parser.error(str(e))


elif args.blocker:
    try:
        query = {"Blocker?": "yes"}
        matches = list(mycol.find(query))
        matches += list(mycol2.find(query))
        if args.keepdups:
            pass
        else:
            matches = remove_dupe(matches)

        txt_write("blocker.txt", matches)
        if args.verbose:
            for doc in matches:
                print(doc)
    except (pymongo.errors.PyMongoError, OSError, ValueError) as e:
        parser.error(str(e))

if args.build:
    try:
        query = {"Build #": args.build}
        matches = list(mycol.find(query))
        matches += list(mycol2.find(query))
        if args.keepdups:
            pass
        else:
            matches = remove_dupe(matches)

        txt_write("build.txt", matches)
        if args.verbose:
            for doc in matches:
                print(doc)

    except (pymongo.errors.PyMongoError, OSError, ValueError) as e:
        parser.error(str(e))


if args.notbuild:
    try:
        query = {"Build #": {"$ne": args.notbuild}}
        matches = set(mycol.distinct("Test Owner", query))
        matches.update(mycol2.distinct("Test Owner", query))

        tempquery = {"Build #": args.notbuild}
        tempmatch = set(mycol.distinct("Test Owner", tempquery))
        tempmatch.update(mycol2.distinct("Test Owner", tempquery))

        matches -= tempmatch
        matches.discard("none")

        txt_write("notbuild.txt", matches)

        if args.verbose:
            print(len(matches))
            for doc in matches:
                print(doc)

    except (pymongo.errors.PyMongoError, OSError, ValueError) as e:
        parser.error(str(e))
