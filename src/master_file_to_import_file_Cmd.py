# -*- coding: utf-8 -*-
"""CSVを取込用TSVへ変換するコマンドライン版です。"""

import argparse
import csv
import os
import shutil
import sys
import tempfile
import unicodedata
import zipfile
from datetime import datetime
from decimal import Decimal, InvalidOperation
from xml.etree import ElementTree
from typing import Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.utils.exceptions import IllegalCharacterError
from openpyxl.utils import get_column_letter


PARENTHESIS_TRANSLATION_TABLE = str.maketrans("（）", "()")
PRICE_MASTER_STEP0001_PREFIX = "step0001_得意先別商品売上単価マスタ"
CUSTOMER_MASTER_STEP0001_PREFIX = "step0001_得意先マスタ"
PRODUCT_MASTER_STEP0001_PREFIX = "step0001_商品マスタ"
INVENTORY_MASTER_STEP0001_PREFIX = "step0001_在庫マスタ"
SUPPLIER_PRICE_MASTER_STEP0001_PREFIX = "step0001_仕入先別商品単価マスタ"
SUPPLIER_MASTER_STEP0001_PREFIX = "step0001_仕入先マスタ"
SUPPLIER_EXCEL_NUMERIC_HEADERS = {"単価(㎏)", "単価(個数)", "単価(その他)"}
EXCEL_NUMERIC_HEADERS = {
    "売上単価(ｋｇ)",
    "売上単価(個数)",
    "社内単価(ｋｇ)",
    "社内単価(個数)",
    "売上単価(その他)",
    "期首在庫数量",
    "仕入数量",
    "入庫出来高数量",
    "入庫移動数量",
    "入庫その他数量１",
    "売上数量",
    "出庫出来高数量",
    "出庫移動数量",
    "出庫その他数量２",
    "実棚卸数量",
}
EXCEL_MAX_COLUMN_WIDTH = 25


class ConversionError(Exception):
    """CSVやTSVを処理できない場合の例外です。"""


def append_error_log(
    pszInputPath: str,
    pszStage: str,
    pszDetail: str,
    arrLogNotices: List[Tuple[str, str]],
    arrRelatedPaths: Optional[List[str]] = None,
    arrMissingPaths: Optional[List[str]] = None,
) -> None:
    """エラー・未作成理由を追記し、保存先または保存失敗を通知用に保持します。"""
    pszInputPath = os.path.abspath(pszInputPath)
    pszLogPath = os.path.join(os.path.dirname(pszInputPath), "_error.txt")
    pszCategory = "未作成" if arrMissingPaths else "エラー"
    arrLines = [
        "------------------------------------------------------------",
        "日時: " + datetime.now().astimezone().isoformat(timespec="seconds"),
        "プログラム: " + os.path.basename(__file__),
        "区分: " + pszCategory,
        "処理: " + pszStage,
        "対象: " + pszInputPath,
        "詳細: " + pszDetail,
    ]
    for pszPath in arrRelatedPaths or []:
        arrLines.append("関連: " + os.path.abspath(pszPath))
    for pszPath in arrMissingPaths or []:
        arrLines.append("不足: " + os.path.abspath(pszPath))
    pszRecord = "\n".join(arrLines) + "\n\n"
    pszRecord = pszRecord.replace("\r\n", "\n").replace("\r", "\n")
    try:
        with open(pszLogPath, "ab") as objLog:
            if objLog.tell() == 0:
                objLog.write(b"\xef\xbb\xbf")
            objLog.write(pszRecord.replace("\n", "\r\n").encode("utf-8"))
    except (OSError, UnicodeError) as objException:
        arrLogNotices.append((
            "保存失敗",
            "ログ保存に失敗しました: " + pszLogPath
            + "\n理由: " + str(objException)
            + "\n元の記録内容:\n" + pszRecord,
        ))
    else:
        pszNotice = (
            "未作成理由を保存しました: " if arrMissingPaths
            else "エラー詳細を保存しました: "
        ) + pszLogPath
        objNotice = (pszCategory, pszNotice)
        if objNotice not in arrLogNotices:
            arrLogNotices.append(objNotice)


def run_with_error_log(
    objOperation,
    pszStage: str,
    pszInputPath: str,
    arrLogNotices: List[Tuple[str, str]],
    arrRelatedPaths: Optional[Tuple[str, ...]] = None,
    bCheckMissing: bool = False,
):
    """処理結果と例外を維持したまま、失敗・未作成理由を記録します。"""
    pszTargetPath = arrRelatedPaths[0] if arrRelatedPaths else pszInputPath
    try:
        objResult = objOperation()
    except ConversionError as objException:
        append_error_log(
            pszTargetPath, pszStage, str(objException), arrLogNotices,
            list(arrRelatedPaths or ()),
        )
        raise
    if bCheckMissing and objResult[3]:
        append_error_log(
            pszTargetPath, pszStage, "必要なstep0001ファイルが不足しています。",
            arrLogNotices, list(arrRelatedPaths or ()), objResult[3],
        )
    return objResult


def validate_input_path(pszInputPath: str) -> str:
    pszInputPath = os.path.abspath(pszInputPath)
    if not os.path.isfile(pszInputPath):
        raise ConversionError("入力ファイルが見つかりません: " + pszInputPath)
    if os.path.splitext(pszInputPath)[1].lower() != ".csv":
        raise ConversionError("拡張子がCSVのファイルを指定してください。")
    return pszInputPath


def create_output_path(pszInputPath: str) -> str:
    pszBasePath, _ = os.path.splitext(pszInputPath)
    return pszBasePath + ".tsv"


def convert_csv_to_tsv(pszInputPath: str) -> str:
    """CP932のCSVをBOMなしUTF-8、タブ区切りで上書き出力します。"""
    pszInputPath = validate_input_path(pszInputPath)
    pszOutputPath = create_output_path(pszInputPath)

    try:
        with open(pszInputPath, "r", encoding="cp932", newline="") as objInput:
            objReader = csv.reader(objInput)
            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput,
                    delimiter="\t",
                    lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                for arrRow in objReader:
                    objWriter.writerow(arrRow)
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "CSVの読み込みまたはTSVの書き込みに失敗しました: "
            + str(objException)
        ) from objException

    return pszOutputPath


def create_step0001_tsv(pszInputTsvPath: str) -> str:
    """TSV内の全角括弧と空白を置換・除去したstep0001ファイルを作成します。"""
    pszInputTsvPath = os.path.abspath(pszInputTsvPath)
    pszDirectory, pszFileName = os.path.split(pszInputTsvPath)
    pszOutputPath = os.path.join(pszDirectory, "step0001_" + pszFileName)

    try:
        with open(pszInputTsvPath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput,
                    delimiter="\t",
                    lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                for iRow, arrRow in enumerate(objReader):
                    arrNormalizedRow = [
                        pszValue.translate(PARENTHESIS_TRANSLATION_TABLE)
                        .replace(" ", "")
                        .replace("　", "")
                        for pszValue in arrRow
                    ]
                    if iRow == 0:
                        arrNormalizedRow = [
                            {
                                "仕入先名(漢字)１": "仕入先名(漢字１)",
                                "仕入先名(漢字)２": "仕入先名(漢字２)",
                            }.get(pszValue, pszValue)
                            for pszValue in arrNormalizedRow
                        ]
                    objWriter.writerow(arrNormalizedRow)
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "TSVの読み込みまたはstep0001 TSVの書き込みに失敗しました: "
            + str(objException)
        ) from objException

    return pszOutputPath


def copy_step0001_tsv_to_step0002(pszStep0001TsvPath: str) -> str:
    """step0001 TSVと同じ内容のstep0002 TSVを作成します。"""
    pszStep0001TsvPath = os.path.abspath(pszStep0001TsvPath)
    pszDirectory, pszFileName = os.path.split(pszStep0001TsvPath)
    if not pszFileName.startswith("step0001_") or not pszFileName.lower().endswith(".tsv"):
        raise ConversionError("step0001 TSVのファイル名が不正です: " + pszFileName)
    pszStep0002TsvPath = os.path.join(
        pszDirectory, "step0002_" + pszFileName[len("step0001_"):]
    )
    try:
        shutil.copyfile(pszStep0001TsvPath, pszStep0002TsvPath)
    except OSError as objException:
        raise ConversionError(
            "step0001 TSVと同内容のstep0002 TSVの作成に失敗しました: "
            + str(objException)
        ) from objException
    return pszStep0002TsvPath


def create_product_step0003_if_ready(pszStep0001Path: str):
    """本社の商品コードに一致する商品を2種類のstep0003 TSVへ出力します。"""
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in ("step0001_商品マスタ", "step0001_商品分類マスタ"):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix):]
            break
    else:
        return None, []
    if not pszSuffix.lower().endswith(".tsv"):
        return None, []
    pszHeadOfficePath = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "本社_商品マスタ" + pszSuffix
    )
    arrSourcePaths = [
        os.path.join(pszDirectory, "step0002_商品マスタ" + pszSuffix),
        os.path.join(pszDirectory, "step0002_商品マスタ_商品分類挿入" + pszSuffix),
    ]
    arrMissingPaths = [
        pszPath for pszPath in [pszHeadOfficePath, *arrSourcePaths]
        if not os.path.isfile(pszPath)
    ]
    if arrMissingPaths:
        return None, arrMissingPaths

    try:
        with open(pszHeadOfficePath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, [])
            iCode = find_tsv_header_index(arrHeader, ["商品コ－ド"], pszHeadOfficePath)
            objCodes = {arrRow[iCode] for arrRow in objReader if iCode < len(arrRow)}
        arrOutputs = []
        for pszSourcePath in arrSourcePaths:
            with open(pszSourcePath, "r", encoding="utf-8", newline="") as objInput:
                objReader = csv.reader(objInput, delimiter="\t")
                arrHeader = next(objReader, [])
                iCode = find_tsv_header_index(arrHeader, ["商品コ－ド"], pszSourcePath)
                arrRows = [arrHeader]
                arrRows.extend(
                    arrRow for arrRow in objReader
                    if iCode < len(arrRow) and arrRow[iCode] in objCodes
                )
            pszOutputPath = os.path.join(
                pszDirectory,
                os.path.basename(pszSourcePath).replace("step0002_", "step0003_", 1),
            )
            arrOutputs.append((pszOutputPath, arrRows))
        for pszOutputPath, arrRows in arrOutputs:
            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput, delimiter="\t", lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerows(arrRows)
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError("商品マスタstep0003の作成に失敗しました: " + str(objException)) from objException
    return tuple(pszPath for pszPath, _ in arrOutputs), []


def create_customer_step0003_if_ready(pszStep0001Path: str):
    """本社の得意先コードに一致する行を4種類のstep0003 TSVへ出力します。"""
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in (CUSTOMER_MASTER_STEP0001_PREFIX, PRICE_MASTER_STEP0001_PREFIX):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix):]
            break
    else:
        return None
    if not pszSuffix.lower().endswith(".tsv"):
        return None

    pszHeadOfficePath = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "本社_得意先マスタ" + pszSuffix
    )
    arrSourcePaths = [
        os.path.join(pszDirectory, "step0002_" + pszName + pszSuffix)
        for pszName in (
            "得意先マスタ",
            "得意先別商品売上単価マスタ",
            "得意先別商品売上単価マスタ_得意先名商品名漢字カナ挿入",
            "得意先別商品売上単価マスタ_得意先名商品名挿入",
        )
    ]
    arrMissingPaths = [
        pszPath for pszPath in [pszHeadOfficePath, *arrSourcePaths]
        if not os.path.isfile(pszPath)
    ]
    if arrMissingPaths:
        pszErrorPath = os.path.join(
            pszDirectory,
            "step0003_得意先マスタ" + os.path.splitext(pszSuffix)[0] + "_error.txt",
        )
        try:
            with open(pszErrorPath, "w", encoding="utf-8", newline="") as objError:
                objError.write("得意先マスタstep0003の作成に必要なファイルが不足しています。\n")
                for pszPath in arrMissingPaths:
                    objError.write("不足: " + pszPath + "\n")
        except (OSError, UnicodeError) as objException:
            raise ConversionError(
                "得意先マスタstep0003のエラーログを書き込めません: " + str(objException)
            ) from objException
        raise ConversionError(
            "得意先マスタstep0003の作成に必要なファイルが不足しています: "
            + ", ".join(arrMissingPaths) + " (エラー記録: " + pszErrorPath + ")"
        )

    try:
        with open(pszHeadOfficePath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, [])
            iCode = find_tsv_header_index(arrHeader, ["得意先コード"], pszHeadOfficePath)
            objCodes = {arrRow[iCode] for arrRow in objReader if iCode < len(arrRow)}
        arrOutputs = []
        for pszSourcePath in arrSourcePaths:
            with open(pszSourcePath, "r", encoding="utf-8", newline="") as objInput:
                objReader = csv.reader(objInput, delimiter="\t")
                arrHeader = next(objReader, [])
                iCode = find_tsv_header_index(arrHeader, ["得意先コード"], pszSourcePath)
                arrRows = [arrHeader]
                arrRows.extend(
                    arrRow for arrRow in objReader
                    if iCode < len(arrRow) and arrRow[iCode] in objCodes
                )
            pszOutputPath = os.path.join(
                pszDirectory,
                os.path.basename(pszSourcePath).replace("step0002_", "step0003_", 1),
            )
            arrOutputs.append((pszOutputPath, arrRows))
        for pszOutputPath, arrRows in arrOutputs:
            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput, delimiter="\t", lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerows(arrRows)
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "得意先マスタstep0003の作成に失敗しました: " + str(objException)
        ) from objException
    return tuple(pszPath for pszPath, _ in arrOutputs)


def create_supplier_step0003_if_ready(pszStep0001Path: str):
    """本社の仕入先コードに一致する行を4種類のstep0003 TSVへ出力します。"""
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in (SUPPLIER_MASTER_STEP0001_PREFIX, SUPPLIER_PRICE_MASTER_STEP0001_PREFIX):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix):]
            break
    else:
        return None
    if not pszSuffix.lower().endswith(".tsv"):
        return None

    pszHeadOfficePath = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "本社_仕入先マスタ" + pszSuffix
    )
    arrSourcePaths = [
        os.path.join(pszDirectory, "step0002_" + pszName + pszSuffix)
        for pszName in (
            "仕入先マスタ",
            "仕入先別商品単価マスタ",
            "仕入先別商品単価マスタ_仕入先名商品名挿入",
            "仕入先別商品単価マスタ_仕入先名商品名漢字カナ挿入",
        )
    ]
    arrMissingPaths = [
        pszPath for pszPath in [pszHeadOfficePath, *arrSourcePaths]
        if not os.path.isfile(pszPath)
    ]
    if arrMissingPaths:
        pszErrorPath = os.path.join(
            pszDirectory,
            "step0003_仕入先マスタ" + os.path.splitext(pszSuffix)[0] + "_error.txt",
        )
        try:
            with open(pszErrorPath, "w", encoding="utf-8", newline="") as objError:
                objError.write("仕入先マスタstep0003の作成に必要なファイルが不足しています。\n")
                for pszPath in arrMissingPaths:
                    objError.write("不足: " + pszPath + "\n")
        except (OSError, UnicodeError) as objException:
            raise ConversionError(
                "仕入先マスタstep0003のエラーログを書き込めません: " + str(objException)
            ) from objException
        raise ConversionError(
            "仕入先マスタstep0003の作成に必要なファイルが不足しています: "
            + ", ".join(arrMissingPaths) + " (エラー記録: " + pszErrorPath + ")"
        )

    try:
        with open(pszHeadOfficePath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, [])
            iCode = find_tsv_header_index(arrHeader, ["仕入先コード"], pszHeadOfficePath)
            objCodes = {arrRow[iCode] for arrRow in objReader if iCode < len(arrRow)}
        arrOutputs = []
        for pszSourcePath in arrSourcePaths:
            with open(pszSourcePath, "r", encoding="utf-8", newline="") as objInput:
                objReader = csv.reader(objInput, delimiter="\t")
                arrHeader = next(objReader, [])
                iCode = find_tsv_header_index(arrHeader, ["仕入先コード"], pszSourcePath)
                arrRows = [arrHeader]
                arrRows.extend(
                    arrRow for arrRow in objReader
                    if iCode < len(arrRow) and arrRow[iCode] in objCodes
                )
            pszOutputPath = os.path.join(
                pszDirectory,
                os.path.basename(pszSourcePath).replace("step0002_", "step0003_", 1),
            )
            arrOutputs.append((pszOutputPath, arrRows))
        for pszOutputPath, arrRows in arrOutputs:
            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput, delimiter="\t", lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerows(arrRows)
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "仕入先マスタstep0003の作成に失敗しました: " + str(objException)
        ) from objException
    return tuple(pszPath for pszPath, _ in arrOutputs)


def create_step0001_excel_file(pszStep0001TsvPath: str) -> str:
    """step0001 TSVを同名の1シートExcelへ、値を文字列のまま出力します。"""
    pszStep0001TsvPath = os.path.abspath(pszStep0001TsvPath)
    pszExcelPath = os.path.splitext(pszStep0001TsvPath)[0] + ".xlsx"
    iLastRow = 0
    iLastColumn = 0

    try:
        objWorkbook = Workbook()
        objWorksheet = objWorkbook.active
        with open(pszStep0001TsvPath, "r", encoding="utf-8", newline="") as objInput:
            for iRow, arrValues in enumerate(
                csv.reader(objInput, delimiter="\t"), start=1
            ):
                iLastRow = iRow
                iLastColumn = max(iLastColumn, len(arrValues))
                for iColumn, pszValue in enumerate(arrValues, start=1):
                    objCell = objWorksheet.cell(iRow, iColumn, pszValue)
                    objCell.data_type = "s"
                    objCell.number_format = "@"
        objWorkbook.save(pszExcelPath)
        if iLastRow > 1 and iLastColumn > 0:
            pszLastColumn = get_column_letter(iLastColumn)
            ignore_excel_text_number_warnings(
                pszExcelPath,
                ["A2:" + pszLastColumn + str(iLastRow)],
            )
    except (OSError, UnicodeError, csv.Error, ValueError, IllegalCharacterError) as objException:
        raise ConversionError(
            "step0001 TSVの読み込みまたはExcelファイルの作成に失敗しました: "
            + str(objException)
        ) from objException

    return pszExcelPath


def create_product_step0003_excel_files(arrStep0003TsvPaths: Tuple[str, str]) -> Tuple[str, str]:
    """2種類の商品マスタstep0003 TSVを同名のExcelファイルに変換します。"""
    arrExcelPaths = []
    for pszTsvPath in arrStep0003TsvPaths:
        if not os.path.isfile(pszTsvPath):
            raise ConversionError("商品マスタstep0003 TSVが見つかりません: " + pszTsvPath)
        arrExcelPaths.append(create_step0001_excel_file(pszTsvPath))
    return tuple(arrExcelPaths)


def create_customer_step0003_excel_files(
    arrStep0003TsvPaths: Tuple[str, str, str, str]
) -> Tuple[str, str, str, str]:
    """4種類の得意先step0003 TSVを同名のExcelファイルに変換します。"""
    arrExcelPaths = []
    for pszTsvPath in arrStep0003TsvPaths:
        if not os.path.isfile(pszTsvPath):
            raise ConversionError("得意先step0003 TSVが見つかりません: " + pszTsvPath)
        arrExcelPaths.append(create_step0001_excel_file(pszTsvPath))
    return tuple(arrExcelPaths)


def create_supplier_step0003_excel_files(
    arrStep0003TsvPaths: Tuple[str, str, str, str]
) -> Tuple[str, str, str, str]:
    """4種類の仕入先step0003 TSVを同名のExcelファイルに変換します。"""
    arrExcelPaths = []
    for pszTsvPath in arrStep0003TsvPaths:
        if not os.path.isfile(pszTsvPath):
            raise ConversionError("仕入先step0003 TSVが見つかりません: " + pszTsvPath)
        arrExcelPaths.append(create_step0001_excel_file(pszTsvPath))
    return tuple(arrExcelPaths)


def create_product_classification_step0002_if_ready(pszStep0001Path: str):
    """商品マスタと商品分類マスタが揃った場合に分類名を挿入します。"""
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    pszClassPrefix = "step0001_商品分類マスタ"
    if pszFileName.startswith(PRODUCT_MASTER_STEP0001_PREFIX):
        pszSuffix = pszFileName[len(PRODUCT_MASTER_STEP0001_PREFIX):]
    elif pszFileName.startswith(pszClassPrefix):
        pszSuffix = pszFileName[len(pszClassPrefix):]
    else:
        return None
    if not pszSuffix.lower().endswith(".tsv"):
        return None
    pszProductPath = os.path.join(pszDirectory, PRODUCT_MASTER_STEP0001_PREFIX + pszSuffix)
    pszClassPath = os.path.join(pszDirectory, pszClassPrefix + pszSuffix)
    if not (os.path.isfile(pszProductPath) and os.path.isfile(pszClassPath)):
        return None

    pszBase = os.path.join(pszDirectory, "step0002_商品マスタ_商品分類挿入" + pszSuffix[:-4])
    pszTsvPath, pszExcelPath = pszBase + ".tsv", pszBase + ".xlsx"
    pszWarningPath, pszErrorPath = pszBase + "_warning.txt", pszBase + "_error.txt"
    arrPrevious = [pszPath for pszPath in (pszTsvPath, pszExcelPath) if os.path.exists(pszPath)]
    if arrPrevious:
        pszBackupRoot = os.path.join(pszDirectory, "backup")
        pszStamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        pszBackup = os.path.join(pszBackupRoot, pszStamp)
        iSequence = 2
        while os.path.exists(pszBackup):
            pszBackup = os.path.join(pszBackupRoot, pszStamp + "_" + str(iSequence))
            iSequence += 1
        try:
            os.makedirs(pszBackup)
            arrMoved = []
            for pszPath in arrPrevious:
                pszDestination = os.path.join(pszBackup, os.path.basename(pszPath))
                os.replace(pszPath, pszDestination)
                arrMoved.append((pszPath, pszDestination))
        except OSError as objException:
            for pszOriginal, pszDestination in reversed(locals().get("arrMoved", [])):
                os.replace(pszDestination, pszOriginal)
            with open(pszErrorPath, "w", encoding="utf-8") as objLog:
                objLog.write("商品分類挿入ファイルの退避に失敗しました: " + str(objException) + "\n")
            raise ConversionError("商品分類挿入ファイルの退避に失敗しました: " + str(objException)) from objException
    for pszPath in (pszWarningPath, pszErrorPath):
        try:
            if os.path.exists(pszPath):
                os.remove(pszPath)
        except OSError as objException:
            raise ConversionError("古いログの削除に失敗しました: " + str(objException)) from objException

    def write_log(pszPath, arrMessages):
        with open(pszPath, "w", encoding="utf-8", newline="") as objOutput:
            objOutput.write("\r\n".join(arrMessages) + "\r\n")

    try:
        with open(pszProductPath, "r", encoding="utf-8", newline="") as objInput:
            arrProducts = list(csv.reader(objInput, delimiter="\t"))
        with open(pszClassPath, "r", encoding="utf-8", newline="") as objInput:
            arrClasses = list(csv.reader(objInput, delimiter="\t"))
        arrProductHeaders = arrProducts[0] if arrProducts else []
        arrClassHeaders = arrClasses[0] if arrClasses else []
        arrCodeHeaders = ["分類コ－ド" + chr(ord("１") + i - 1) for i in range(1, 7)]
        arrErrors = []
        for pszPath, arrHeaders, arrRequired in (
            (pszProductPath, arrProductHeaders, arrCodeHeaders),
            (pszClassPath, arrClassHeaders, ["分類区分", "分類コ－ド", "分類名"]),
        ):
            arrMissing = [pszHeader for pszHeader in arrRequired if pszHeader not in arrHeaders]
            if arrMissing:
                arrErrors.append(os.path.basename(pszPath) + " 必須ヘッダー不足: " + ", ".join(arrMissing))
        if not arrErrors:
            iCategory = arrClassHeaders.index("分類区分")
            iCode = arrClassHeaders.index("分類コ－ド")
            iName = arrClassHeaders.index("分類名")
            objLookup = {}
            for iRow, arrRow in enumerate(arrClasses[1:], 2):
                objKey = (arrRow[iCategory] if iCategory < len(arrRow) else "",
                          arrRow[iCode] if iCode < len(arrRow) else "")
                objLookup.setdefault(objKey, []).append((iRow, arrRow[iName] if iName < len(arrRow) else ""))
            for objKey, arrMatches in objLookup.items():
                if len(arrMatches) > 1:
                    arrErrors.append("分類区分=" + objKey[0] + " 分類コ－ド=" + objKey[1]
                                     + " 重複行=" + ", ".join(str(iRow) + "(" + pszName + ")" for iRow, pszName in arrMatches))
        if arrErrors:
            write_log(pszErrorPath, ["商品分類挿入エラー", *arrErrors])
            raise ConversionError("商品分類挿入を停止しました。詳細: " + pszErrorPath)

        arrWarnings = []
        arrOutput = []
        arrIndexes = [arrProductHeaders.index(pszHeader) for pszHeader in arrCodeHeaders]
        for iRow, arrRow in enumerate(arrProducts):
            arrNew = []
            for iColumn, pszValue in enumerate(arrRow):
                arrNew.append(pszValue)
                if iColumn in arrIndexes:
                    iCategoryNumber = arrIndexes.index(iColumn) + 1
                    if iRow == 0:
                        arrNew.append("分類名" + chr(ord("１") + iCategoryNumber - 1))
                        continue
                    pszReason = ""
                    if pszValue == "":
                        pszReason = "分類コードが空欄"
                    elif pszValue == "0":
                        pszReason = "分類コードが0"
                    else:
                        arrMatch = objLookup.get((str(iCategoryNumber), pszValue))
                        if arrMatch is None:
                            pszReason = "分類コードが未登録"
                        elif arrMatch[0][1] == "":
                            pszReason = "分類名が空欄"
                    arrNew.append("" if pszReason else arrMatch[0][1])
                    if pszReason:
                        arrWarnings.append("行=" + str(iRow + 1) + " セル=" + get_column_letter(iColumn + 1)
                                           + str(iRow + 1) + " 分類区分=" + str(iCategoryNumber)
                                           + " 分類コード=" + repr(pszValue) + " 理由=" + pszReason)
            arrOutput.append(arrNew)
        with open(pszTsvPath, "w", encoding="utf-8", newline="") as objOutput:
            objWriter = csv.writer(objOutput, delimiter="\t", lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL)
            objWriter.writerows(arrOutput)
        create_step0001_excel_file(pszTsvPath)
        if arrWarnings:
            write_log(pszWarningPath, ["商品分類挿入警告", *arrWarnings])
    except (OSError, UnicodeError, csv.Error, ValueError, IllegalCharacterError) as objException:
        raise ConversionError("商品分類挿入に失敗しました: " + str(objException)) from objException
    return pszTsvPath, pszExcelPath, pszWarningPath if arrWarnings else None


def find_tsv_header_index(
    arrHeader: List[str], arrCandidateNames: List[str], pszInputPath: str
) -> int:
    for pszCandidateName in arrCandidateNames:
        if pszCandidateName in arrHeader:
            return arrHeader.index(pszCandidateName)
    raise ConversionError(
        "必要な見出しがTSVにありません: "
        + " / ".join(arrCandidateNames)
        + " ("
        + os.path.basename(pszInputPath)
        + ")"
    )


def read_master_lookup(
    pszInputPath: str,
    arrKeyHeaderNames: List[str],
    arrValueHeaderNames: List[str],
) -> Dict[str, Tuple[str, ...]]:
    with open(pszInputPath, "r", encoding="utf-8", newline="") as objInput:
        objReader = csv.reader(objInput, delimiter="\t")
        arrHeader = next(objReader, None)
        if arrHeader is None:
            raise ConversionError("マスタTSVに見出し行がありません: " + pszInputPath)
        iKeyIndex = find_tsv_header_index(
            arrHeader, arrKeyHeaderNames, pszInputPath
        )
        arrValueIndexes = [
            find_tsv_header_index(arrHeader, [pszName], pszInputPath)
            for pszName in arrValueHeaderNames
        ]

        objLookup: Dict[str, Tuple[str, ...]] = {}
        for arrRow in objReader:
            pszKey = arrRow[iKeyIndex] if iKeyIndex < len(arrRow) else ""
            if not pszKey or pszKey in objLookup:
                continue
            objLookup[pszKey] = tuple(
                arrRow[iIndex] if iIndex < len(arrRow) else ""
                for iIndex in arrValueIndexes
            )
    return objLookup


def _create_step0002_tsv(
    pszPriceTsvPath: str,
    pszCustomerTsvPath: str,
    pszProductTsvPath: str,
    bNameInsertedOnly: bool,
) -> str:
    """得意先・商品名をコード照合で追加したstep0002 TSVを作成します。"""
    pszPriceTsvPath = os.path.abspath(pszPriceTsvPath)
    pszCustomerTsvPath = os.path.abspath(pszCustomerTsvPath)
    pszProductTsvPath = os.path.abspath(pszProductTsvPath)
    pszDirectory, pszFileName = os.path.split(pszPriceTsvPath)
    if pszFileName.startswith("step0001_"):
        pszFileName = pszFileName[len("step0001_") :]
    pszPriceMasterPrefix = "得意先別商品売上単価マスタ"
    if pszFileName.startswith(pszPriceMasterPrefix):
        pszName = "得意先名商品名挿入" if bNameInsertedOnly else "得意先名商品名漢字カナ挿入"
        pszFileName = pszPriceMasterPrefix + "_" + pszName + pszFileName[len(pszPriceMasterPrefix) :]
    pszOutputPath = os.path.join(pszDirectory, "step0002_" + pszFileName)

    try:
        objCustomerLookup = read_master_lookup(
            pszCustomerTsvPath,
            ["得意先コード"],
            ["得意先名(漢字１)", "得意先名(漢字２)", "得意先名(カナ)"],
        )
        objProductLookup = read_master_lookup(
            pszProductTsvPath,
            ["商品コ－ド", "商品コード"],
            ["商品名(漢字)", "商品名(カナ)"],
        )
        with open(pszPriceTsvPath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, None)
            if arrHeader is None:
                raise ConversionError("得意先別商品売上単価TSVに見出し行がありません。")
            iCustomerCodeIndex = find_tsv_header_index(
                arrHeader, ["得意先コード"], pszPriceTsvPath
            )
            iProductCodeIndex = find_tsv_header_index(
                arrHeader, ["商品コード", "商品コ－ド"], pszPriceTsvPath
            )
            arrOutputHeader: List[str] = []
            arrCustomerNameHeaders = (
                ["得意先名(漢字１)"]
                if bNameInsertedOnly
                else ["得意先名(漢字１)", "得意先名(漢字２)", "得意先名(カナ)"]
            )
            arrProductNameHeaders = (
                ["商品名(漢字)"]
                if bNameInsertedOnly
                else ["商品名(漢字)", "商品名(カナ)"]
            )
            for iIndex, pszValue in enumerate(arrHeader):
                arrOutputHeader.append(pszValue)
                if iIndex == iCustomerCodeIndex:
                    arrOutputHeader.extend(arrCustomerNameHeaders)
                if iIndex == iProductCodeIndex:
                    arrOutputHeader.extend(arrProductNameHeaders)

            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput,
                    delimiter="\t",
                    lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerow(arrOutputHeader)
                for arrRow in objReader:
                    iRequiredLength = max(
                        len(arrHeader), iCustomerCodeIndex + 1, iProductCodeIndex + 1
                    )
                    arrPaddedRow = arrRow + [""] * max(0, iRequiredLength - len(arrRow))
                    pszCustomerCode = arrPaddedRow[iCustomerCodeIndex]
                    pszProductCode = arrPaddedRow[iProductCodeIndex]
                    arrOutputRow: List[str] = []
                    for iIndex, pszValue in enumerate(arrPaddedRow):
                        arrOutputRow.append(pszValue)
                        if iIndex == iCustomerCodeIndex:
                            arrCustomerNames = objCustomerLookup.get(
                                pszCustomerCode, ("", "", "")
                            )
                            arrOutputRow.extend(
                                arrCustomerNames[: len(arrCustomerNameHeaders)]
                            )
                        if iIndex == iProductCodeIndex:
                            arrProductNames = objProductLookup.get(
                                pszProductCode, ("", "")
                            )
                            arrOutputRow.extend(
                                arrProductNames[: len(arrProductNameHeaders)]
                            )
                    objWriter.writerow(arrOutputRow)
    except ConversionError:
        raise
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "step0001 TSVの読み込みまたはstep0002 TSVの書き込みに失敗しました: "
            + str(objException)
        ) from objException

    return pszOutputPath


def create_step0002_tsv(
    pszPriceTsvPath: str,
    pszCustomerTsvPath: str,
    pszProductTsvPath: str,
) -> str:
    """得意先名3列・商品名2列を追加したstep0002 TSVを作成します。"""
    return _create_step0002_tsv(
        pszPriceTsvPath, pszCustomerTsvPath, pszProductTsvPath, False
    )


def create_step0002_name_inserted_tsv(
    pszPriceTsvPath: str,
    pszCustomerTsvPath: str,
    pszProductTsvPath: str,
) -> str:
    """得意先名1列・商品名1列を追加した名挿入step0002 TSVを作成します。"""
    return _create_step0002_tsv(
        pszPriceTsvPath, pszCustomerTsvPath, pszProductTsvPath, True
    )


def _create_supplier_step0002_tsv(
    pszPriceTsvPath: str,
    pszSupplierTsvPath: str,
    pszProductTsvPath: str,
    bNameInsertedOnly: bool,
) -> str:
    """仕入先・商品名をコード照合で追加したstep0002 TSVを作成します。"""
    pszPriceTsvPath = os.path.abspath(pszPriceTsvPath)
    pszSupplierTsvPath = os.path.abspath(pszSupplierTsvPath)
    pszProductTsvPath = os.path.abspath(pszProductTsvPath)
    pszDirectory, pszFileName = os.path.split(pszPriceTsvPath)
    if pszFileName.startswith("step0001_"):
        pszFileName = pszFileName[len("step0001_") :]
    pszPriceMasterPrefix = "仕入先別商品単価マスタ"
    if pszFileName.startswith(pszPriceMasterPrefix):
        pszName = "仕入先名商品名挿入" if bNameInsertedOnly else "仕入先名商品名漢字カナ挿入"
        pszFileName = pszPriceMasterPrefix + "_" + pszName + pszFileName[len(pszPriceMasterPrefix) :]
    pszOutputPath = os.path.join(pszDirectory, "step0002_" + pszFileName)

    try:
        objSupplierLookup = read_master_lookup(
            pszSupplierTsvPath,
            ["仕入先コード"],
            ["仕入先名(漢字１)", "仕入先名(漢字２)", "仕入先名(カナ)"],
        )
        objProductLookup = read_master_lookup(
            pszProductTsvPath,
            ["商品コ－ド", "商品コード"],
            ["商品名(漢字)", "商品名(カナ)"],
        )
        with open(pszPriceTsvPath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, None)
            if arrHeader is None:
                raise ConversionError("仕入先別商品単価TSVに見出し行がありません。")
            iSupplierCodeIndex = find_tsv_header_index(
                arrHeader, ["仕入先コード"], pszPriceTsvPath
            )
            iProductCodeIndex = find_tsv_header_index(
                arrHeader, ["商品コード", "商品コ－ド"], pszPriceTsvPath
            )
            arrOutputHeader: List[str] = []
            arrSupplierNameHeaders = (
                ["仕入先名(漢字１)"]
                if bNameInsertedOnly
                else ["仕入先名(漢字１)", "仕入先名(漢字２)", "仕入先名(カナ)"]
            )
            arrProductNameHeaders = (
                ["商品名(漢字)"]
                if bNameInsertedOnly
                else ["商品名(漢字)", "商品名(カナ)"]
            )
            for iIndex, pszValue in enumerate(arrHeader):
                arrOutputHeader.append(pszValue)
                if iIndex == iSupplierCodeIndex:
                    arrOutputHeader.extend(arrSupplierNameHeaders)
                if iIndex == iProductCodeIndex:
                    arrOutputHeader.extend(arrProductNameHeaders)

            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput,
                    delimiter="\t",
                    lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerow(arrOutputHeader)
                for arrRow in objReader:
                    iRequiredLength = max(
                        len(arrHeader), iSupplierCodeIndex + 1, iProductCodeIndex + 1
                    )
                    arrPaddedRow = arrRow + [""] * max(0, iRequiredLength - len(arrRow))
                    pszSupplierCode = arrPaddedRow[iSupplierCodeIndex]
                    pszProductCode = arrPaddedRow[iProductCodeIndex]
                    arrOutputRow: List[str] = []
                    for iIndex, pszValue in enumerate(arrPaddedRow):
                        arrOutputRow.append(pszValue)
                        if iIndex == iSupplierCodeIndex:
                            arrSupplierNames = objSupplierLookup.get(
                                pszSupplierCode, ("", "", "")
                            )
                            arrOutputRow.extend(
                                arrSupplierNames[: len(arrSupplierNameHeaders)]
                            )
                        if iIndex == iProductCodeIndex:
                            arrProductNames = objProductLookup.get(
                                pszProductCode, ("", "")
                            )
                            arrOutputRow.extend(
                                arrProductNames[: len(arrProductNameHeaders)]
                            )
                    objWriter.writerow(arrOutputRow)
    except ConversionError:
        raise
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "step0001 TSVの読み込みまたはstep0002 TSVの書き込みに失敗しました: "
            + str(objException)
        ) from objException

    return pszOutputPath


def create_supplier_step0002_tsv(
    pszPriceTsvPath: str,
    pszSupplierTsvPath: str,
    pszProductTsvPath: str,
) -> str:
    """仕入先名3列・商品名2列を追加したstep0002 TSVを作成します。"""
    return _create_supplier_step0002_tsv(
        pszPriceTsvPath, pszSupplierTsvPath, pszProductTsvPath, False
    )


def create_supplier_step0002_name_inserted_tsv(
    pszPriceTsvPath: str,
    pszSupplierTsvPath: str,
    pszProductTsvPath: str,
) -> str:
    """仕入先名1列・商品名1列を追加した名挿入step0002 TSVを作成します。"""
    return _create_supplier_step0002_tsv(
        pszPriceTsvPath, pszSupplierTsvPath, pszProductTsvPath, True
    )


def create_inventory_step0002_tsv(
    pszInventoryTsvPath: str, pszProductTsvPath: str
) -> str:
    """商品名2列を商品コードの直後に加えた在庫step0002 TSVを作成します。"""
    return _create_inventory_step0002_tsv(
        pszInventoryTsvPath, pszProductTsvPath, False
    )


def create_inventory_step0002_name_inserted_tsv(
    pszInventoryTsvPath: str, pszProductTsvPath: str
) -> str:
    """商品名(漢字)を商品コードの直後に加えた在庫TSVを作成します。"""
    return _create_inventory_step0002_tsv(
        pszInventoryTsvPath, pszProductTsvPath, True
    )


def _create_inventory_step0002_tsv(
    pszInventoryTsvPath: str, pszProductTsvPath: str, bNameInsertedOnly: bool
) -> str:
    pszInventoryTsvPath = os.path.abspath(pszInventoryTsvPath)
    pszProductTsvPath = os.path.abspath(pszProductTsvPath)
    pszDirectory, pszFileName = os.path.split(pszInventoryTsvPath)
    if pszFileName.startswith("step0001_"):
        pszFileName = pszFileName[len("step0001_") :]
    if pszFileName.startswith("在庫マスタ"):
        pszName = "商品名挿入" if bNameInsertedOnly else "商品名漢字カナ挿入"
        pszFileName = "在庫マスタ_" + pszName + pszFileName[len("在庫マスタ") :]
    pszOutputPath = os.path.join(pszDirectory, "step0002_" + pszFileName)

    try:
        objProductLookup = read_master_lookup(
            pszProductTsvPath,
            ["商品コ－ド", "商品コード"],
            ["商品名(漢字)", "商品名(カナ)"],
        )
        with open(pszInventoryTsvPath, "r", encoding="utf-8", newline="") as objInput:
            objReader = csv.reader(objInput, delimiter="\t")
            arrHeader = next(objReader, None)
            if arrHeader is None:
                raise ConversionError("在庫マスタTSVに見出し行がありません。")
            iProductCodeIndex = find_tsv_header_index(
                arrHeader, ["商品コード", "商品コ－ド"], pszInventoryTsvPath
            )
            arrNameHeaders = ["商品名(漢字)"] if bNameInsertedOnly else [
                "商品名(漢字)", "商品名(カナ)"
            ]
            arrOutputHeader = list(arrHeader)
            arrOutputHeader[iProductCodeIndex + 1 : iProductCodeIndex + 1] = arrNameHeaders

            with open(pszOutputPath, "w", encoding="utf-8", newline="") as objOutput:
                objWriter = csv.writer(
                    objOutput,
                    delimiter="\t",
                    lineterminator="\r\n",
                    quoting=csv.QUOTE_MINIMAL,
                )
                objWriter.writerow(arrOutputHeader)
                for arrRow in objReader:
                    arrPaddedRow = arrRow + [""] * max(0, len(arrHeader) - len(arrRow))
                    pszProductCode = arrPaddedRow[iProductCodeIndex]
                    arrProductNames = objProductLookup.get(pszProductCode, ("", ""))
                    arrOutputRow = list(arrPaddedRow)
                    arrOutputRow[iProductCodeIndex + 1 : iProductCodeIndex + 1] = (
                        list(arrProductNames[: len(arrNameHeaders)])
                    )
                    objWriter.writerow(arrOutputRow)
    except ConversionError:
        raise
    except (OSError, UnicodeError, csv.Error) as objException:
        raise ConversionError(
            "在庫または商品マスタTSVの読み込み・step0002 TSVの書き込みに失敗しました: "
            + str(objException)
        ) from objException
    return pszOutputPath


def find_step0001_master_paths(
    pszStep0001Path: str,
) -> Optional[Tuple[str, str, str]]:
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in (
        PRICE_MASTER_STEP0001_PREFIX,
        CUSTOMER_MASTER_STEP0001_PREFIX,
        PRODUCT_MASTER_STEP0001_PREFIX,
    ):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix) :]
            if not pszSuffix.lower().endswith(".tsv"):
                return None
            return (
                os.path.join(pszDirectory, PRICE_MASTER_STEP0001_PREFIX + pszSuffix),
                os.path.join(pszDirectory, CUSTOMER_MASTER_STEP0001_PREFIX + pszSuffix),
                os.path.join(pszDirectory, PRODUCT_MASTER_STEP0001_PREFIX + pszSuffix),
            )
    return None


def create_step0002_tsv_if_ready(
    pszStep0001Path: str,
) -> Tuple[Optional[str], Optional[str], Optional[str], List[str]]:
    arrMasterPaths = find_step0001_master_paths(pszStep0001Path)
    if arrMasterPaths is None:
        return None, None, None, []
    pszPriceTsvPath, pszCustomerTsvPath, pszProductTsvPath = arrMasterPaths
    arrMissingPaths = [pszPath for pszPath in arrMasterPaths if not os.path.isfile(pszPath)]
    if arrMissingPaths:
        return None, None, None, arrMissingPaths
    pszStep0002Path = create_step0002_tsv(
        pszPriceTsvPath, pszCustomerTsvPath, pszProductTsvPath
    )
    pszStep0002NameInsertedPath = create_step0002_name_inserted_tsv(
        pszPriceTsvPath, pszCustomerTsvPath, pszProductTsvPath
    )
    pszExcelPath = create_step0002_excel_file(
        pszStep0002Path, pszStep0002NameInsertedPath
    )
    return pszStep0002Path, pszStep0002NameInsertedPath, pszExcelPath, []


def find_step0001_supplier_master_paths(
    pszStep0001Path: str,
) -> Optional[Tuple[str, str, str]]:
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in (
        SUPPLIER_PRICE_MASTER_STEP0001_PREFIX,
        SUPPLIER_MASTER_STEP0001_PREFIX,
        PRODUCT_MASTER_STEP0001_PREFIX,
    ):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix) :]
            if not pszSuffix.lower().endswith(".tsv"):
                return None
            return (
                os.path.join(pszDirectory, SUPPLIER_PRICE_MASTER_STEP0001_PREFIX + pszSuffix),
                os.path.join(pszDirectory, SUPPLIER_MASTER_STEP0001_PREFIX + pszSuffix),
                os.path.join(pszDirectory, PRODUCT_MASTER_STEP0001_PREFIX + pszSuffix),
            )
    return None


def create_supplier_step0002_tsv_if_ready(
    pszStep0001Path: str,
) -> Tuple[Optional[str], Optional[str], Optional[str], List[str]]:
    arrMasterPaths = find_step0001_supplier_master_paths(pszStep0001Path)
    if arrMasterPaths is None:
        return None, None, None, []
    pszPriceTsvPath, pszSupplierTsvPath, pszProductTsvPath = arrMasterPaths
    arrMissingPaths = [pszPath for pszPath in arrMasterPaths if not os.path.isfile(pszPath)]
    if arrMissingPaths:
        return None, None, None, arrMissingPaths
    pszStep0002Path = create_supplier_step0002_tsv(
        pszPriceTsvPath, pszSupplierTsvPath, pszProductTsvPath
    )
    pszStep0002NameInsertedPath = create_supplier_step0002_name_inserted_tsv(
        pszPriceTsvPath, pszSupplierTsvPath, pszProductTsvPath
    )
    pszExcelPath = create_step0002_excel_file(
        pszStep0002Path, pszStep0002NameInsertedPath, True
    )
    return pszStep0002Path, pszStep0002NameInsertedPath, pszExcelPath, []


def find_step0001_inventory_master_paths(
    pszStep0001Path: str,
) -> Optional[Tuple[str, str]]:
    pszDirectory, pszFileName = os.path.split(os.path.abspath(pszStep0001Path))
    for pszPrefix in (INVENTORY_MASTER_STEP0001_PREFIX, PRODUCT_MASTER_STEP0001_PREFIX):
        if pszFileName.startswith(pszPrefix):
            pszSuffix = pszFileName[len(pszPrefix) :]
            if not pszSuffix.lower().endswith(".tsv"):
                return None
            return (
                os.path.join(pszDirectory, INVENTORY_MASTER_STEP0001_PREFIX + pszSuffix),
                os.path.join(pszDirectory, PRODUCT_MASTER_STEP0001_PREFIX + pszSuffix),
            )
    return None


def create_inventory_step0002_tsv_if_ready(
    pszStep0001Path: str,
) -> Tuple[Optional[str], Optional[str], Optional[str], List[str]]:
    arrMasterPaths = find_step0001_inventory_master_paths(pszStep0001Path)
    if arrMasterPaths is None:
        return None, None, None, []
    pszInventoryTsvPath, pszProductTsvPath = arrMasterPaths
    pszInputFileName = os.path.basename(os.path.abspath(pszStep0001Path))
    if (
        not pszInputFileName.startswith(INVENTORY_MASTER_STEP0001_PREFIX)
        and not os.path.isfile(pszInventoryTsvPath)
    ):
        return None, None, None, []
    arrMissingPaths = [pszPath for pszPath in arrMasterPaths if not os.path.isfile(pszPath)]
    if arrMissingPaths:
        return None, None, None, arrMissingPaths
    pszStep0002Path = create_inventory_step0002_tsv(
        pszInventoryTsvPath, pszProductTsvPath
    )
    pszStep0002NameInsertedPath = create_inventory_step0002_name_inserted_tsv(
        pszInventoryTsvPath, pszProductTsvPath
    )
    pszExcelPath = create_step0002_excel_file(
        pszStep0002Path, pszStep0002NameInsertedPath
    )
    return pszStep0002Path, pszStep0002NameInsertedPath, pszExcelPath, []


def create_step0002_excel_file(
    pszStep0002Path: str, pszStep0002NameInsertedPath: str,
    bSupplierPrice: bool = False,
) -> str:
    """2つのstep0002 TSVを指定シート名のExcelブックにまとめます。"""
    pszDirectory, pszFileName = os.path.split(pszStep0002Path)
    if not pszFileName.startswith("step0002_"):
        raise ConversionError("step0002 TSVのファイル名が不正です: " + pszFileName)
    pszExcelPath = os.path.join(
        pszDirectory, os.path.splitext(pszFileName[len("step0002_") :])[0] + ".xlsx"
    )

    arrNumericHeaders = EXCEL_NUMERIC_HEADERS
    if bSupplierPrice:
        arrNumericHeaders = arrNumericHeaders | SUPPLIER_EXCEL_NUMERIC_HEADERS
    arrSheetTextRanges: List[str] = []
    try:
        objWorkbook = Workbook()
        for iIndex, (pszTsvPath, pszSheetName) in enumerate(
            (
                (pszStep0002Path, "カナあり"),
                (pszStep0002NameInsertedPath, "カナなし"),
            )
        ):
            objSheet = (
                objWorkbook.active if iIndex == 0 else objWorkbook.create_sheet()
            )
            objSheet.title = pszSheetName
            arrHeaders: List[str] = []
            arrIgnoredCells: List[str] = []
            iLastRow = 0
            with open(pszTsvPath, "r", encoding="utf-8", newline="") as objInput:
                for iRow, arrValues in enumerate(
                    csv.reader(objInput, delimiter="\t"), start=1
                ):
                    iLastRow = iRow
                    if iRow == 1:
                        arrHeaders = arrValues
                    for iColumn, pszValue in enumerate(arrValues, start=1):
                        pszHeader = (
                            arrHeaders[iColumn - 1]
                            if iColumn <= len(arrHeaders)
                            else ""
                        )
                        if (
                            iRow > 1
                            and pszHeader in arrNumericHeaders
                            and pszValue
                        ):
                            try:
                                objValue = Decimal(pszValue)
                                if not objValue.is_finite():
                                    raise InvalidOperation
                            except InvalidOperation:
                                objValue = pszValue
                                arrIgnoredCells.append(
                                    get_column_letter(iColumn) + str(iRow)
                                )
                            else:
                                if len(objValue.as_tuple().digits) > 15:
                                    objValue = pszValue
                                    arrIgnoredCells.append(
                                        get_column_letter(iColumn) + str(iRow)
                                    )
                                elif objValue == objValue.to_integral_value():
                                    objValue = int(objValue)
                            objCell = objSheet.cell(iRow, iColumn, objValue)
                            if isinstance(objValue, str):
                                objCell.data_type = "s"
                                objCell.number_format = "@"
                        else:
                            objCell = objSheet.cell(iRow, iColumn, pszValue)
                            objCell.data_type = "s"
                            objCell.number_format = "@"
            if iLastRow > 1:
                arrTextColumnRanges = [
                    get_column_letter(iColumn)
                    + "2:"
                    + get_column_letter(iColumn)
                    + str(iLastRow)
                    for iColumn, pszHeader in enumerate(arrHeaders, start=1)
                    if pszHeader not in arrNumericHeaders
                ]
                arrSheetTextRanges.append(" ".join(arrTextColumnRanges))
            else:
                arrSheetTextRanges.append("")
            if arrIgnoredCells:
                arrSheetTextRanges[-1] = " ".join(
                    filter(None, [arrSheetTextRanges[-1], " ".join(arrIgnoredCells)])
                )
        adjust_excel_column_widths(objWorkbook)
        objWorkbook.save(pszExcelPath)
        ignore_excel_text_number_warnings(pszExcelPath, arrSheetTextRanges)
    except (
        OSError,
        UnicodeError,
        csv.Error,
        ValueError,
        IllegalCharacterError,
    ) as objException:
        raise ConversionError(
            "step0002 TSVの読み込みまたはExcelファイルの作成に失敗しました: "
            + str(objException)
        ) from objException
    return pszExcelPath


def adjust_excel_column_widths(objWorkbook: Workbook) -> None:
    """各シートの内容に合わせて幅を調整し、25を上限にします。"""
    for objSheet in objWorkbook.worksheets:
        for arrColumnCells in objSheet.iter_cols():
            iMaximumWidth = 0
            for objCell in arrColumnCells:
                if objCell.value is None:
                    continue
                pszValue = str(objCell.value)
                iCellWidth = sum(
                    2 if unicodedata.east_asian_width(pszCharacter) in ("F", "W") else 1
                    for pszCharacter in pszValue
                )
                iMaximumWidth = max(iMaximumWidth, iCellWidth)
            iColumn = arrColumnCells[0].column
            objSheet.column_dimensions[get_column_letter(iColumn)].width = min(
                max(1, iMaximumWidth), EXCEL_MAX_COLUMN_WIDTH
            )


def ignore_excel_text_number_warnings(
    pszExcelPath: str, arrSheetTextRanges: List[str]
) -> None:
    """文字列で保持する列に「数値が文字列」警告の無視範囲を設定します。"""
    pszTemporaryPath = ""
    try:
        with tempfile.NamedTemporaryFile(
            prefix="excel_ignored_errors_",
            suffix=".xlsx",
            dir=os.path.dirname(pszExcelPath),
            delete=False,
        ) as objTemporaryFile:
            pszTemporaryPath = objTemporaryFile.name

        pszSpreadsheetNamespace = (
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        )
        ElementTree.register_namespace("", pszSpreadsheetNamespace)
        with zipfile.ZipFile(pszExcelPath, "r") as objSourceZip:
            with zipfile.ZipFile(
                pszTemporaryPath, "w", compression=zipfile.ZIP_DEFLATED
            ) as objOutputZip:
                for objZipInfo in objSourceZip.infolist():
                    objData = objSourceZip.read(objZipInfo.filename)
                    pszName = objZipInfo.filename
                    if pszName.startswith("xl/worksheets/sheet") and pszName.endswith(
                        ".xml"
                    ):
                        pszSheetNumber = os.path.splitext(
                            os.path.basename(pszName)
                        )[0][len("sheet") :]
                        if pszSheetNumber.isdigit():
                            iSheetIndex = int(pszSheetNumber) - 1
                            if (
                                iSheetIndex < len(arrSheetTextRanges)
                                and arrSheetTextRanges[iSheetIndex]
                            ):
                                objRoot = ElementTree.fromstring(objData)
                                pszIgnoredErrorsTag = (
                                    "{" + pszSpreadsheetNamespace + "}ignoredErrors"
                                )
                                objIgnoredErrors = ElementTree.Element(
                                    pszIgnoredErrorsTag
                                )
                                objIgnoredError = ElementTree.SubElement(
                                    objIgnoredErrors,
                                    "{" + pszSpreadsheetNamespace + "}ignoredError",
                                )
                                objIgnoredError.set(
                                    "sqref", arrSheetTextRanges[iSheetIndex]
                                )
                                objIgnoredError.set("numberStoredAsText", "1")
                                arrTrailingTags = {
                                    "drawing",
                                    "legacyDrawing",
                                    "legacyDrawingHF",
                                    "picture",
                                    "oleObjects",
                                    "controls",
                                    "webPublishItems",
                                    "tableParts",
                                    "extLst",
                                }
                                iInsertIndex = len(objRoot)
                                for iIndex, objChild in enumerate(objRoot):
                                    pszChildTag = objChild.tag.rsplit("}", 1)[-1]
                                    if pszChildTag in arrTrailingTags:
                                        iInsertIndex = iIndex
                                        break
                                objRoot.insert(iInsertIndex, objIgnoredErrors)
                                objData = ElementTree.tostring(
                                    objRoot,
                                    encoding="utf-8",
                                    xml_declaration=True,
                                )
                    objOutputZip.writestr(objZipInfo, objData)
        os.replace(pszTemporaryPath, pszExcelPath)
    except (OSError, ValueError, zipfile.BadZipFile, ElementTree.ParseError) as objException:
        if pszTemporaryPath and os.path.exists(pszTemporaryPath):
            os.remove(pszTemporaryPath)
        raise ConversionError(
            "Excelの文字列セル警告設定に失敗しました: " + str(objException)
        ) from objException


def main() -> int:
    objParser = argparse.ArgumentParser(
        description="CSVをBOMなしUTF-8のTSVへ変換します。"
    )
    objParser.add_argument("input_csv_path", help="変換するCSVファイルのパス")
    objArgs = objParser.parse_args()

    arrLogNotices: List[Tuple[str, str]] = []
    try:
        pszOutputPath = run_with_error_log(
            lambda: convert_csv_to_tsv(objArgs.input_csv_path),
            "入力検証・CSV読み込み・TSV作成", objArgs.input_csv_path, arrLogNotices,
        )
        pszStep0001Path = run_with_error_log(
            lambda: create_step0001_tsv(pszOutputPath),
            "step0001 TSV作成", objArgs.input_csv_path, arrLogNotices,
        )
        pszStep0001ExcelPath = run_with_error_log(
            lambda: create_step0001_excel_file(pszStep0001Path),
            "step0001 Excel作成", objArgs.input_csv_path, arrLogNotices,
        )
        pszStep0002CopyPath = run_with_error_log(
            lambda: copy_step0001_tsv_to_step0002(pszStep0001Path),
            "step0001同内容step0002 TSV作成", pszStep0001Path, arrLogNotices,
        )
        objProductClassificationResult = create_product_classification_step0002_if_ready(
            pszStep0001Path
        )
        (
            pszStep0002Path,
            pszStep0002NameInsertedPath,
            pszExcelPath,
            arrMissingPaths,
        ) = run_with_error_log(
            lambda: create_step0002_tsv_if_ready(pszStep0001Path),
            "得意先step0002・Excel作成", pszStep0001Path, arrLogNotices,
            find_step0001_master_paths(pszStep0001Path), True,
        )
        (
            pszInventoryStep0002Path,
            pszInventoryNameInsertedPath,
            pszInventoryExcelPath,
            arrInventoryMissingPaths,
        ) = run_with_error_log(
            lambda: create_inventory_step0002_tsv_if_ready(pszStep0001Path),
            "在庫step0002・Excel作成", pszStep0001Path, arrLogNotices,
            find_step0001_inventory_master_paths(pszStep0001Path), True,
        )
        (
            pszSupplierStep0002Path,
            pszSupplierNameInsertedPath,
            pszSupplierExcelPath,
            arrSupplierMissingPaths,
        ) = run_with_error_log(
            lambda: create_supplier_step0002_tsv_if_ready(pszStep0001Path),
            "仕入先step0002・Excel作成", pszStep0001Path, arrLogNotices,
            find_step0001_supplier_master_paths(pszStep0001Path), True,
        )
        objStep0003Paths, arrStep0003MissingPaths = run_with_error_log(
            lambda: create_product_step0003_if_ready(pszStep0001Path),
            "商品マスタstep0003 TSV作成", pszStep0001Path, arrLogNotices,
        )
        objStep0003ExcelPaths = None
        if objStep0003Paths:
            objStep0003ExcelPaths = run_with_error_log(
                lambda: create_product_step0003_excel_files(objStep0003Paths),
                "商品マスタstep0003 Excel作成", pszStep0001Path, arrLogNotices,
            )
        objCustomerStep0003Paths = create_customer_step0003_if_ready(pszStep0001Path)
        objCustomerStep0003ExcelPaths = None
        if objCustomerStep0003Paths:
            objCustomerStep0003ExcelPaths = run_with_error_log(
                lambda: create_customer_step0003_excel_files(objCustomerStep0003Paths),
                "得意先マスタstep0003 Excel作成", pszStep0001Path, arrLogNotices,
            )
        objSupplierStep0003Paths = create_supplier_step0003_if_ready(pszStep0001Path)
        objSupplierStep0003ExcelPaths = None
        if objSupplierStep0003Paths:
            objSupplierStep0003ExcelPaths = run_with_error_log(
                lambda: create_supplier_step0003_excel_files(objSupplierStep0003Paths),
                "仕入先マスタstep0003 Excel作成", pszStep0001Path, arrLogNotices,
            )
    except ConversionError as objException:
        print("エラー: " + str(objException), file=sys.stderr)
        for pszCategory, pszNotice in arrLogNotices:
            print(pszNotice, file=sys.stdout if pszCategory == "未作成" else sys.stderr)
        return 1

    print("TSVを作成しました: " + pszOutputPath)
    print("step0001 TSVを作成しました: " + pszStep0001Path)
    print("step0001 Excelファイルを作成しました: " + pszStep0001ExcelPath)
    print("step0001と同内容のstep0002 TSVを作成しました: " + pszStep0002CopyPath)
    if objStep0003Paths:
        for pszCreatedPath in objStep0003Paths:
            print("商品マスタstep0003 TSVを作成しました: " + pszCreatedPath)
        for pszCreatedPath in objStep0003ExcelPaths:
            print("商品マスタstep0003 Excelを作成しました: " + pszCreatedPath)
    elif arrStep0003MissingPaths:
        print("商品マスタstep0003 TSVは未作成です。不足ファイル:")
        for pszMissingPath in arrStep0003MissingPaths:
            print("  " + pszMissingPath)
    if objCustomerStep0003Paths:
        for pszCreatedPath in objCustomerStep0003Paths:
            print("得意先マスタstep0003 TSVを作成しました: " + pszCreatedPath)
        for pszCreatedPath in objCustomerStep0003ExcelPaths:
            print("得意先マスタstep0003 Excelを作成しました: " + pszCreatedPath)
    if objSupplierStep0003Paths:
        for pszCreatedPath in objSupplierStep0003Paths:
            print("仕入先マスタstep0003 TSVを作成しました: " + pszCreatedPath)
        for pszCreatedPath in objSupplierStep0003ExcelPaths:
            print("仕入先マスタstep0003 Excelを作成しました: " + pszCreatedPath)
    if objProductClassificationResult:
        for pszCreatedPath in objProductClassificationResult:
            if pszCreatedPath:
                print("商品分類挿入ファイルを作成しました: " + pszCreatedPath)
    if pszStep0002Path:
        print("step0002 TSVを作成しました: " + pszStep0002Path)
    if pszStep0002NameInsertedPath:
        print("名挿入step0002 TSVを作成しました: " + pszStep0002NameInsertedPath)
    if pszExcelPath:
        print("Excelファイルを作成しました: " + pszExcelPath)
    elif arrMissingPaths:
        print("step0002 TSVは未作成です。不足ファイル:")
        for pszMissingPath in arrMissingPaths:
            print("  " + pszMissingPath)
    if pszInventoryStep0002Path:
        print("在庫step0002 TSVを作成しました: " + pszInventoryStep0002Path)
    if pszInventoryNameInsertedPath:
        print(
            "在庫名挿入step0002 TSVを作成しました: "
            + pszInventoryNameInsertedPath
        )
    if pszInventoryExcelPath:
        print("在庫Excelファイルを作成しました: " + pszInventoryExcelPath)
    elif arrInventoryMissingPaths:
        print("在庫step0002 TSVは未作成です。不足ファイル:")
        for pszMissingPath in arrInventoryMissingPaths:
            print("  " + pszMissingPath)
    if pszSupplierStep0002Path:
        print("仕入先step0002 TSVを作成しました: " + pszSupplierStep0002Path)
    if pszSupplierNameInsertedPath:
        print("仕入先名挿入step0002 TSVを作成しました: " + pszSupplierNameInsertedPath)
    if pszSupplierExcelPath:
        print("仕入先Excelファイルを作成しました: " + pszSupplierExcelPath)
    elif arrSupplierMissingPaths:
        print("仕入先step0002 TSVは未作成です。不足ファイル:")
        for pszMissingPath in arrSupplierMissingPaths:
            print("  " + pszMissingPath)
    for pszCategory, pszNotice in arrLogNotices:
        print(pszNotice, file=sys.stdout if pszCategory == "未作成" else sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
