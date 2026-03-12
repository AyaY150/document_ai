from fastapi import FastAPI, Form
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.templating import Jinja2Templates
from fastapi.requests import Request

from openpyxl import load_workbook
from docx import Document
from datetime import datetime, timedelta
from pathlib import Path
import re

app = FastAPI()

templates = Jinja2Templates(directory="templates")


@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


def clean_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", name)
    cleaned = cleaned.strip()
    if not cleaned:
        cleaned = "document"
    return cleaned


def format_yen(value: int) -> str:
    return f"{value:,} 円"


@app.post("/generate")
def generate(
    company: str = Form(...),
    person: str = Form(""),
    title: str = Form(...),
    output_name: str = Form(...),
    doc_type: str = Form(...),
    filetype: str = Form(...),

    estimate_no: str = Form(""),
    invoice_no: str = Form(""),
    valid_until: str = Form(""),
    remarks: str = Form(""),

    # 見積書用
    engineer_unit_price: str = Form(""),
    settlement_range: str = Form(""),
    work_period: str = Form(""),
    work_place: str = Form(""),
    payment_terms: str = Form("月末締め翌月末払い"),

    # 請求書用
    billing_period: str = Form(""),
    payment_due_date: str = Form(""),
    payment_method: str = Form("銀行振込"),
    bank_info: str = Form("○○銀行 ○○支店 普通 1234567 カ）サンプル"),

    # 明細
    item1: str = Form(""),
    qty1: int = Form(0),
    unit_price1: int = Form(0),

    item2: str = Form(""),
    qty2: int = Form(0),
    unit_price2: int = Form(0),

    item3: str = Form(""),
    qty3: int = Form(0),
    unit_price3: int = Form(0),

    item4: str = Form(""),
    qty4: int = Form(0),
    unit_price4: int = Form(0),

    item5: str = Form(""),
    qty5: int = Form(0),
    unit_price5: int = Form(0)
):
    safe_name = clean_filename(output_name)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    today = datetime.now().strftime("%Y/%m/%d")

    if not estimate_no:
        estimate_no = f"EST-{datetime.now().strftime('%Y%m%d-%H%M%S')}"

    if not invoice_no:
        invoice_no = f"INV-{datetime.now().strftime('%Y%m%d-%H%M%S')}"

    if not valid_until:
        valid_until = (datetime.now() + timedelta(days=30)).strftime("%Y/%m/%d")

    if not payment_due_date:
        payment_due_date = (datetime.now() + timedelta(days=14)).strftime("%Y/%m/%d")

    amount1 = qty1 * unit_price1
    amount2 = qty2 * unit_price2
    amount3 = qty3 * unit_price3
    amount4 = qty4 * unit_price4
    amount5 = qty5 * unit_price5

    subtotal = amount1 + amount2 + amount3 + amount4 + amount5
    tax = int(subtotal * 0.1)
    total_amount = subtotal + tax

    if filetype == "excel":
        template_path = Path("template_files") / f"{doc_type}_template.xlsx"
        file_path = f"{safe_name}_{timestamp}.xlsx"

        wb = load_workbook(template_path)
        ws = wb.active

        if doc_type == "estimate":
            # 宛先
            ws["B7"] = company
            ws["B8"] = f"{person} 様" if person else "御中"

            # 発行情報
            ws["H3"] = today
            ws["H5"] = estimate_no

            # 自社情報
            ws["G7"] = "株式会社サンプル"
            ws["G8"] = "〒000-0000 東京都○○区○○ 1-2-3"
            ws["G9"] = "○○ビル 5F"
            ws["G10"] = "TEL: 03-1234-5678"
            ws["G11"] = "Email: info@example.com"

            # 上部条件ブロック
            ws["D14"] = title
            ws["D15"] = engineer_unit_price
            ws["D16"] = settlement_range
            ws["D17"] = work_period
            ws["D18"] = work_place
            ws["D19"] = payment_terms

            # 御見積金額
            ws["D21"] = f"¥ {format(total_amount, ',')}"

            # 明細
            ws["B24"] = item1
            ws["F24"] = qty1 if qty1 != 0 else ""
            ws["G24"] = format_yen(unit_price1) if unit_price1 != 0 else ""
            ws["I24"] = format_yen(amount1) if amount1 != 0 else ""

            ws["B25"] = item2
            ws["F25"] = qty2 if qty2 != 0 else ""
            ws["G25"] = format_yen(unit_price2) if unit_price2 != 0 else ""
            ws["I25"] = format_yen(amount2) if amount2 != 0 else ""

            ws["B26"] = item3
            ws["F26"] = qty3 if qty3 != 0 else ""
            ws["G26"] = format_yen(unit_price3) if unit_price3 != 0 else ""
            ws["I26"] = format_yen(amount3) if amount3 != 0 else ""

            ws["B27"] = item4
            ws["F27"] = qty4 if qty4 != 0 else ""
            ws["G27"] = format_yen(unit_price4) if unit_price4 != 0 else ""
            ws["I27"] = format_yen(amount4) if amount4 != 0 else ""

            ws["B28"] = item5
            ws["F28"] = qty5 if qty5 != 0 else ""
            ws["G28"] = format_yen(unit_price5) if unit_price5 != 0 else ""
            ws["I28"] = format_yen(amount5) if amount5 != 0 else ""

            # 集計
            ws["I30"] = format_yen(subtotal)
            ws["I31"] = format_yen(tax)
            ws["I32"] = format_yen(total_amount)

            # 備考
            ws["B35"] = remarks if remarks else "特記事項なし"

        elif doc_type == "invoice":
            # 宛先
            ws["B7"] = company
            ws["B8"] = f"{person} 様" if person else "御中"

            # 発行情報
            ws["H3"] = today
            ws["H5"] = invoice_no

            # 自社情報
            ws["G7"] = "株式会社サンプル"
            ws["G8"] = "〒000-0000 東京都○○区○○ 1-2-3"
            ws["G9"] = "○○ビル 5F"
            ws["G10"] = "TEL: 03-1234-5678"
            ws["G11"] = "Email: info@example.com"

            # 条件ブロック
            ws["D14"] = title
            ws["D15"] = billing_period if billing_period else "対象期間未設定"
            ws["D16"] = payment_due_date
            ws["D17"] = payment_method

            # 御請求金額
            ws["D19"] = f"¥ {format(total_amount, ',')}"

            # 明細
            ws["B22"] = item1
            ws["F22"] = qty1 if qty1 != 0 else ""
            ws["G22"] = format_yen(unit_price1) if unit_price1 != 0 else ""
            ws["I22"] = format_yen(amount1) if amount1 != 0 else ""

            ws["B23"] = item2
            ws["F23"] = qty2 if qty2 != 0 else ""
            ws["G23"] = format_yen(unit_price2) if unit_price2 != 0 else ""
            ws["I23"] = format_yen(amount2) if amount2 != 0 else ""

            ws["B24"] = item3
            ws["F24"] = qty3 if qty3 != 0 else ""
            ws["G24"] = format_yen(unit_price3) if unit_price3 != 0 else ""
            ws["I24"] = format_yen(amount3) if amount3 != 0 else ""

            ws["B25"] = item4
            ws["F25"] = qty4 if qty4 != 0 else ""
            ws["G25"] = format_yen(unit_price4) if unit_price4 != 0 else ""
            ws["I25"] = format_yen(amount4) if amount4 != 0 else ""

            ws["B26"] = item5
            ws["F26"] = qty5 if qty5 != 0 else ""
            ws["G26"] = format_yen(unit_price5) if unit_price5 != 0 else ""
            ws["I26"] = format_yen(amount5) if amount5 != 0 else ""

            # 集計
            ws["I28"] = format_yen(subtotal)
            ws["I29"] = format_yen(tax)
            ws["I30"] = format_yen(total_amount)

            # 振込先
            ws["B33"] = bank_info

            # 備考
            ws["B37"] = remarks if remarks else "特記事項なし"


        else:
            # 仮の簡易処理
            ws["B2"] = company
            ws["B3"] = person
            ws["B4"] = title
            ws["B5"] = format_yen(total_amount)

        wb.save(file_path)

        return FileResponse(
            path=file_path,
            filename=file_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    elif filetype == "word":
        template_path = Path("template_files") / f"{doc_type}_template.docx"
        file_path = f"{safe_name}_{timestamp}.docx"

        doc = Document(template_path)

        for paragraph in doc.paragraphs:
            paragraph.text = paragraph.text.replace("{{company}}", company)
            paragraph.text = paragraph.text.replace("{{person}}", person)
            paragraph.text = paragraph.text.replace("{{title}}", title)
            paragraph.text = paragraph.text.replace("{{amount}}", format_yen(total_amount))
            paragraph.text = paragraph.text.replace("{{date}}", today)
            paragraph.text = paragraph.text.replace("{{estimate_no}}", estimate_no)
            paragraph.text = paragraph.text.replace("{{invoice_no}}", invoice_no)
            paragraph.text = paragraph.text.replace("{{valid_until}}", valid_until)
            paragraph.text = paragraph.text.replace("{{remarks}}", remarks if remarks else "特記事項なし")
            paragraph.text = paragraph.text.replace("{{engineer_unit_price}}", engineer_unit_price)
            paragraph.text = paragraph.text.replace("{{settlement_range}}", settlement_range)
            paragraph.text = paragraph.text.replace("{{work_period}}", work_period)
            paragraph.text = paragraph.text.replace("{{work_place}}", work_place)
            paragraph.text = paragraph.text.replace("{{payment_terms}}", payment_terms)
            paragraph.text = paragraph.text.replace("{{billing_period}}", billing_period)
            paragraph.text = paragraph.text.replace("{{payment_due_date}}", payment_due_date)
            paragraph.text = paragraph.text.replace("{{payment_method}}", payment_method)
            paragraph.text = paragraph.text.replace("{{bank_info}}", bank_info)

        doc.save(file_path)

        return FileResponse(
            path=file_path,
            filename=file_path,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    return {"message": "ファイル種別が正しくありません"}