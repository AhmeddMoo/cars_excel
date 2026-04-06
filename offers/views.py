from django.shortcuts import render
from django.http import HttpResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from io import BytesIO


def home(request):
    return render(request, 'home.html')


def format_sheet(ws):
    headers = ["Customer Name", "Phone", "Car Type", "Offer", "Date", "Time"]

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F81BD")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 15
    ws.column_dimensions["F"].width = 15


def style_rows(ws):
    for row_num, row in enumerate(
        ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=6),
        start=2
    ):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")

        if row_num % 2 == 0:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor="D9E1F2")

def download_excel(request):
    if request.method == "POST":
        customer_name = request.POST.get("customer_name")
        phone = request.POST.get("phone")
        car_type = request.POST.get("car_type")
        offer = request.POST.get("offer")
        date = request.POST.get("date")
        time = request.POST.get("time")
        file_option = request.POST.get("file_option")
        uploaded_file = request.FILES.get("excel_file")

        # لو Create New
        if file_option == "new":
            wb = Workbook()
            ws = wb.active
            ws.title = "Offers Data"
            format_sheet(ws)

        # لو Update Existing
        elif file_option == "update":
            if not uploaded_file:
                return render(request, 'home.html', {
                    'error': 'Please upload an Excel file when choosing Update Existing.'
                })

            wb = load_workbook(uploaded_file)
            ws = wb.active

        # إضافة البيانات
        ws.append([customer_name, phone, car_type, offer, date, time])

        # تنسيق الصفوف
        style_rows(ws)

        # حفظ الملف في الذاكرة
        output = BytesIO()
        wb.save(output)
        output.seek(0)

        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = 'attachment; filename=car_offer.xlsx'
        return response

    return render(request, 'home.html')