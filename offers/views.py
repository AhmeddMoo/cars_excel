from django.shortcuts import render
from django.http import HttpResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
import os

def home(request):
    return render(request, 'home.html')


def download_excel(request):
    if request.method == "POST":
        customer_name = request.POST.get("customer_name")
        phone = request.POST.get("phone")
        car_type = request.POST.get("car_type")
        offer = request.POST.get("offer")
        date = request.POST.get("date")
        time = request.POST.get("time")
        file_option = request.POST.get("file_option")  # new or update

        file_name = "car_offer.xlsx"

        headers = ["Customer Name", "Phone", "Car Type", "Offer", "Date", "Time"]

        # لو المستخدم اختار Create New
        if file_option == "new":
            wb = Workbook()
            ws = wb.active
            ws.title = "Offers Data"
            ws.append(headers)

            # تنسيق رأس الجدول
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="4F81BD")
                cell.alignment = Alignment(horizontal="center")

            # عرض الأعمدة
            ws.column_dimensions["A"].width = 20
            ws.column_dimensions["B"].width = 15
            ws.column_dimensions["C"].width = 15
            ws.column_dimensions["D"].width = 20
            ws.column_dimensions["E"].width = 15
            ws.column_dimensions["F"].width = 15

        # لو اختار Update Existing
        elif file_option == "update":
            if os.path.exists(file_name):
                wb = load_workbook(file_name)
                ws = wb.active
            else:
                wb = Workbook()
                ws = wb.active
                ws.title = "Offers Data"
                ws.append(headers)
                for col_num, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col_num)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="4F81BD")
                    cell.alignment = Alignment(horizontal="center")
                ws.column_dimensions["A"].width = 20
                ws.column_dimensions["B"].width = 15
                ws.column_dimensions["C"].width = 15
                ws.column_dimensions["D"].width = 20
                ws.column_dimensions["E"].width = 15
                ws.column_dimensions["F"].width = 15

        # إضافة البيانات الجديدة
        ws.append([customer_name, phone, car_type, offer, date, time])

        # تنسيق كل البيانات: وسط + Zebra Striping
        for row_num, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=6), start=2):
            for cell in row:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            # لون متبادل للصفوف
            if row_num % 2 == 0:
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor="D9E1F2")  # أزرق فاتح

        # حفظ الملف على السيرفر
        wb.save(file_name)

        # تحميله للمستخدم
        response = HttpResponse(
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = f'attachment; filename={file_name}'

        wb.save(response)
        return response

    return render(request, 'home.html')