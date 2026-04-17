from django.shortcuts import render
from django.contrib.auth.decorators import login_required
from django.db.models import Q
from .models import Bank, Device, Inventory, UserProfile, LoginHistory
from .forms import InventoryForm
from django.http import HttpResponse
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from django.shortcuts import render, get_object_or_404, redirect
from django.db.models.functions import ExtractYear, ExtractMonth, ExtractDay
from django.core.paginator import Paginator
from django.contrib.auth import update_session_auth_hash
from django.contrib.auth.models import User
import logging

logger = logging.getLogger(__name__)


@login_required
def dashboard(request):
    banks = Bank.objects.all()
    devices = Device.objects.all()
    message = False
    error = None
    form = InventoryForm()

    if request.method == "POST":
        try:
            bank_name  = request.POST.get("bank", "")
            floor      = request.POST.get("floor", "")
            room       = request.POST.get("room", "")
            desk       = request.POST.get("desk", "")
            ip_address = request.POST.get("ip_address") or None

            # --- SESSION GA SAQLASH ---
            request.session['last_bank']  = bank_name
            request.session['last_floor'] = floor
            request.session['last_room']  = room
            # -------------------------

            bank = Bank.objects.filter(name=bank_name).first()

            device_list = request.POST.getlist("device[]")
            model_list  = request.POST.getlist("model_name[]")
            serial_list = request.POST.getlist("serial[]")
            port_list   = request.POST.getlist("port[]")

            for i in range(len(device_list)):
                device_name = device_list[i] if i < len(device_list) else ""
                model_name  = model_list[i]  if i < len(model_list)  else ""
                serial      = serial_list[i] if i < len(serial_list) else ""
                port        = port_list[i]   if i < len(port_list)   else ""

                device = Device.objects.filter(name=device_name).first()
                if not device:
                    continue

                Inventory.objects.create(
                    bank=bank,
                    device=device,
                    model_name=model_name,
                    room_number=room,
                    desk_number=desk,
                    floor_number=floor,
                    port_number=port,
                    serial_number=serial,
                    ip_address=ip_address,
                    operator=request.user,
                )

            message = True

        except Exception as e:
            logger.error(f"Dashboard saqlash xatosi: {e}")
            error = "Ma'lumot saqlanmadi! Qayta urinib ko'ring."

    # --- SESSION DAN OLISH ---
    last_bank  = request.session.get('last_bank', '')
    last_floor = request.session.get('last_floor', '')
    last_room  = request.session.get('last_room', '')
    # -------------------------

    return render(request, "dashboard.html", {
        "banks": banks,
        "devices": devices,
        "message": message,
        "error": error,
        "form": form,
        "last_bank":  last_bank,
        "last_floor": last_floor,
        "last_room":  last_room,
    })


@login_required
def search(request):
    try:
        results = Inventory.objects.select_related(
            'bank', 'device', 'operator'
        ).all()

        bank = request.GET.get("bank")
        floor  = request.GET.get("floor")
        room   = request.GET.get("room")
        desk   = request.GET.get("desk")
        port   = request.GET.get("port")
        device = request.GET.get("device")
        ip     = request.GET.get("ip")
        serial = request.GET.get("serial")

        if bank:
            results = results.filter(bank__name__icontains=bank)

        if floor:
            results = results.filter(floor_number__icontains=floor)
        if room:
            results = results.filter(room_number__icontains=room)
        if desk:
            results = results.filter(desk_number__icontains=desk)
        if port:
            results = results.filter(port_number__icontains=port)
        if device:
            results = results.filter(device__name__icontains=device)
        if ip:
            results = results.filter(ip_address__icontains=ip)
        if serial:
            results = results.filter(serial_number__icontains=serial)

        paginator = Paginator(results, 10)
        page_obj = paginator.get_page(request.GET.get("page"))

        return render(request, "search.html", {"results": page_obj})

    except Exception as e:
        logger.error(f"Qidiruv xatosi: {e}")
        return render(request, "search.html", {"results": None, "error": "Qidiruv xatosi yuz berdi!"})


@login_required
def reports(request):
    try:
        results = Inventory.objects.select_related(
            'bank', 'device', 'operator'
        ).all().annotate(
            year=ExtractYear("created_at"),
            month=ExtractMonth("created_at"),
            day=ExtractDay("created_at"),
        ).order_by("year", "month", "day")

        start_date = request.GET.get("start_date")
        end_date = request.GET.get("end_date")

        if start_date and end_date:
            results = Inventory.objects.select_related(
                'bank', 'device', 'operator'
            ).filter(
                created_at__date__range=[start_date, end_date]
            ).annotate(
                year=ExtractYear("created_at"),
                month=ExtractMonth("created_at"),
                day=ExtractDay("created_at"),
            ).order_by("year", "month", "day")

        paginator = Paginator(results, 10)
        page_number = request.GET.get("page")
        results = paginator.get_page(page_number)

        return render(request, "reports.html", {"results": results})

    except Exception as e:
        logger.error(f"Hisobotlar xatosi: {e}")
        return render(request, "reports.html", {"results": None, "error": "Hisobot yuklanmadi!"})


def export_word(request):
    try:
        from docx import Document
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        from collections import defaultdict

        start_date = request.GET.get("start_date")
        end_date = request.GET.get("end_date")

        data = Inventory.objects.select_related(
            'bank', 'device', 'operator'
        ).all().order_by("room_number", "desk_number")

        if start_date and end_date:
            data = data.filter(created_at__date__range=[start_date, end_date])

        document = Document()

        section = document.sections[0]
        section.page_width    = Cm(21.0)
        section.page_height   = Cm(29.7)
        section.left_margin   = Cm(2.0)
        section.right_margin  = Cm(0.5)
        section.top_margin    = Cm(1.5)
        section.bottom_margin = Cm(1.5)

        TOTAL_WIDTH = 18.5

        p1 = document.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run("ПЕРЕЧЕНЬ")
        r1.bold = True
        r1.font.size = Pt(14)
        r1.font.name = "Times New Roman"

        p2 = document.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(6)
        r2 = p2.add_run("основных технических средств и систем, входящих в состав объекта информатизации")
        r2.font.size = Pt(11)
        r2.font.name = "Times New Roman"

        def set_cell_width(cell, width_cm):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            for old in tcPr.findall(qn('w:tcW')):
                tcPr.remove(old)
            tcW = OxmlElement('w:tcW')
            twips = int(width_cm * 567)
            tcW.set(qn('w:w'), str(twips))
            tcW.set(qn('w:type'), 'dxa')
            tcPr.append(tcW)

        def set_cell_shading(cell, hex_color):
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), hex_color)
            tcPr.append(shd)

        def set_table_width(table, width_cm):
            tbl = table._tbl
            tblPr = tbl.find(qn('w:tblPr'))
            if tblPr is None:
                tblPr = OxmlElement('w:tblPr')
                tbl.insert(0, tblPr)
            for old in tblPr.findall(qn('w:tblW')):
                tblPr.remove(old)
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:w'), str(int(width_cm * 567)))
            tblW.set(qn('w:type'), 'dxa')
            tblPr.append(tblW)

        def cell_text(cell, text, bold=False, size=11,
                      align=WD_ALIGN_PARAGRAPH.LEFT, color=None):
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = align
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(2)
            run = p.add_run(text)
            run.bold = bold
            run.font.size = Pt(size)
            run.font.name = "Times New Roman"
            if color:
                run.font.color.rgb = RGBColor(*color)

        COL = [1.0, 11.5, 6.0]

        structured_data = defaultdict(lambda: defaultdict(list))
        for item in data:
            structured_data[item.room_number][item.desk_number].append(item)

        counter = 1

        for room_number, desks in structured_data.items():

            table = document.add_table(rows=0, cols=3)
            table.style = "Table Grid"
            set_table_width(table, TOTAL_WIDTH)
            table.alignment = WD_TABLE_ALIGNMENT.LEFT

            hdr = table.add_row()
            set_cell_width(hdr.cells[0], COL[0])
            set_cell_width(hdr.cells[1], COL[1])
            set_cell_width(hdr.cells[2], COL[2])
            cell_text(hdr.cells[0], "№ п/п",
                      bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            cell_text(hdr.cells[1], "Тип ОТСС",
                      bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            cell_text(hdr.cells[2], "Заводской номер",
                      bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

            room_row = table.add_row()
            for i, c in enumerate(room_row.cells):
                set_cell_width(c, COL[i])
            merged = room_row.cells[0].merge(room_row.cells[2])
            cell_text(merged, f"Помещение {room_number} (Рабочие станции (моноблоки и ПК), телефоны и МФУ)",
                      bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell_shading(merged, "D9D9D9")

            for desk_number, items in desks.items():

                if desk_number:
                    desk_row = table.add_row()
                    for i, c in enumerate(desk_row.cells):
                        set_cell_width(c, COL[i])
                    merged_desk = desk_row.cells[0].merge(desk_row.cells[2])
                    cell_text(merged_desk,
                              f"Рабочее место № {desk_number}",
                              bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                    set_cell_shading(merged_desk, "EBEBEB")

                desk_ip = None
                for item in items:
                    if item.ip_address:
                        desk_ip = item.ip_address
                        break

                for item in items:
                    dev_row = table.add_row()
                    for i, c in enumerate(dev_row.cells):
                        set_cell_width(c, COL[i])

                    cell_text(dev_row.cells[0], f"{counter}.",
                              align=WD_ALIGN_PARAGRAPH.CENTER)

                    model = f" ({item.model_name})" if item.model_name else ""
                    port  = f" - {item.port_number}" if item.port_number else ""
                    device_text = f"{item.device.name}{model}{port}"

                    cell_text(dev_row.cells[1], device_text)
                    cell_text(dev_row.cells[2], item.serial_number or "")
                    counter += 1

                ip_row = table.add_row()
                for i, c in enumerate(ip_row.cells):
                    set_cell_width(c, COL[i])
                cell_text(ip_row.cells[0], f"{counter}.",
                          align=WD_ALIGN_PARAGRAPH.CENTER)
                if desk_ip:
                    cell_text(ip_row.cells[1], f"IP-адрес: {desk_ip}")
                else:
                    cell_text(ip_row.cells[1], "IP-адрес:")
                cell_text(ip_row.cells[2], "-")
                counter += 1

            document.add_paragraph("")

        response = HttpResponse(
            content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        response["Content-Disposition"] = 'attachment; filename="inventar_bank.docx"'
        document.save(response)
        return response

    except Exception as e:
        logger.error(f"Word export xatosi: {e}")
        return HttpResponse(
            "Word fayl yaratishda xatolik yuz berdi!", status=500)


def edit_inventory(request, id):
    try:
        item = get_object_or_404(Inventory, id=id)
        banks = Bank.objects.all()
        devices = Device.objects.all()

        if request.method == "POST":
            form = InventoryForm(request.POST, instance=item)
            if form.is_valid():
                form.save()
                return redirect("dashboard")
        else:
            form = InventoryForm(instance=item)

        return render(request, "edit.html", {
            "item": item,
            "banks": banks,
            "devices": devices,
            "form": form
        })

    except Exception as e:
        logger.error(f"Tahrirlash xatosi: {e}")
        return redirect("dashboard")


@login_required
def delete_inventory(request, id):
    try:
        item = get_object_or_404(Inventory, id=id)
        item.delete()
    except Exception as e:
        logger.error(f"O'chirish xatosi: {e}")
    return redirect(request.META.get('HTTP_REFERER', 'dashboard'))


@login_required
def profile(request):
    profile, _ = UserProfile.objects.get_or_create(user=request.user)
    message = None

    if request.method == "POST":
        try:
            action = request.POST.get("action")

            if action == "update_profile":
                profile.first_name = request.POST.get("first_name", "")
                profile.last_name = request.POST.get("last_name", "")
                profile.lavozim = request.POST.get("lavozim", "")
                profile.save()
                message = "Profil yangilandi!"

            elif action == "change_password":
                old_password = request.POST.get("old_password")
                new_password = request.POST.get("new_password")
                confirm_password = request.POST.get("confirm_password")

                if not request.user.check_password(old_password):
                    message = "Eski parol noto'g'ri!"
                elif new_password != confirm_password:
                    message = "Yangi parollar mos kelmadi!"
                elif len(new_password) < 6:
                    message = "Parol kamida 6 ta belgi bo'lishi kerak!"
                else:
                    request.user.set_password(new_password)
                    request.user.save()
                    update_session_auth_hash(request, request.user)
                    message = "Parol muvaffaqiyatli o'zgartirildi!"

        except Exception as e:
            logger.error(f"Profil xatosi: {e}")
            message = "Xatolik yuz berdi! Qayta urinib ko'ring."

    return render(request, "profile.html", {
        "profile": profile,
        "message": message
    })


@login_required
def login_history(request):
    try:
        profile, _ = UserProfile.objects.get_or_create(user=request.user)
        if profile.role != 'admin':
            return redirect('dashboard')

        history = LoginHistory.objects.select_related('user').all().order_by("-login_time")

        start_date = request.GET.get("start_date")
        end_date = request.GET.get("end_date")
        username = request.GET.get("username", "").strip()

        if start_date and end_date:
            history = history.filter(login_time__date__range=[start_date, end_date])
        if username:
            history = history.filter(user__username__icontains=username)

        paginator = Paginator(history, 15)
        page_obj = paginator.get_page(request.GET.get("page"))
        users = User.objects.all().order_by("username")

        return render(request, "login_history.html", {
            "history": page_obj,
            "users": users,
        })

    except Exception as e:
        logger.error(f"Kirish tarixi xatosi: {e}")
        return redirect('dashboard')


@login_required
def manage_users(request):
    try:
        profile, _ = UserProfile.objects.get_or_create(user=request.user)
        if profile.role != 'admin':
            return redirect('dashboard')

        users = User.objects.select_related('profile').all()
        error = None
        success = None

        if request.method == "POST":
            action = request.POST.get("action")

            if action == "add_user":
                try:
                    username = request.POST.get("username")
                    password = request.POST.get("password")
                    role = request.POST.get("role", "operator")

                    if User.objects.filter(username=username).exists():
                        error = "Bu username allaqachon mavjud!"
                    else:
                        new_user = User.objects.create_user(
                            username=username,
                            password=password
                        )
                        UserProfile.objects.create(user=new_user, role=role)
                        success = f"'{username}' hodimi muvaffaqiyatli qo'shildi!"
                        users = User.objects.select_related('profile').all()
                except Exception as e:
                    logger.error(f"Hodim qo'shish xatosi: {e}")
                    error = "Hodim qo'shishda xatolik yuz berdi!"

            elif action == "change_role":
                try:
                    user_id = request.POST.get("user_id")
                    new_role = request.POST.get("role")
                    user_profile, _ = UserProfile.objects.get_or_create(user_id=user_id)
                    user_profile.role = new_role
                    user_profile.save()
                    success = "Rol muvaffaqiyatli o'zgartirildi!"
                    users = User.objects.select_related('profile').all()
                except Exception as e:
                    logger.error(f"Rol o'zgartirish xatosi: {e}")
                    error = "Rol o'zgartirishda xatolik yuz berdi!"

            elif action == "delete_user":
                try:
                    user_id = request.POST.get("user_id")
                    if int(user_id) == request.user.id:
                        error = "O'zingizni o'chira olmaysiz!"
                    else:
                        User.objects.filter(id=user_id).delete()
                        success = "Hodim o'chirildi!"
                        users = User.objects.select_related('profile').all()
                except Exception as e:
                    logger.error(f"Hodim o'chirish xatosi: {e}")
                    error = "Hodim o'chirishda xatolik yuz berdi!"

        return render(request, "manage_users.html", {
            "users": users,
            "error": error,
            "success": success,
        })

    except Exception as e:
        logger.error(f"Manage users xatosi: {e}")
        return redirect('dashboard')


@login_required
def manage_banks(request):
    profile, _ = UserProfile.objects.get_or_create(user=request.user)
    if profile.role != 'admin':
        return redirect('dashboard')

    banks = Bank.objects.all().order_by('name')
    error = None
    success = None

    if request.method == "POST":
        action = request.POST.get("action")

        if action == "add_bank":
            name = request.POST.get("name", "").strip()
            if not name:
                error = "Bank nomi bo'sh bo'lishi mumkin emas!"
            elif Bank.objects.filter(name=name).exists():
                error = "Bu bank allaqachon mavjud!"
            else:
                Bank.objects.create(name=name)
                success = f"'{name}' banki qo'shildi!"
                banks = Bank.objects.all().order_by('name')

    return render(request, "manage_banks.html", {
        "banks": banks,
        "error": error,
        "success": success,
    })


@login_required
def delete_bank(request, id):
    try:
        profile, _ = UserProfile.objects.get_or_create(user=request.user)
        if profile.role != 'admin':
            return redirect('dashboard')
        bank = get_object_or_404(Bank, id=id)
        bank.delete()
    except Exception as e:
        logger.error(f"Bank o'chirish xatosi: {e}")
    return redirect('manage_banks')


@login_required
def manage_devices(request):
    try:
        profile, _ = UserProfile.objects.get_or_create(user=request.user)
        if profile.role != 'admin':
            return redirect('dashboard')

        devices = Device.objects.all().order_by('name')
        error = None
        success = None

        if request.method == "POST":
            action = request.POST.get("action")

            if action == "add_device":
                name = request.POST.get("name", "").strip()
                if not name:
                    error = "Qurilma nomi bo'sh bo'lishi mumkin emas!"
                elif Device.objects.filter(name=name).exists():
                    error = "Bu qurilma allaqachon mavjud!"
                else:
                    Device.objects.create(name=name)
                    success = f"'{name}' qurilmasi qo'shildi!"
                    devices = Device.objects.all().order_by('name')

        return render(request, "manage_devices.html", {
            "devices": devices,
            "error": error,
            "success": success,
        })

    except Exception as e:
        logger.error(f"Manage devices xatosi: {e}")
        return redirect('dashboard')


@login_required
def delete_device(request, id):
    try:
        profile, _ = UserProfile.objects.get_or_create(user=request.user)
        if profile.role != 'admin':
            return redirect('dashboard')
        device = get_object_or_404(Device, id=id)
        device.delete()
    except Exception as e:
        logger.error(f"Qurilma o'chirish xatosi: {e}")
    return redirect('manage_devices')