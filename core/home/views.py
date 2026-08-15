from django.shortcuts import render
from django.utils import timezone
from .models import Contact
from django.core.mail import send_mail
from django.conf import settings
from openpyxl import Workbook, load_workbook
import os

def index(request):
    success = False

    if request.method == 'POST':
        # Get form data once
        name = request.POST.get('name')
        sender_email = request.POST.get('email')
        message = request.POST.get('message')

        # Save to SQLite database
        contact = Contact.objects.create(
            name=name,
            email=sender_email,
            message=message,
            submitted_at=timezone.now()
        )

        # Save to Excel file
        BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        excel_file = os.path.join(BASE_DIR, 'contact_data.xlsx')

        try:
            if not os.path.exists(excel_file):
                wb = Workbook()
                ws = wb.active
                ws.append(['Name', 'Email', 'Message', 'Submitted At'])  # Header row
            else:
                wb = load_workbook(excel_file)
                ws = wb.active

            ws.append([name, sender_email, message, str(contact.submitted_at)])
            wb.save(excel_file)

        except PermissionError:
            print("❌ PermissionError: Please make sure 'contact_data.xlsx' is closed before submitting.")

        # Auto-reply to sender
        if sender_email:
            send_mail(
                subject="Thank You for Your Enquiry",
                message=f"Hi {name},\n\nThank you for reaching out. I have recieved your message and will connect with you soon.\bIn the mean time you can visit my socials \n\nBest regards,\nSohan Das",
                from_email=settings.EMAIL_HOST_USER,
                recipient_list=[sender_email],
                fail_silently=False
            )

        # Notify yourself
        send_mail(
            subject=f"New Contact Form Submission from {name}",
            message=f"Name: {name}\nEmail: {sender_email}\nMessage: {message}",
            from_email=settings.EMAIL_HOST_USER,
            recipient_list=[settings.EMAIL_HOST_USER],
            fail_silently=False
        )

        # Show success message
        success = True

    return render(request, 'index.html', {"success": success})
