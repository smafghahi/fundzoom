from django.contrib import admin
from django.urls import path, include

urlpatterns = [
    # پنل مدیریت جانگو
    path('admin/', admin.site.urls),
    
    # هدایت صفحه اصلی و سایر مسیرها به فایل urls.py داخل اپلیکیشن analysis
    path('', include('analysis.urls')),
]