from django.urls import path
from .views import SharePointConnectionView

urlpatterns = [
    path(
        'connect/',
        SharePointConnectionView.as_view(),
        name='sharepoint-connect'
    ),
]