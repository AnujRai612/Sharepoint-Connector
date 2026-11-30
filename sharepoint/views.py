from django.shortcuts import render

from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status

from .serializers import SharePointConnectionSerializer

from .services import (
    get_access_token,
    test_sharepoint_connection
)


class SharePointConnectionView(APIView):

    def post(self, request):

        serializer = SharePointConnectionSerializer(data=request.data)

        if serializer.is_valid():

            connection_data = serializer.validated_data

            try:

                # Step 1: Authenticate with Microsoft
                access_token = get_access_token(
                    tenant_id=connection_data["tenant_id"],
                    client_id=connection_data["client_id"],
                    client_secret=connection_data["client_secret"]
                )

                # Step 2: Test SharePoint connectivity
                site_info = test_sharepoint_connection(
                    access_token=access_token,
                    sharepoint_base_url=connection_data["sharepoint_base_url"]
                )

                # Step 3: Return successful response
                return Response(
                    {
                        "message": "SharePoint connection successful",
                        "site_name": site_info.get("displayName"),
                        "site_url": site_info.get("webUrl")
                    },
                    status=status.HTTP_200_OK
                )

            except Exception as e:

                return Response(
                    {
                        "message": "SharePoint connection failed",
                        "error": str(e)
                    },
                    status=status.HTTP_400_BAD_REQUEST
                )

        return Response(
            serializer.errors,
            status=status.HTTP_400_BAD_REQUEST
        )