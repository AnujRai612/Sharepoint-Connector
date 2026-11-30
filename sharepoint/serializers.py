from rest_framework import serializers


class SharePointConnectionSerializer(serializers.Serializer):

    tenant_id = serializers.CharField()
    client_id = serializers.CharField()
    client_secret = serializers.CharField()
    sharepoint_base_url = serializers.URLField()