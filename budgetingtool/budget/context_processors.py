from .models import Site


def site_context(request):
    """
    Context processor to add all sites to template context
    This makes all_sites available in every template
    """
    return {
        'all_sites': Site.objects.all(),
    }
