"""Administration utilities: reconciliation tolerance settings."""

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.shortcuts import redirect, render

from ..forms import ToleranceSettingsForm
from ..models import SystemConfiguration


@login_required(login_url="login")
def settings_view(request):
    """Reconciliation tolerance settings (USD and CLP). Accessible to all authenticated users."""
    config = SystemConfiguration.get_solo()
    form = ToleranceSettingsForm(request.POST or None, instance=config)
    if request.method == "POST" and form.is_valid():
        config = form.save(commit=False)
        config.updated_by = request.user
        config.save()
        messages.success(request, "Tolerancias actualizadas. Se aplicarán a las próximas conciliaciones.")
        return redirect("settings")
    return render(request, "settings.html", {"form": form, "config": config})
