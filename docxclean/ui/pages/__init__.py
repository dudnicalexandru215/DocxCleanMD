"""Paginile ferestrei principale. Fiecare are .frame, show(**kw) și refresh()."""

from .activity import ActivityPage
from .compare import ComparePage
from .documents import CheckPage, CleanPage
from .groups import GroupsPage
from .home import HomePage
from .review import ReviewPage
from .rules import RulesPage
from .settings import SettingsPage
from .title import TitlePage
from .viewer import ViewerPage
from .wizard import WizardPage

PAGE_CLASSES = {
    "home": HomePage, "clean": CleanPage, "check": CheckPage, "compare": ComparePage,
    "groups": GroupsPage, "title": TitlePage, "rules": RulesPage, "activity": ActivityPage,
    "settings": SettingsPage, "viewer": ViewerPage, "review": ReviewPage, "wizard": WizardPage,
}
