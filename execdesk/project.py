from .workspace import Workspace
from .bulk import Bulk
from .board import Board
from .core import Core
from .exchange import Exchange
from .knowledge import Knowledge
from .reports import Reports
from .scan import Scan
from .validate import Validate


class Project(Workspace, Bulk, Reports, Board, Exchange, Knowledge, Scan, Validate, Core):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        if self.upgrade_notes:
            self.reindex_all()
