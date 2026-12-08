"""Stable project identity and explicit external document links (workspace foundation)."""
import uuid
from . import util

class Workspace:
    def project_identity(self):
        return {'project_id': self.get('project_id'), 'workspace_id': self.get('workspace_id', '')}

    def set_workspace(self, workspace_id):
        wid = (workspace_id or '').strip()
        if wid and len(wid) > 128:
            raise ValueError('شناسه فضای کاری بیش از حد طولانی است')
        self.set('workspace_id', wid)
        return self.project_identity()

    def external_links_for_item(self, item_id):
        self._need('item', item_id)
        return [dict(r) for r in self.db.execute('select * from external_links where source_item_id=? order by relation_type, id', (item_id,))]

    def external_link_add(self, source_item_id, target_project_id, target_item_id, target_label='', relation_type='reference'):
        self._need('item', source_item_id)
        if relation_type not in ('attachment','chain','reference'):
            raise ValueError('نوع ارتباط نامعتبر است')
        if not target_project_id or target_project_id == self.get('project_id'):
            raise ValueError('شناسه پروژه مقصد نامعتبر است؛ ارتباط داخلی باید از بخش «سند» ثبت شود')
        if not target_item_id:
            raise ValueError('شناسه سند مقصد لازم است')
        cur = self.db.execute('insert or ignore into external_links(source_item_id,target_project_id,target_item_id,target_label,relation_type,created) values(?,?,?,?,?,?)',
                              (source_item_id,target_project_id,target_item_id,(target_label or '').strip(),relation_type,util.now_utc()))
        self.db.commit()
        return cur.lastrowid or self.db.execute('select id from external_links where source_item_id=? and target_project_id=? and target_item_id=? and relation_type=?',(source_item_id,target_project_id,target_item_id,relation_type)).fetchone()[0]

    def external_link_remove(self, link_id):
        self.db.execute('delete from external_links where id=?',(link_id,)); self.db.commit()
