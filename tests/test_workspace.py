import sys,tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from execdesk.project import Project
p=Project(Path(tempfile.mkdtemp())); i=p.add('file','سند آزمایشی')
ident=p.project_identity(); assert ident['project_id'] and not ident['workspace_id']
p.set_workspace('workspace-demo'); assert p.project_identity()['workspace_id']=='workspace-demo'
link=p.external_link_add(i,'project-other','item-other','قرارداد مادر','chain')
rows=p.external_links_for_item(i); assert len(rows)==1 and rows[0]['id']==link and rows[0]['relation_type']=='chain'
p.external_link_remove(link); assert not p.external_links_for_item(i)
try:p.external_link_add(i,ident['project_id'],'x')
except ValueError:pass
else:raise AssertionError('same-project external link should be refused')
p.db.close(); print('workspace OK')
