import sys, tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from execdesk.project import Project
root=Path(tempfile.mkdtemp())
p=Project(root)
assert p.get('project_id') and p.get('workspace_id') == ''
i=p.add('file','قرارداد قدیمی')
p.edit(i,'registered','1405/09/17')
p.db.execute('update items set disk_name=? where id=?',('original-accepted-name.txt',i)); p.db.commit()
n=p.add_note('item',i,'متن قرارداد قدیمی','note','یادداشت قدیمی')
r=p.replace_preview('قدیمی','جدید',['item_title','item_registered','note_title','note_body'],'contains',True)
assert r['count']==3, r
assert all(c['id'] for c in r['changes'])
a=p.replace_apply(r['batch'],[c['id'] for c in r['changes']])
assert a['applied']==3
assert p.db.execute('select disk_name from items where id=?',(i,)).fetchone()[0]==''
it=p.db.execute('select title,registered from items where id=?',(i,)).fetchone()
assert it['title']=='قرارداد جدید' and it['registered']=='1405/09/17' # no matching substring in date
note=p.db.execute('select title,body from notes where id=?',(n,)).fetchone()
assert note['title']=='یادداشت جدید' and note['body']=='متن قرارداد جدید'
u=p.replace_undo(r['batch'])
assert u['restored']==3
it=p.db.execute('select title,disk_name from items where id=?',(i,)).fetchone(); assert it['title']=='قرارداد قدیمی' and it['disk_name']=='original-accepted-name.txt'
rdate=p.replace_preview('1405/09','1405/10',['item_registered'],'contains',True)
p.replace_apply(rdate['batch'])
assert p.db.execute('select registered from items where id=?',(i,)).fetchone()[0]=='1405/10/17'
rdateundo=p.replace_undo(rdate['batch']); assert rdateundo['restored']==1
r2=p.replace_preview('قرارداد','سند',['item_title'],'contains',True)
p.replace_apply(r2['batch'])
assert p.db.execute('select title from items where id=?',(i,)).fetchone()[0]=='سند قدیمی'
# A conflicting replacement code is blocked rather than silently duplicated.
j=p.add('file','سند دوم',code='C-2'); p.edit(i,'code','C-1')
rc=p.replace_preview('C-1','C-2',['item_code'],'exact',True); assert rc['blocked']==1
# Stale preview must fail closed.
st=p.replace_preview('قدیمی','نو',['item_title'],'contains',True); p.edit(i,'title','ویرایش هم‌زمان')
try:p.replace_apply(st['batch'])
except ValueError:pass
else:raise AssertionError('stale preview should be rejected')
p.edit(i,'title','قرارداد قدیمی')
r3=p.replace_preview('سند','متن',['item_title','note_body'],'contains',True)
first=r3['changes'][0]['id']; p.replace_apply(r3['batch'],[first])
u3=p.replace_undo(r3['batch']); assert u3['restored']==1
assert p.db.execute('select body from notes where id=?',(n,)).fetchone()[0]=='متن قرارداد قدیمی'
p.db.close()
print('bulk OK')
