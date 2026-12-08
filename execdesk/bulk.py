"""Audited, preview-first bulk text replacement for register metadata and knowledge records."""
import json, re, uuid
from . import util

# (table, primary key, column, Persian label, optional owner column)
REPLACE_FIELDS = {
    'item_code': ('items', 'id', 'code', 'کد سند', 'item'),
    'item_title': ('items', 'id', 'title', 'عنوان سند', 'item'),
    'item_prefix': ('items', 'id', 'prefix', 'پیشوند', 'item'),
    'item_mark': ('items', 'id', 'mark', 'نشانه', 'item'),
    'item_registered': ('items', 'id', 'registered', 'ثبت', 'item'),
    'note_title': ('notes', 'id', 'title', 'عنوان یادداشت', 'note'),
    'note_body': ('notes', 'id', 'body', 'متن یادداشت', 'note'),
    'reminder_title': ('reminders', 'id', 'title', 'عنوان یادآوری', 'reminder'),
    'reminder_text': ('reminders', 'id', 'text', 'متن یادآوری', 'reminder'),
    'ref_value': ('refs', 'id', 'value', 'مقدار ارجاع دستی', 'ref'),
    'ref_kind': ('refs', 'id', 'kind', 'نوع ارجاع دستی', 'ref'),
    'dossier_title': ('dossiers', 'id', 'title', 'عنوان پرونده', 'dossier'),
    'dossier_code': ('dossiers', 'id', 'code', 'کد پرونده', 'dossier'),
    'dossier_note': ('dossiers', 'id', 'note', 'یادداشت پرونده', 'dossier'),
}

class Bulk:
    def replace_preview(self, find, replacement, fields, mode='contains', case_sensitive=True, limit=5000):
        find = str(find or '')
        replacement = str(replacement if replacement is not None else '')
        fields = [f for f in fields if f in REPLACE_FIELDS]
        if not find.strip():
            raise ValueError('عبارت جستجو خالی است')
        if not fields:
            raise ValueError('حداقل یک فیلد انتخاب کنید')
        if mode not in ('contains', 'exact', 'prefix', 'suffix'):
            raise ValueError('روش تطبیق نامعتبر است')
        batch = uuid.uuid4().hex
        changes = []
        def transform(value):
            s = '' if value is None else str(value)
            if case_sensitive:
                hay, needle = s, find
            else:
                hay, needle = s.casefold(), find.casefold()
            if mode == 'exact':
                ok = hay == needle
                return (replacement if ok else s), ok
            if mode == 'prefix':
                ok = hay.startswith(needle)
                return (replacement + s[len(find):] if ok else s), ok
            if mode == 'suffix':
                ok = hay.endswith(needle)
                return (s[:-len(find)] + replacement if ok else s), ok
            if case_sensitive:
                ok = find in s
                return s.replace(find, replacement), ok
            # Case-insensitive replacement while preserving unmatched source text.
            rx = re.compile(re.escape(find), re.I)
            return rx.sub(lambda m: replacement, s), bool(rx.search(s))
        for field in fields:
            table, pk, col, label, owner = REPLACE_FIELDS[field]
            sql = f'SELECT {pk}, {col}' + (', disk_name' if table == 'items' and field in ('item_code','item_title') else '') + (', entity, entity_id' if owner == 'note' else ', item_id' if owner == 'ref' else ', entity, entity_id' if owner == 'reminder' else '') + f' FROM {table}'
            if table == 'notes': sql += ' WHERE archived IS NULL'
            for row in self.db.execute(sql):
                before = row[col]
                after, matched = transform(before)
                if matched and after != (before or ''):
                    if field == 'item_code' and after and self.db.execute("select 1 from items where lower(code)=lower(?) and id!=? and status='active'", (after, row[pk])).fetchone():
                        changes.append({'field':field,'label':label,'table':table,'row_id':str(row[pk]),'before':before or '', 'after':after, 'owner_id':str(row['id']) if owner=='item' else '' ,'blocked':'کد تکراری در مقصد', 'before_disk_name':row['disk_name'] if table=='items' and field in ('item_code','item_title') else None})
                    else:
                        owner_id = ''
                        if owner == 'item': owner_id = str(row[pk])
                        elif owner == 'note': owner_id = str(row['entity_id']) if row['entity']=='item' else ''
                        elif owner == 'ref': owner_id = str(row['item_id'])
                        elif owner == 'reminder': owner_id = str(row['entity_id']) if row['entity']=='item' else ''
                        changes.append({'field':field,'label':label,'table':table,'row_id':str(row[pk]),'before':before or '', 'after':after, 'owner_id':owner_id, 'before_disk_name':row['disk_name'] if table=='items' and field in ('item_code','item_title') else None})
                    if len(changes) >= limit:
                        break
            if len(changes) >= limit:
                break
        self.db.execute('insert into bulk_replace_batches(id,created,find_text,replacement,mode,fields_json,status,change_count) values(?,?,?,?,?,?,?,?)',
                        (batch, util.now_utc(), find, replacement, mode, json.dumps(fields), 'preview', len(changes)))
        for c in changes:
            self.db.execute('insert into bulk_replace_changes(batch_id,field,table_name,row_id,owner_id,before_text,after_text,blocked,before_disk_name) values(?,?,?,?,?,?,?,?,?)',
                            (batch,c['field'],c['table'],c['row_id'],c['owner_id'],c['before'],c['after'],c.get('blocked',''),c.get('before_disk_name')))
        self.db.commit()
        saved = [dict(r) for r in self.db.execute('select id,field,row_id,before_text,after_text,blocked from bulk_replace_changes where batch_id=? order by id limit 300',(batch,))]
        labels = {k:v[3] for k,v in REPLACE_FIELDS.items()}
        for c in saved: c['label']=labels.get(c['field'],c['field']); c['before']=c.pop('before_text'); c['after']=c.pop('after_text')
        return {'batch':batch,'count':len(changes),'blocked':sum(bool(c.get('blocked')) for c in changes),'truncated':len(changes)>=limit,'changes':saved}

    def replace_apply(self, batch, selected=None):
        b = self.db.execute("select * from bulk_replace_batches where id=? and status='preview'", (batch,)).fetchone()
        if not b: raise ValueError('پیش‌نمایش پیدا نشد یا قبلاً اجرا شده است')
        rows = self.db.execute('select * from bulk_replace_changes where batch_id=? and blocked="" order by id', (batch,)).fetchall()
        if selected is not None:
            chosen = {str(x) for x in selected}
            rows = [r for r in rows if str(r['id']) in chosen]
        if not rows: raise ValueError('هیچ تغییر مجازی برای اجرا انتخاب نشده است')
        self.backup('before-replace')
        changed_owners = set()
        try:
            self.db.execute('BEGIN IMMEDIATE')
            for r in rows:
                table, pk, col, _, owner = REPLACE_FIELDS[r['field']]
                cur = self.db.execute(f'SELECT {col} FROM {table} WHERE {pk}=?', (r['row_id'],)).fetchone()
                if not cur or (cur[0] or '') != r['before_text']:
                    raise ValueError(f"مقدار رکورد {r['row_id']} از زمان پیش‌نمایش تغییر کرده؛ دوباره پیش‌نمایش بگیرید")
                if r['field'] == 'item_code' and r['after_text'] and self.db.execute("select 1 from items where lower(code)=lower(?) and id!=? and status='active'", (r['after_text'], r['row_id'])).fetchone():
                    raise ValueError('جایگزینی باعث کد تکراری می‌شود؛ عملیات متوقف شد')
                if table == 'items':
                    if r['field'] in ('item_code','item_title'):
                        self.db.execute(f"UPDATE {table} SET {col}=?, disk_name='', updated=? WHERE {pk}=?", (r['after_text'], util.now_utc(), r['row_id']))
                    else:
                        self.db.execute(f'UPDATE {table} SET {col}=?, updated=? WHERE {pk}=?', (r['after_text'], util.now_utc(), r['row_id']))
                else:
                    self.db.execute(f'UPDATE {table} SET {col}=? WHERE {pk}=?', (r['after_text'], r['row_id']))
                self.db.execute('update bulk_replace_changes set applied=1 where id=?',(r['id'],))
                if owner == 'item':
                    self.db.execute('insert into edits(ts,item_id,field,old,new) values(?,?,?,?,?)', (util.now_utc(),r['row_id'],col,r['before_text'],r['after_text']))
                    changed_owners.add(r['row_id'])
                elif owner == 'note':
                    rr = self.db.execute('select entity,entity_id from notes where id=?',(r['row_id'],)).fetchone()
                    if rr and rr['entity']=='item': changed_owners.add(rr['entity_id'])
                elif owner == 'ref': changed_owners.add(r['owner_id'])
            self.db.execute("update bulk_replace_batches set status='applied', applied=?, applied_count=? where id=?",(util.now_utc(),len(rows),batch))
            self.db.commit()
        except Exception:
            self.db.rollback(); raise
        for i in changed_owners: self._reindex(i)
        self._after()
        self._operation_log('bulk_replace', None, b['find_text'], b['replacement'], f'{len(rows)} تغییر')
        return {'applied':len(rows),'backup':True,'batch':batch}

    def replace_undo(self, batch):
        b = self.db.execute("select * from bulk_replace_batches where id=? and status='applied'",(batch,)).fetchone()
        if not b: raise ValueError('عملیات جایگزینی قابل بازگردانی پیدا نشد')
        rows = self.db.execute('select * from bulk_replace_changes where batch_id=? and applied=1 order by id desc',(batch,)).fetchall()
        self.backup('before-replace-undo')
        restored=0; owners=set()
        try:
            self.db.execute('BEGIN IMMEDIATE')
            for r in rows:
                table,pk,col,_,owner=REPLACE_FIELDS[r['field']]
                cur=self.db.execute(f'SELECT {col} FROM {table} WHERE {pk}=?',(r['row_id'],)).fetchone()
                if not cur or (cur[0] or '') != r['after_text']: continue
                if table == 'items':
                    disk_name = r['before_disk_name'] if r['field'] in ('item_code','item_title') else self.db.execute('select disk_name from items where id=?',(r['row_id'],)).fetchone()[0]
                    self.db.execute(f'UPDATE {table} SET {col}=?, disk_name=?, updated=? WHERE {pk}=?',(r['before_text'],disk_name,util.now_utc(),r['row_id']))
                else:
                    self.db.execute(f'UPDATE {table} SET {col}=? WHERE {pk}=?',(r['before_text'],r['row_id']))
                if owner=='item':
                    self.db.execute('insert into edits(ts,item_id,field,old,new) values(?,?,?,?,?)',(util.now_utc(),r['row_id'],col,r['after_text'],r['before_text'])); owners.add(r['row_id'])
                elif owner=='note':
                    rr=self.db.execute('select entity,entity_id from notes where id=?',(r['row_id'],)).fetchone()
                    if rr and rr['entity']=='item': owners.add(rr['entity_id'])
                elif owner=='ref': owners.add(r['owner_id'])
                restored+=1
            self.db.execute("update bulk_replace_batches set status='undone', undone=? where id=?",(util.now_utc(),batch))
            self.db.commit()
        except Exception:
            self.db.rollback(); raise
        for i in owners:self._reindex(i)
        self._after()
        self._operation_log('bulk_replace_undo',None,b['replacement'],b['find_text'],f'{restored} بازگردانی')
        return {'restored':restored,'skipped':len(rows)-restored}
