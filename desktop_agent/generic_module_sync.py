import hashlib, json, sqlite3, urllib.request
MODULES={
 "incidents":"number","incident_notifications":"number","audits":"number",
 "aud_findings":"finding_no","audit_findings":"finding_number","audit_schedule":"procedure_name",
 "ptw_permits":"permit_number","ptw_certificates":"certificate_ref","ptw_documents":"document_type","ptw_events":"event_type","ptw_daily_revalidation":"work_date","employees":"employee_id","training_courses":"course_name","training_records":"training_date","training_assignments":"requirement","training_matrix_cells":"course_name",
}
def _hash(payload):
    return hashlib.sha256(json.dumps(payload,sort_keys=True,default=str).encode()).hexdigest()
def sync_generic_modules(client,db_path,site_id,results):
    conn=sqlite3.connect(str(db_path)); conn.row_factory=sqlite3.Row
    conn.execute("""CREATE TABLE IF NOT EXISTS cloud_generic_sync_state(
      module TEXT,local_id TEXT,cloud_id TEXT,local_hash TEXT,cloud_hash TEXT,
      PRIMARY KEY(module,local_id))"""); conn.commit()
    total=0
    for module,number_col in MODULES.items():
        try:
            cols=[r[1] for r in conn.execute(f"PRAGMA table_info({module})")]
            if not cols: continue
            rows=[dict(r) for r in conn.execute(f"SELECT * FROM {module}")]
            # cloud list
            req=urllib.request.Request(client.base_url+f"/api/v1/generic-records/{module}?site_id={site_id}",
                headers={"Authorization":"Bearer "+client.access_token})
            cloud=json.load(urllib.request.urlopen(req,timeout=60))
            cloud_by_source={r["source_local_id"]:r for r in cloud}
            local_ids=set()
            for row in rows:
                local_id=str(row["id"]); local_ids.add(local_id); payload=dict(row)
                h=_hash(payload)
                state=conn.execute("SELECT * FROM cloud_generic_sync_state WHERE module=? AND local_id=?",
                                   (module,local_id)).fetchone()
                remote=cloud_by_source.get(local_id)
                if remote is None:
                    body=json.dumps({"site_id":str(site_id),"source_local_id":local_id,
                      "record_number":str(row.get(number_col) or ""),"payload":payload}).encode()
                    req=urllib.request.Request(client.base_url+f"/api/v1/generic-records/{module}",data=body,
                      headers={"Authorization":"Bearer "+client.access_token,"Content-Type":"application/json"},method="POST")
                    created=json.load(urllib.request.urlopen(req,timeout=60)); total+=1
                    conn.execute("INSERT OR REPLACE INTO cloud_generic_sync_state VALUES(?,?,?,?,?)",
                                 (module,local_id,created["id"],h,h)); conn.commit(); continue
                remote_hash=_hash(remote["payload"])
                if state and state["local_hash"]==h and state["cloud_hash"]==remote_hash:
                    continue
                if state and state["local_hash"]!=h and state["cloud_hash"]!=remote_hash:
                    results["errors"].append({"item":f"{module} conflict {local_id}",
                      "error":"Both desktop and cloud changed. Manual resolution required."}); continue
                if state and state["cloud_hash"]!=remote_hash and state["local_hash"]==h:
                    # cloud -> desktop
                    vals={k:v for k,v in remote["payload"].items() if k in cols and k!="id"}
                    if vals:
                        conn.execute(f"UPDATE {module} SET "+",".join(f"{k}=?" for k in vals)+" WHERE id=?",
                                     list(vals.values())+[row["id"]]); conn.commit(); total+=1
                    conn.execute("INSERT OR REPLACE INTO cloud_generic_sync_state VALUES(?,?,?,?,?)",
                                 (module,local_id,remote["id"],remote_hash,remote_hash)); conn.commit(); continue
                # desktop -> cloud (also first baseline upload)
                body=json.dumps({"site_id":str(site_id),"source_local_id":local_id,
                  "record_number":str(row.get(number_col) or ""),"payload":payload}).encode()
                req=urllib.request.Request(client.base_url+f"/api/v1/generic-records/{module}",data=body,
                  headers={"Authorization":"Bearer "+client.access_token,"Content-Type":"application/json"},method="POST")
                updated=json.load(urllib.request.urlopen(req,timeout=60))
                if not state or state["local_hash"]!=h: total+=1
                conn.execute("INSERT OR REPLACE INTO cloud_generic_sync_state VALUES(?,?,?,?,?)",
                             (module,local_id,updated["id"],h,h)); conn.commit()
            # cloud-only -> desktop
            for source_id,remote in cloud_by_source.items():
                if source_id in local_ids: continue
                vals={k:v for k,v in remote["payload"].items() if k in cols and k!="id"}
                if not vals: continue
                cur=conn.execute(f"INSERT OR IGNORE INTO {module}("+",".join(vals)+") VALUES("+",".join("?"*len(vals))+")",
                                 list(vals.values())); conn.commit()
                if not cur.lastrowid: continue
                total+=1
                h=_hash(remote["payload"])
                conn.execute("INSERT OR REPLACE INTO cloud_generic_sync_state VALUES(?,?,?,?,?)",
                             (module,str(cur.lastrowid),remote["id"],h,h)); conn.commit()
        except Exception as e:
            results["errors"].append({"item":f"Generic sync {module}","error":str(e)})
    conn.close(); results["generic_modules_synced"]=total; return total
