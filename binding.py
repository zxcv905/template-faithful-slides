"""Audit original-unit point bindings. Do not interpret hidden chart pixels as data."""
import math, re, unicodedata
from office import require
from core import dump

def numbers(s):
    text=unicodedata.normalize('NFKC',s).replace('−','-')
    return [float(n.replace(',','')) for n in re.findall(r'(?<![\d.])[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?',text)]

def clean(s):
    return ''.join(unicodedata.normalize('NFKC',str(s)).split())

def unit(s):
    s=clean(s)
    return {'C':'°C','摄氏度':'°C','degreesCelsius':'°C','秒':'s','毫秒':'ms','分钟':'min','米':'m','百分比':'%'}.get(s,s)

def audit(ir,out,strict):
    ev={x['id']:x for x in ir['evidence']}
    rows=[];issues=[]
    for page,s in enumerate(ir.get('slides',[]),1):
        for vi,v in enumerate(s.get('visuals',[]),1):
            if v['kind']!='chart':continue
            ids=v['evidence_ids']
            for ser in v['series']:
                points=ser.get('point_refs')
                if points is not None:require(len(points)==len(ser['values']),'point_refs length must match values')
                for j,val in enumerate(ser['values']):
                    if val is None:continue
                    name=str(v['categories'][j])
                    msg=f"page {page}, {ser['name']}, {name}"
                    found=[k for k in ids if any(math.isclose(val,n,rel_tol=1e-12) for n in numbers(ev[k]['quote']))]
                    if not found and (strict or points is not None):issues.append(msg+': value not in cited source')
                    row=dict(page=page,visual=vi,series=ser['name'],category=name,index=j,value=val,unit=v['unit'],possible_evidence=found,status='review_category_and_unit' if found else 'review_derived_or_unbound')
                    rows.append(row)
                    if points is None:
                        if ir.get('require_point_refs'):issues.append(msg+': missing point_refs')
                        continue
                    p=points[j]
                    k=p['evidence_id']
                    require(k in ids,msg+': point source not included in visual evidence')
                    require(p['category']==name,msg+': category binding mismatch')
                    require(unit(p['unit'])==unit(v['unit']),msg+': unit binding mismatch')
                    exact=clean(p['anchor'])
                    require(exact and exact in clean(ev[k]['quote']),msg+': missing exact anchor')
                    vals=numbers(p['anchor'])
                    require(len(vals)==1 and math.isclose(vals[0],val,rel_tol=1e-12),msg+': point anchor mismatch, value not in cited fragment')
                    # When a short quote includes an explicit category, it must be this point's category.
                    local=clean(p['anchor']).casefold()
                    names={clean(c).casefold() for c in v['categories'] if len(clean(c))>=2 and not clean(c).isnumeric()}
                    mentioned={c for c in names if c in local}
                    if mentioned and 'source_category' not in p:
                        require(clean(name).casefold() in mentioned,msg+': anchor belongs to a different category')
                    for field,default in [('category',name),('unit',p['unit'])]:
                        ref=p.get(field+'_id',k)
                        label=p.get('source_'+field,default)
                        require(ref in ids and clean(label) and clean(label).casefold() in clean(ev[ref]['quote']).casefold(),msg+': missing source '+field)
                        if field=='unit':require(unit(label)==unit(v['unit']),msg+': source unit mismatch')
                        if field=='category' and clean(name).casefold()!=clean(label).casefold():
                            require(p.get('translation_note','').strip(),msg+': document label translation')
                    row.update(status='anchor_matched_review_meaning',binding=p,locator=ev[k]['locator'])
    if rows:dump(out/'point_audit.json',dict(points=rows,issues=issues))
    require(not issues,' | '.join(issues[:8]))
