"""Input isolation, evidence, contracts and safe source-preserving edits."""
import csv
import hashlib
import importlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path


def dump(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(path.name + '.tmp')
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8', newline='\n')
    temp.replace(path)


def read(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def inside(root, relative):
    root = Path(root).resolve()
    candidate = Path(relative)
    if candidate.is_absolute() or '..' in candidate.parts or ':' in str(relative) or '\\' in str(relative):
        raise ValueError('Only relative, input-contained paths allowed: ' + str(relative))
    path = (root / candidate).resolve()
    if not path.is_relative_to(root):
        raise ValueError('Path escapes input root')
    if any(p.is_symlink() for p in [root / Path(*candidate.parts[:i]) for i in range(1, len(candidate.parts)+1)]):
        raise ValueError('Input symlink forbidden')
    return path


def check(name, ok, detail=''):
    return {'check': name, 'result': 'not_checked' if ok is None else 'pass' if ok else 'fail', 'detail': detail}


def probe():
    result = {'python': sys.version, 'platform': sys.platform, 'modules': {}, 'commands': {}}
    for name in ['PIL', 'fontTools', 'matplotlib', 'cairosvg', 'fitz', 'pdfplumber', 'pypdf', 'defusedxml', 'jsonschema']:
        try:
            mod = importlib.import_module(name)
            result['modules'][name] = {'available': True, 'version': str(getattr(mod, '__version__', 'unknown'))}
        except Exception as exc:
            result['modules'][name] = {'available': False, 'error': str(exc)}
    for name in ['dot', 'inkscape', 'rsvg-convert', 'pdftotext', 'pdftoppm', 'pdfinfo', 'pdffonts', 'fc-list']:
        exe = shutil.which(name)
        entry = {'path': exe}
        if exe:
            try:
                flag = '-V' if name in {'dot','fc-list'} else '-v' if name.startswith('pdf') else '--version'
                p = subprocess.run([exe, flag], capture_output=True, text=True, timeout=10, errors='replace')
                entry.update(returncode=p.returncode, version=(p.stdout + p.stderr)[:1000])
            except Exception as exc:
                entry['error'] = str(exc)
        result['commands'][name] = entry
    return result


def safe_svg(path):
    data = Path(path).read_bytes()
    if re.search(br'<!DOCTYPE|<!ENTITY|<\?xml-stylesheet', data, re.I):
        raise ValueError('External XML declarations/stylesheets forbidden')
    root = ET.fromstring(data)
    if root.tag.rsplit('}', 1)[-1] != 'svg':
        raise ValueError('Not an SVG root')
    ids = []
    for node in root.iter():
        tag = node.tag.rsplit('}', 1)[-1]
        if tag in {'script', 'foreignObject', 'image', 'animate', 'set'}:
            raise ValueError('Unsupported active or embedded SVG element: ' + tag)
        if node.get('id'):
            ids.append(node.get('id'))
        for key, value in node.attrib.items():
            key = key.rsplit('}', 1)[-1]
            if key.lower().startswith('on') or (key == 'href' and not value.startswith('#')):
                raise ValueError('External/active SVG attribute forbidden')
            for target in re.findall(r'url\s*\((.*?)\)', value, re.I):
                if not target.strip(' \"\'').startswith('#'):
                    raise ValueError('External SVG URL forbidden')
        if tag == 'style' and re.search(r'@import|url\s*\(', node.text or '', re.I):
            raise ValueError('SVG stylesheet resources forbidden')
    if len(ids) != len(set(ids)):
        raise ValueError('Duplicate SVG IDs')
    return root


def load_case(case_path):
    case_path = Path(case_path).resolve()
    case = read(case_path)
    if not isinstance(case, dict):
        raise ValueError('case.json must be an object')
    root = case_path.parent
    task = inside(root, case.get('task_file', 'task.md'))
    return case, root, task.read_text(encoding='utf-8-sig')


def contract_schema(contract):
    """Interpret supported contracts without treating schema metadata as output fields."""
    types = {'string', 'object', 'array', 'number', 'integer', 'boolean', 'null'}
    def spec(value):
        if isinstance(value, dict):
            return value
        if isinstance(value, str):
            prefix = value.split(':', 1)[0].strip().lower()
            return {'type': prefix} if prefix in types else {'type': 'string'} if prefix.startswith('path') else {}
        raise ValueError('Unsupported field descriptor')
    if isinstance(contract, dict) and 'properties' in contract:
        if not isinstance(contract['properties'], dict):
            raise ValueError('properties must be an object')
        return {**contract, 'type': 'object'}
    if isinstance(contract, dict) and 'fields' in contract and len(contract) == 1:
        return contract_schema(contract['fields'])
    if isinstance(contract, list):
        props, required = {}, []
        for item in contract:
            if isinstance(item, str):
                props[item] = {}
                required.append(item)
            elif isinstance(item, dict) and isinstance(item.get('name'), str):
                if not isinstance(item.get('required', True), bool):
                    raise ValueError('Field-list required must be boolean')
                props[item['name']] = {k: v for k, v in item.items() if k not in {'name', 'required'}}
                if item.get('required', True):
                    required.append(item['name'])
            else:
                raise ValueError('Unsupported contract field list')
        return {'type': 'object', 'properties': props, 'required': required}
    if isinstance(contract, dict):
        props, required = {}, []
        for key, descriptor in contract.items():
            field = dict(spec(descriptor))
            optional = isinstance(field.get('required'), bool) and not field['required']
            if isinstance(field.get('required'), bool):
                field.pop('required')
            props[key] = field
            if not optional:
                required.append(key)
        return {'type': 'object', 'properties': props, 'required': required}
    raise ValueError('Missing/unsupported output_contract')


def contract_errors(schema, result):
    def schemas(value, path='$'):
        yield value, path
        if not isinstance(value, dict):
            return
        for key in {'properties','patternProperties','$defs','definitions','dependentSchemas'}:
            if isinstance(value.get(key), dict):
                for name, child in value[key].items():
                    yield from schemas(child, path + '.' + key + '.' + name)
        for key in {'additionalProperties','unevaluatedProperties','additionalItems','unevaluatedItems',
                    'items','contains','propertyNames','if','then','else','not','contentSchema'}:
            if isinstance(value.get(key), (dict,bool)):
                yield from schemas(value[key], path + '.' + key)
            elif key=='items' and isinstance(value.get(key),list):
                for i, child in enumerate(value[key]):
                    yield from schemas(child, path + '.items[' + str(i) + ']')
        for key in {'allOf','anyOf','oneOf','prefixItems'}:
            if isinstance(value.get(key), list):
                for i, child in enumerate(value[key]):
                    yield from schemas(child, path + '.' + key + '[' + str(i) + ']')
        if isinstance(value.get('dependencies'),dict):
            for key, child in value['dependencies'].items():
                if isinstance(child,(dict,bool)):
                    yield from schemas(child,path + '.dependencies.' + key)
    forbidden = [path + ': external or invalid schema references are not resolved'
                 for s,path in schemas(schema) if isinstance(s,dict)
                 for key,value in s.items() if key in {'$ref','$dynamicRef','$recursiveRef'}
                 and (not isinstance(value,str) or not value.startswith('#'))]
    if forbidden:
        return forbidden
    try:
        import jsonschema
        validator_class = jsonschema.validators.validator_for(
            schema, default=jsonschema.Draft202012Validator if '$schema' not in schema else None)
        if validator_class is None:
            return ['Unknown JSON Schema dialect: ' + str(schema.get('$schema'))]
        validator_class.check_schema(schema)
        formats = jsonschema.FormatChecker()
        errors = [path + ': unsupported format check ' + s['format'] for s,path in schemas(schema)
                  if isinstance(s,dict) and isinstance(s.get('format'),str) and s['format'] not in formats.checkers]
        errors.extend(str(e.json_path) + ': ' + e.message
                      for e in validator_class(schema, format_checker=formats).iter_errors(result))
        return errors
    except ImportError:
        errors = []
        annotations = {'description','title','$schema','$comment','$id','default','examples','deprecated','readOnly','writeOnly'}
        assertions = {'type','enum','const','required','properties','additionalProperties','items',
                      'minItems','maxItems','uniqueItems','minLength','maxLength','pattern',
                      'minimum','maximum','exclusiveMinimum','exclusiveMaximum'}
        types = {'object','array','string','number','integer','boolean','null'}
        def inspect(s, p='$'):
            if isinstance(s, bool):
                return
            if not isinstance(s, dict):
                errors.append(p + ': schema must be an object or boolean')
                return
            for key in set(s) - annotations - assertions:
                errors.append(p + ': full schema validator unavailable for keyword ' + key)
            if '$schema' in s and s['$schema'] not in {
                    'https://json-schema.org/draft/2020-12/schema',
                    'https://json-schema.org/draft/2019-09/schema',
                    'http://json-schema.org/draft-07/schema#',
                    'http://json-schema.org/draft-06/schema#'}:
                errors.append(p + ': unverified JSON Schema dialect')
            typ = s.get('type')
            if typ is not None and not (isinstance(typ, str) and typ in types or
                    isinstance(typ, list) and typ and all(isinstance(t, str) and t in types for t in typ) and len(typ)==len(set(typ))):
                errors.append(p + ': invalid type declaration')
            if 'properties' in s and not isinstance(s['properties'], dict):
                errors.append(p + ': properties must be an object')
            else:
                for key, child in s.get('properties', {}).items():
                    inspect(child, p + '.properties.' + key)
            for key in ('items','additionalProperties'):
                if key in s:
                    inspect(s[key], p + '.' + key)
            required = s.get('required', [])
            if not isinstance(required, list) or not all(isinstance(k,str) for k in required) or len(required)!=len(set(required)):
                errors.append(p + ': required must contain distinct property names')
            if 'enum' in s and (not isinstance(s['enum'], list) or not s['enum']):
                errors.append(p + ': enum must be a nonempty array')
            for key in ('minItems','maxItems','minLength','maxLength'):
                if key in s and (type(s[key]) is not int or s[key] < 0):
                    errors.append(p + ': ' + key + ' must be a nonnegative integer')
            for key in ('uniqueItems',):
                if key in s and type(s[key]) is not bool:
                    errors.append(p + ': ' + key + ' must be boolean')
            for key in ('minimum','maximum','exclusiveMinimum','exclusiveMaximum'):
                if key in s and (type(s[key]) not in (int,float) or not math.isfinite(s[key])):
                    errors.append(p + ': ' + key + ' must be finite numeric')
            if 'pattern' in s:
                try:
                    re.compile(s['pattern'])
                except (TypeError,re.error):
                    errors.append(p + ': invalid regular expression pattern')
        inspect(schema)
        if errors:
            return errors
        def equal(a,b):
            if isinstance(a,bool) or isinstance(b,bool):
                return type(a) is type(b) and a==b
            if isinstance(a,dict) and isinstance(b,dict):
                return a.keys()==b.keys() and all(equal(a[k],b[k]) for k in a)
            if isinstance(a,list) and isinstance(b,list):
                return len(a)==len(b) and all(equal(x,y) for x,y in zip(a,b))
            return a==b
        def walk(s, v, p='$'):
            if isinstance(s, bool):
                if not s:
                    errors.append(p + ': prohibited by false schema')
                return
            typ = s.get('type')
            predicate = {'object': isinstance(v, dict), 'array': isinstance(v, list), 'string': isinstance(v, str),
                         'number': type(v) in (float,int) and math.isfinite(v),
                         'integer': type(v) in (float,int) and math.isfinite(v) and v==int(v),
                         'boolean': type(v) is bool, 'null': v is None}
            if typ is not None and not any(predicate[t] for t in ([typ] if isinstance(typ,str) else typ)):
                errors.append(p + ': wrong type ' + str(typ))
            if 'enum' in s and not any(equal(v,x) for x in s['enum']):
                errors.append(p + ': outside enum')
            if 'const' in s and not equal(v,s['const']):
                errors.append(p + ': differs from const')
            if isinstance(v, dict):
                errors.extend(p + ': missing ' + k for k in s.get('required', []) if k not in v)
                for k, child in s.get('properties', {}).items():
                    if k in v:
                        walk(child, v[k], p + '.' + k)
                for k in v:
                    if k not in s.get('properties', {}) and 'additionalProperties' in s:
                        walk(s['additionalProperties'],v[k],p + '.' + k)
            if isinstance(v, list):
                if 'items' in s:
                    for i, child in enumerate(v):
                        walk(s['items'], child, p + '[' + str(i) + ']')
                if 'minItems' in s and len(v)<s['minItems'] or 'maxItems' in s and len(v)>s['maxItems']:
                    errors.append(p + ': array length outside bounds')
                if s.get('uniqueItems') and any(equal(v[i],v[j]) for i in range(len(v)) for j in range(i)):
                    errors.append(p + ': array contains duplicate items')
            if isinstance(v,str):
                if 'minLength' in s and len(v)<s['minLength'] or 'maxLength' in s and len(v)>s['maxLength']:
                    errors.append(p + ': string length outside bounds')
                if 'pattern' in s and re.search(s['pattern'],v) is None:
                    errors.append(p + ': string does not match pattern')
            if type(v) in (int,float):
                for key, predicate in [('minimum',lambda a,b:a>=b),('maximum',lambda a,b:a<=b),
                                       ('exclusiveMinimum',lambda a,b:a>b),('exclusiveMaximum',lambda a,b:a<b)]:
                    if key in s and (not math.isfinite(v) or not predicate(v,s[key])):
                        errors.append(p + ': violates ' + key)
        walk(schema, result)
        return errors
    except Exception as exc:
        return ['Invalid or unsupported contract schema: ' + str(exc)]


def index_inputs(case, root, work):
    """Extract real text and locators; scanned pages remain explicitly unextracted."""
    paths = []
    def visit(value, key=''):
        if isinstance(value, dict):
            for k, v in value.items():
                if k != 'output_contract':
                    visit(v, k)
        elif isinstance(value, list):
            for v in value:
                visit(v, key)
        elif isinstance(value, str) and key in {'path', 'file', 'source_file', 'task_file'}:
            paths.append(value)
    visit(case)
    if 'task.md' not in paths and (root / 'task.md').is_file():
        paths.append('task.md')
    entries = []
    for rel in dict.fromkeys(paths):
        entry = {'path': rel, 'status': 'unread'}
        try:
            path = inside(root, rel)
            entry.update(sha256=sha(path), size_bytes=path.stat().st_size)
            if path.suffix.lower() in {'.txt', '.md', '.csv', '.json'}:
                entry['lines'] = [{'line': i, 'text': s} for i, s in enumerate(path.read_text(encoding='utf-8-sig').splitlines(), 1)]
                entry['status'] = 'text_extracted'
            elif path.suffix.lower() == '.svg':
                xml = safe_svg(path)
                entry['elements'] = [{'id': e.get('id'), 'tag': e.tag.rsplit('}', 1)[-1], 'attributes': e.attrib,
                                      'text': ''.join(e.itertext()) if e.tag.rsplit('}',1)[-1] in {'text','tspan'} else ''}
                                     for e in xml.iter() if e.get('id')]
                entry['status'] = 'svg_indexed'
            elif path.suffix.lower() == '.pdf':
                exe = shutil.which('pdftotext')
                if exe:
                    p = subprocess.run([exe, '-layout', str(path), '-'], capture_output=True, timeout=45)
                    if p.returncode:
                        raise ValueError(p.stderr.decode(errors='replace'))
                    entry['pages'] = [{'page': i, 'text': s} for i, s in enumerate(p.stdout.decode('utf-8', errors='replace').split('\f'), 1) if s.strip()]
                    entry['status'] = 'text_extracted_requires_page_review' if entry['pages'] else 'needs_ocr_and_visual_review'
                else:
                    entry['status'] = 'needs_agent_pdf_tool'
            else:
                entry['status'] = 'needs_native_or_visual_reader'
        except Exception as exc:
            entry.update(status='failed', error=str(exc))
        entries.append(entry)
    dump(Path(work) / 'materials.json', entries)
    return entries


def norm(value):
    return ' '.join(unicodedata.normalize('NFC', str(value)).split())


def audit_ir(ir, root):
    """Validate IR structure and evidence locations, never scientific entailment."""
    from .grammar import KINDS, STATUS_DASH
    checks, errors = [], []
    schema = read(Path(__file__).resolve().parents[2]/'schema/pathway_ir.schema.json')
    structural = contract_errors(schema, ir)
    checks.append(check('IR schema', not structural, structural))
    if structural:
        return checks
    if ir['mode'] in {'mechanism', 'custom_svg'}:
        checks.append(check('nonempty biological entities and display instances', bool(ir.get('entities')) and bool(ir.get('instances'))))
    sources_list = ir.get('sources', [])
    sources = {s['id']: s for s in sources_list}
    checks.append(check('source ID uniqueness', len(sources) == len(sources_list)))
    for source in sources_list:
        try:
            path = inside(root, source['path'])
            ok = source.get('sha256') == sha(path)
            checks.append(check('source hash: '+source['id'], ok, source['path']))
        except Exception as exc:
            checks.append(check('source hash: '+str(source.get('id')), False, str(exc)))
    evidence_list = ir.get('evidence', [])
    evidence = {e['id']: e for e in evidence_list}
    checks.append(check('evidence ID uniqueness', len(evidence) == len(evidence_list)))
    evidence_located = set()
    for item in evidence_list:
        eid = item['id']
        source = sources.get(item.get('source_id'))
        if not source:
            checks.append(check('evidence: '+eid, False, 'Unknown source'))
            continue
        try:
            path = inside(root, source['path'])
            loc = item.get('locator', {})
            ok, detail = False, 'Unsupported locator; needs native source review'
            if 'line_start' in loc:
                lines = path.read_text(encoding='utf-8-sig').splitlines()
                start, end = loc['line_start'], loc.get('line_end', loc['line_start'])
                ok = isinstance(start, int) and isinstance(end, int) and 1 <= start <= end <= len(lines)
                fragment = '\n'.join(lines[start-1:end]) if ok else ''
                ok = ok and bool(norm(item.get('quote', ''))) and norm(item['quote']) in norm(fragment)
                detail = {'locator': loc, 'quote_matched': ok, 'semantic_entailment': 'separate native Agent review'}
            elif 'element_id' in loc:
                xml = safe_svg(path)
                nodes = [n for n in xml.iter() if n.get('id') == loc['element_id']]
                ok = len(nodes) == 1 and (not item.get('quote') or norm(item['quote']) in norm(''.join(nodes[0].itertext())))
                detail = loc
            elif 'row' in loc and 'column' in loc:
                rows = list(csv.DictReader(path.open(encoding='utf-8-sig', newline='')))
                index = int(loc['row'])-2
                ok = 0 <= index < len(rows) and rows[index].get(loc['column']) == str(item.get('raw_value', item.get('quote', '')))
                if ok and loc.get('row_key') is not None:
                    key_column = loc.get('row_key_column')
                    ok = bool(key_column) and rows[index].get(key_column) == loc['row_key']
                detail = loc
            elif 'page' in loc:
                exe = shutil.which('pdftotext')
                if exe:
                    p = subprocess.run([exe, '-f', str(loc['page']), '-l', str(loc['page']), str(path), '-'], capture_output=True, timeout=30)
                    ok = p.returncode == 0 and bool(norm(item.get('quote', ''))) and norm(item['quote']) in norm(p.stdout.decode('utf-8', errors='replace'))
                    detail = 'Text matched on physical page; figure/region meaning still requires visual review'
                else:
                    detail = 'pdftotext unavailable'
                if not ok and item.get('basis') == 'native_visual_transcription':
                    checks.append(check('evidence: '+eid, None, {'locator': loc, 'detail': 'Native visual/OCR transcription; no verbatim text-layer match claimed', 'text_layer_detail': detail}))
                    continue
            else:
                checks.append(check('evidence: '+eid, None if item.get('basis') == 'native_visual_transcription' else False, detail))
                continue
            if ok:
                evidence_located.add(eid)
            checks.append(check('evidence: '+eid, ok, detail))
        except Exception as exc:
            checks.append(check('evidence: '+eid, False, str(exc)))
    objects = (ir.get('entities', [])+ir.get('instances', [])+ir.get('relations', [])+
               ir.get('compartments', [])+ir.get('data_encodings', []))
    ids = [o['id'] for o in objects]
    checks.append(check('semantic ID uniqueness', len(ids) == len(set(ids))))
    encodings = {e['id']: e for e in ir.get('data_encodings', [])}
    for obj in objects+ir.get('edits', []):
        oid = str(obj.get('id', obj.get('target_id')))
        refs = obj.get('evidence_ids', [])
        checks.append(check('evidence links: '+oid, bool(refs) and all(e in evidence for e in refs)))
        for ref in refs:
            if ref in evidence and evidence[ref]['source_id'] in sources and ref not in evidence_located and evidence[ref].get('basis') != 'native_visual_transcription':
                # Individual evidence check above carries the actual failure.
                pass
        for name, record in obj.get('values', {}).items():
            refs = record.get('evidence_ids', [])
            checks.append(check('data value evidence: '+oid+'/'+name, bool(refs) and all(e in evidence for e in refs)))
            expected_target = 'instances' if obj in ir.get('instances', []) else 'relations' if obj in ir.get('relations', []) else None
            checks.append(check('data value key used by encoding: '+oid+'/'+name,
                                name in encodings and encodings[name].get('applies_to') == expected_target,
                                'Every supplied value must match a declared encoding on the correct object type'))
    entities = {e['id']: e for e in ir.get('entities', [])}
    instances = {i['id']: i for i in ir.get('instances', [])}
    compartments = {c['id']: c for c in ir.get('compartments', [])}
    for iid, instance in instances.items():
        checks.append(check('instance identity: '+iid, instance.get('entity_id') in entities))
        cid = instance.get('compartment_id')
        checks.append(check('instance compartment: '+iid, cid is None or cid in compartments))
        if instance.get('localization') == 'membrane_spanning':
            checks.append(check('membrane-spanning compartment: '+iid, cid in compartments and compartments[cid].get('kind') == 'membrane'))
        if cid is None:
            unresolved = [u for u in ir.get('uncertainty', []) if u.get('element_id') == iid]
            checks.append(check('unknown localization disclosed: '+iid, instance.get('localization') == 'unknown' and bool(unresolved)))
    for edge in ir.get('relations', []):
        rid = edge['id']
        checks.append(check('edge endpoints: '+rid, edge.get('source') in instances and edge.get('target') in instances))
        rule = KINDS[edge['kind']]
        checks.append(check('relation direction grammar: '+rid, edge.get('direction') in rule['directions'], {'kind': edge['kind'], 'allowed': sorted(rule['directions']), 'actual': edge.get('direction')}))
        if edge['kind'] == 'modification':
            checks.append(check('modification type stated: '+rid, bool(edge.get('qualifier'))))
        if edge.get('direction') == 'unknown':
            unresolved = [u for u in ir.get('uncertainty', []) if u.get('element_id') == rid]
            checks.append(check('unknown direction disclosed: '+rid, bool(unresolved)))
        if edge['kind'] == 'transport' and edge['source'] in instances and edge['target'] in instances:
            source_entity = instances[edge['source']]['entity_id']
            target_entity = instances[edge['target']]['entity_id']
            checks.append(check('transport identity traceable: '+rid, source_entity == target_entity or bool(edge.get('qualifier')), {'source_entity': source_entity, 'target_entity': target_entity, 'note': 'Different cargo/carrier roles require an explicit qualifier and native review'}))
    parents = {o['id']: o.get('parent_id') for o in ir.get('compartments', [])}
    for key in parents:
        seen, current = {key}, parents[key]
        while current:
            if current in seen or current not in compartments:
                errors.append('Invalid or cyclic containment: '+key)
                break
            seen.add(current)
            current = parents.get(current)
    checks.append(check('acyclic containment', not errors, errors))
    encodings = {e['id']: e for e in ir.get('data_encodings', [])}
    for enc in ir.get('data_encodings', []):
        eid = enc['id']
        applies = enc.get('applies_to')
        channel_ok = ((enc['channel'] == 'fill' and applies == 'instances') or
                      (enc['channel'] == 'node_size' and applies == 'instances') or
                      (enc['channel'] == 'edge_width' and applies == 'relations'))
        checks.append(check('encoding target/channel: '+eid, channel_ok))
        objects = ir.get('instances', []) if applies == 'instances' else ir.get('relations', [])
        checks.append(check('encoding has at least one source value: '+eid,
                            any(eid in obj.get('values', {}) for obj in objects),
                            'If every value is genuinely missing, omit the encoding or disclose the empty scale in uncertainty'))
        for obj in objects:
            if enc['id'] in obj.get('values', {}):
                try:
                    from .mechanism import encode_record
                    encode_record(enc, obj['values'][enc['id']])
                    checks.append(check('encoding value valid: '+obj['id']+'/'+eid, True))
                except Exception as exc:
                    checks.append(check('encoding value valid: '+obj['id']+'/'+eid, False, str(exc)))
    canvas = ir.get('canvas', {})
    checks.append(check('positive physical canvas', all(isinstance(canvas.get(k), (int, float)) and not isinstance(canvas.get(k), bool) and canvas[k] > 0 for k in ['width_mm', 'height_mm', 'dpi'])))
    if ir['mode'] == 'edit':
        checks.append(check('edit source declared', ir.get('edit_source_id') in sources))
        checks.append(check('nonempty bounded edit plan', bool(ir.get('edits')) and len(ir.get('edits', [])) <= 100))
    if ir['mode'] == 'chart':
        cfg = ir.get('chart', {})
        checks.append(check('chart source declared', cfg.get('source_id') in sources))
    return checks


def canonical(node, allowed=None):
    allowed = allowed or {}
    attrs = dict(node.attrib)
    text = node.text or ''
    if not text.strip() and node.tag.rsplit('}', 1)[-1] not in {'text', 'tspan'}:
        text = ''
    for field in allowed.get(node.get('id'), []):
        if field == 'text':
            text = '[allowed]'
        else:
            attrs[field] = '[allowed]'
    tail = node.tail if (node.tail or '').strip() else ''
    return (node.tag, tuple(sorted(attrs.items())), text, tail, tuple(canonical(c, allowed) for c in node))


def edit_svg(ir, root, out):
    source = next(s for s in ir['sources'] if s['id'] == ir['edit_source_id'])
    original = inside(root, source['path'])
    before = safe_svg(original)
    after = safe_svg(original)
    nodes = {n.get('id'): n for n in after.iter() if n.get('id')}
    parent_map = {child: parent for parent in after.iter() for child in parent}
    allowed, changes = {}, []
    defs_ids = {e.get('id') for n in after.iter() if n.tag.rsplit('}',1)[-1] in {'defs','marker','pattern','symbol'} for e in n.iter()}
    for patch in ir.get('edits', []):
        target = patch['target_id']
        if target not in nodes or target in defs_ids:
            raise ValueError('Missing target or shared definition edit requires explicit cloning: ' + target)
        n = nodes[target]
        actual_ancestors = []
        ancestor = parent_map.get(n)
        while ancestor is not None:
            if ancestor.get('id'):
                actual_ancestors.append(ancestor.get('id'))
            ancestor = parent_map.get(ancestor)
        expected_ancestors = patch.get('expected_ancestors', [])
        if any(item not in actual_ancestors for item in expected_ancestors):
            raise ValueError('Edit target is not in the required compartment/layer ancestry: '+target)
        operation = patch.get('operation', patch.get('op'))
        if operation in {'set_text', 'replace_text'}:
            if len(n) or n.tag.rsplit('}',1)[-1] not in {'text','tspan'}:
                raise ValueError('Text edits require a leaf text/tspan')
            field, old, new = 'text', n.text, patch['new_value']
        elif operation == 'set_attribute':
            field = patch['attribute']
            if len(n) or n.tag.rsplit('}',1)[-1] not in {'text','tspan','rect','circle','ellipse','line','path','polyline','polygon'}:
                raise ValueError('Attribute edits on containers/shared uses require explicit dependent-change handling')
            if field not in {'x','y','cx','cy','width','height','fill','stroke','stroke-width','font-size','font-family'}:
                raise ValueError('Unsupported patch field: ' + field)
            old, new = n.get(field), str(patch['new_value'])
        else:
            raise ValueError('Unsupported patch operation')
        if old != patch['old_value']:
            raise ValueError('Patch precondition mismatch: ' + target)
        if field == 'text':
            n.text = new
        else:
            n.set(field, new)
        allowed.setdefault(target, []).append(field)
        changes.append({'target_id':target,'field':field,'before':old,'after':new,'evidence_ids':patch['evidence_ids'],
                        'expected_ancestors':expected_ancestors,'actual_ancestors':actual_ancestors,
                        'reason':patch.get('reason'),'human_confirmation':'not_obtained'})
    preserved = canonical(before, allowed) == canonical(after, allowed)
    if not preserved:
        raise ValueError('Non-target SVG changed')
    out = Path(out)
    shutil.copyfile(original, out / 'original.svg')
    candidate = out / 'figure.svg.candidate'
    try:
        ET.ElementTree(after).write(candidate, encoding='utf-8', xml_declaration=True)
        safe_svg(candidate)
        candidate.replace(out / 'figure.svg')
    finally:
        candidate.unlink(missing_ok=True)
    unchanged = [n.get('id') for n in before.iter() if n.get('id') and n.get('id') not in allowed]
    audit = {'original_sha256':sha(original),'output_sha256':sha(out/'figure.svg'),'changes':changes,
             'non_target_preserved':preserved,'non_target_ids':unchanged,'non_target_count':len(unchanged),
             'comparison':'ordered XML structure + sorted attributes + meaningful text; allowed fields masked',
             'human_confirmation':'not_obtained'}
    dump(out / 'edit_audit.json', audit)
    return {'checks':[check('non-target XML preservation',preserved,{'unchanged_ids':unchanged})], 'changes':changes}
