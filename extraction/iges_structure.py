# -*- coding: utf-8 -*-
"""IGES Type 402 그룹 구조를 일반적으로 해석한다.

특정 차종/품번/폴더명에 의존하지 않는다. IGES의 402(Form 7) Group 멤버
참조를 읽어 그룹 그래프를 만들고, 실제 추출된 판넬 품번과 교차시켜
ASSY -> 단품 맵과 용접점 -> 판넬조합 힌트를 생성한다.
"""
from __future__ import annotations

import json, re
from collections import defaultdict, deque


def norm_part(v):
    return re.sub(r'[\s_\-]+', '', str(v or '')).upper()


def _sec(line):
    return line[72:73] if len(line) >= 73 else ''


def _i(s, default=0):
    try: return int(str(s).strip() or default)
    except Exception:
        m = re.search(r'[-+]?\d+', str(s))
        return int(m.group()) if m else default


def _fields(line):
    body=(line.rstrip('\r\n')+' '*80)[:72]
    return [body[i:i+8] for i in range(0,72,8)]


def _read_raw(path):
    d=[]; p=[]
    with open(path,'r',encoding='latin-1',errors='replace') as f:
        for line in f:
            s=_sec(line)
            if s=='D': d.append(line.rstrip('\r\n'))
            elif s=='P': p.append(line.rstrip('\r\n'))
    return d,p


def _directory(dlines):
    out=[]
    for k in range(0,len(dlines)-1,2):
        f1,f2=_fields(dlines[k]),_fields(dlines[k+1])
        de=_i(dlines[k][73:80], k+1) if len(dlines[k])>=80 else k+1
        out.append({'order':k//2+1,'de':de,'type':_i(f1[0]),'form':_i(f2[4])})
    return out


def _params(plines):
    chunks=defaultdict(list)
    for line in plines:
        x=line+' '*max(0,80-len(line)); de=_i(x[64:72])
        if de: chunks[de].append(x[:64].rstrip())
    return {k:''.join(v).strip() for k,v in chunks.items()}


def _tokens(text):
    return [x.strip() for x in re.split(r'[,;]', text or '') if x.strip()]


def _group_members(text, valid):
    """402 Form7의 `402,N,member1,...memberN,...`를 보수적으로 해석."""
    t=_tokens(text)
    if len(t)<2 or _i(t[0])!=402: return []
    n=_i(t[1],-1)
    if n<0 or n>100000 or len(t)<2+n: return []
    vals=[]
    for x in t[2:2+n]:
        if re.fullmatch(r'[-+]?\d+',x):
            v=abs(int(x))
            if v in valid and v not in vals: vals.append(v)
    return vals


# 전체 품번은 5+5자 형태를 우선. 문자 포함도 허용한다.
_FULL_RE=re.compile(r'(?<![0-9A-Z])([0-9A-Z]{5})[-_ ]?([0-9A-Z]{5})(?![0-9A-Z])',re.I)
_BASE_RE=re.compile(r'(?<![0-9A-Z])([0-9A-Z]{5})(?![0-9A-Z])',re.I)
_VARIANT_RE=re.compile(r'(?<![0-9A-Z])([A-Z0-9]{5})(?![0-9A-Z])',re.I)


def _looks_like_part_base5(token):
    """5자리 품번 앞쪽 토큰인지 보수적으로 판정한다.

    CATIA/IGES 그룹명에는 ``#Final_71650``처럼 영문 설명 + 숫자가 붙어
    있는 경우가 많다. 기존 정규식은 ``FINAL71650``을 10자리 품번으로
    오인했다. 특정 차종 번호를 하드코딩하지 않고, 자동차 품번의 앞 5자리
    쪽에는 숫자가 충분히 포함된다는 구조적 특징만 사용한다.

    예: 71650, 716E4 -> True / FINAL, XB000 -> False
    """
    t = norm_part(token)
    return len(t) == 5 and sum(ch.isdigit() for ch in t) >= 4


def extract_full_parts(name):
    out=[]
    for a,b in _FULL_RE.findall(str(name or '')):
        # ``FINAL_71650`` / ``XB000-XC000`` 같은 폴더 설명을 품번으로
        # 오인하지 않는다. 첫 5자리만 보수적으로 품번 stem인지 판정한다.
        if not _looks_like_part_base5(a):
            continue
        token=norm_part(a+b)
        if token not in out:
            out.append(token)
    return out


def extract_base5(name):
    out=[]
    for x in _BASE_RE.findall(str(name or '')):
        x=x.upper()
        if _looks_like_part_base5(x) and x not in out:
            out.append(x)
    return out


def _expanded_assy_keys(name):
    """Type402 이름에 압축 표기된 ASSY variant를 모두 복원한다.

    예를 들어 ``#Final_64300EK000-EK010-EK030``처럼 첫 항목에만 5자리
    base가 있고 뒤에는 5자리 suffix만 나열되는 CATIA 이름을
    ``64300EK000 / 64300EK010 / 64300EK030``으로 일반화해 반환한다.

    특정 차종/품번/사양 문자열은 사용하지 않는다. 첫 full 5+5 품번의 base와,
    그 뒤 구분자(-/_/공백)로 이어진 5자리 suffix 토큰만 결합한다.
    """
    text = str(name or '').upper()
    full = extract_full_parts(text)
    out = list(full)
    if not full:
        return out

    # 문자열에서 실제 첫 full 품번 위치를 찾아 그 뒤쪽의 압축 suffix만 읽는다.
    first_match = None
    for m in _FULL_RE.finditer(text):
        if _looks_like_part_base5(m.group(1)):
            first_match = m
            break
    if first_match is None:
        return out

    base = norm_part(first_match.group(1))
    tail = text[first_match.end():]
    # suffix는 반드시 구분자 뒤에 독립 5자리 토큰으로 나타나야 한다.
    # 설명문 속 임의 영숫자 5자리를 variant로 오인하지 않도록 한다.
    for m in re.finditer(r'(?:^|[-_/\s])([A-Z0-9]{5})(?=$|[-_/\s])', tail):
        suffix = norm_part(m.group(1))
        if len(suffix) != 5:
            continue
        key = base + suffix
        if key not in out:
            out.append(key)
    return out


def _combo_tokens(name):
    s=str(name or '')
    if '+' not in s: return []
    # 설명문보다 + 로 연결된 첫 토큰군만 취한다.
    parts=[p.strip() for p in s.split('+')]
    toks=[]
    for p in parts:
        m=re.search(r'([0-9A-Z]{5,10})',p,re.I)
        if not m: return []
        tok=norm_part(m.group(1))
        if len(tok)<5: return []
        toks.append(tok)
    return toks if len(toks)>=2 else []


def _name_map_from_model(model, entries):
    names={}
    if model is None: return names
    n=min(model.NbEntities(),len(entries))
    for i in range(1,n+1):
        try:
            e=model.Entity(i)
            if e.HasName():
                nv = e.NameValue()
                name = nv.ToCString().strip() if nv is not None else ''
                if name: names[entries[i-1]['de']]=name
        except Exception: pass
    return names


def build_structure_metadata(path, model=None, known_panel_parts=()):
    d,p=_read_raw(path); entries=_directory(d); valid={e['de'] for e in entries}
    byde={e['de']:e for e in entries}; pm=_params(p); names=_name_map_from_model(model,entries)
    groups={}
    parents=defaultdict(set)
    for e in entries:
        if e['type']!=402: continue
        members=_group_members(pm.get(e['de'],''),valid)
        groups[e['de']]={'name':names.get(e['de'],''),'members':members}
        for m in members: parents[m].add(e['de'])

    known={norm_part(x):str(x) for x in known_panel_parts if norm_part(x)}

    # 각 DE 이름에서 실제 알려진 판넬을 찾는다. 하드웨어/기타 형상은 known과
    # 교차되지 않으므로 자동 배제된다.
    de_parts=defaultdict(set)
    for de,name in names.items():
        nn=norm_part(name)
        for k in known:
            if k and k in nn: de_parts[de].add(k)

    # 그룹의 모든 하위 known panel 집합을 memoized DFS로 계산.
    memo={}; visiting=set()
    def descendants(g):
        if g in memo: return memo[g]
        if g in visiting: return set()
        visiting.add(g); out=set(de_parts.get(g,set()))
        for m in groups.get(g,{}).get('members',[]):
            out.update(de_parts.get(m,set()))
            if m in groups: out.update(descendants(m))
        visiting.discard(g); memo[g]=out; return out

    # 조상 경로에서 사양 suffix를 찾고 base-only 그룹에 결합한다.
    def ancestor_suffixes(de,max_depth=8):
        q=deque([(de,0)]); seen={de}; suffix=[]
        while q:
            cur,depth=q.popleft()
            if depth>max_depth: continue
            for par in parents.get(cur,()):
                if par in seen: continue
                seen.add(par); nm=groups.get(par,{}).get('name','')
                for fp in extract_full_parts(nm):
                    s=fp[-5:]
                    if s not in suffix: suffix.append(s)
                # XB000/XC000 같은 suffix만 별도 표기된 경우
                for v in re.findall(r'(?<![0-9A-Z])([A-Z]{1,3}\d{2,4})(?![0-9A-Z])',nm,re.I):
                    vv=v.upper()
                    if len(vv)==5 and vv not in suffix: suffix.append(vv)
                q.append((par,depth+1))
        return suffix

    def ancestor_names(de, max_depth=8):
        """해당 그룹의 조상 그룹 이름을 가까운 순서대로 보존한다.

        같은 이름의 ASSY 그룹이 도면의 서로 다른 가지에 여러 번 존재할 수
        있으므로 이름만으로 합치지 않고 DE와 조상 문맥을 진단용 메타데이터에
        남긴다. 특정 폴더명(COMMON/CTBA 등)은 해석하지 않는다.
        """
        q=deque([(de,0)]); seen={de}; out=[]
        while q:
            cur,depth=q.popleft()
            if depth>=max_depth: continue
            for par in parents.get(cur,()):
                if par in seen: continue
                seen.add(par)
                nm=groups.get(par,{}).get('name','')
                if nm and nm not in out: out.append(nm)
                q.append((par,depth+1))
        return out

    assy=defaultdict(set)
    assy_variants=defaultdict(list)

    def add_assy_variant(key, de, nm, leaves):
        key=norm_part(key)
        if not key or not leaves: return
        parts=sorted(set(leaves))
        assy[key].update(parts)  # 구 코드 호환용 union map
        rec={
            'de': de,
            'name': nm,
            'ancestors': ancestor_names(de),
            'parts': parts,
        }
        # 동일 DE/동일 parts 중복만 제거. 같은 이름이라도 다른 가지면 유지한다.
        if not any(x.get('de')==de and x.get('parts')==parts for x in assy_variants[key]):
            assy_variants[key].append(rec)

    for de,g in groups.items():
        leaves=descendants(de)
        if not leaves: continue
        nm=g['name']; full=_expanded_assy_keys(nm)
        for fp in full:
            add_assy_variant(fp, de, nm, leaves)
        # #Final_71650 같이 base만 있는 그룹은 가까운 조상의 variant suffix와 결합.
        if not full:
            suffixes = ancestor_suffixes(de)
            # 조상명에 사양 suffix가 없으면 실제 하위 판넬 suffix의 유일 최빈값만
            # 보조 추론한다. 특정 사양 문자열은 하드코딩하지 않는다.
            if not suffixes:
                from collections import Counter
                cnt = Counter(x[-5:] for x in leaves if len(x) >= 10)
                if cnt:
                    top = cnt.most_common()
                    if len(top) == 1 or top[0][1] > top[1][1]:
                        suffixes = [top[0][0]]
            for base in extract_base5(nm):
                for suf in suffixes:
                    add_assy_variant(base+suf, de, nm, leaves)

    # 용접조합 그룹과 각 용접점의 정확한 조상 combo를 찾는다.
    combo_groups={de:_combo_tokens(g['name']) for de,g in groups.items() if _combo_tokens(g['name'])}
    weld_to_combos=defaultdict(list)
    weld_de=[(de,nm) for de,nm in names.items() if re.search(r'(?:GN|SF|SP)\d+[_\s-]*\d+(?:\.\d+)?$',nm,re.I)]
    for de,nm in weld_de:
        q=deque([(de,0)]); seen={de}; found=[]; best=None
        while q:
            cur,depth=q.popleft()
            if best is not None and depth>best: continue
            for par in parents.get(cur,()):
                if par in seen: continue
                seen.add(par)
                if par in combo_groups:
                    best=depth+1 if best is None else best
                    found.append(combo_groups[par])
                q.append((par,depth+1))
        # 중복 제거
        uniq=[]
        for c in found:
            if c not in uniq: uniq.append(c)
        if uniq: weld_to_combos[nm]=uniq

    global_combos=[]
    for combo in combo_groups.values():
        if combo not in global_combos:
            global_combos.append(combo)

    # 용접점별 Type402 조상 경로를 그대로 저장한다. 그룹 이름의 의미는
    # extraction 단계에서 해석하지 않는다.
    weld_context=defaultdict(list)
    for de,nm in weld_de:
        q=deque([(de,0)]); seen={de}; anc=[]
        while q:
            cur,depth=q.popleft()
            if depth>=12:
                continue
            for par in parents.get(cur,()):
                if par in seen:
                    continue
                seen.add(par)
                pname=groups.get(par,{}).get('name','')
                if pname:
                    anc.append((depth+1,par,pname))
                q.append((par,depth+1))
        anc.sort(key=lambda x:(x[0],x[1]))
        # 가장 가까운 조상 Type402 그룹 중 실제 known panel descendant를
        # 가진 그룹을 branch context로 보존한다. 폴더명/차종/품번을 해석하지
        # 않고 IGES 참조 그래프 자체만 사용한다. 해당 조상이 없으면 기존처럼
        # 빈 branch context로 남겨 geometry fallback을 허용한다.
        branch_depth = None
        branch_group_de = []
        branch_group_names = []
        branch_parts = []
        for depth_i, par_de, par_name in anc:
            leaves = sorted(descendants(par_de)) if par_de in groups else []
            if leaves:
                branch_depth = depth_i
                branch_group_de = [par_de]
                branch_group_names = [par_name] if par_name else []
                branch_parts = leaves
                break

        weld_context[nm].append({
            'de':de,
            'ancestors':[x[2] for x in anc],
            'ancestor_group_de':[x[1] for x in anc],
            'branch_depth':branch_depth,
            'branch_group_de':branch_group_de,
            'branch_group_names':branch_group_names,
            'branch_parts':branch_parts,
        })

    # Type402 group-to-group 그래프도 보존한다. 다른 도면에서 직접 DE 공통
    # branch가 존재하면 후속 로직이 문자열 없이도 사용할 수 있다.
    group_graph={
        str(de):{
            'name':g.get('name',''),
            'members':[m for m in g.get('members',[]) if m in groups],
            'parents':sorted(parents.get(de,())),
        }
        for de,g in groups.items()
    }

    # extraction 단계에서 named Type402 group 자체를 하나의 합성 Shape로
    # 거리 계산하지 않고 실제 surface member를 직접 사용할 수 있도록 raw DE
    # 관계를 함께 보존한다. model index <-> DE는 IGES directory 순서와 동일한
    # 모델 순서를 사용하며, 기존 _name_map_from_model과 같은 가정이다.
    model_index_to_de = {str(i + 1): e['de'] for i, e in enumerate(entries)}
    de_types = {str(e['de']): e['type'] for e in entries}
    group_members = {str(de): list(g.get('members', [])) for de, g in groups.items()}
    # 모든 DE가 어떤 Type402 그룹에 직접 포함되는지 보존한다.
    # extraction 단계에서 '#Final Shape' 하위 descendant만 geometry 후보로
    # 제한할 때 surface/group 어느 쪽에 이름이 붙어 있어도 동일하게 판별한다.
    de_parent_groups = {str(de): sorted(parents.get(de, ()))
                        for de in valid if parents.get(de)}

    assy_family_variants = defaultdict(list)
    for key in assy_variants:
        nk = norm_part(key)
        if len(nk) >= 10 and _looks_like_part_base5(nk[:5]):
            stem = nk[:5]
            if nk not in assy_family_variants[stem]:
                assy_family_variants[stem].append(nk)

    return {
        'version':6,
        'source':path,
        'assy_to_parts':{k:sorted(v) for k,v in assy.items()},
        'assy_variants':dict(assy_variants),
        'assy_family_variants':{k:sorted(v) for k,v in assy_family_variants.items()},
        'weld_to_combos':dict(weld_to_combos),
        'global_weld_combos':global_combos,
        'weld_context':dict(weld_context),
        # process_welds()가 실제로 branch별 weld entity를 묶을 수 있도록
        # 동일 내용을 실행용 키로도 제공한다.
        'weld_entity_contexts':dict(weld_context),
        'model_index_to_de':model_index_to_de,
        'de_types':de_types,
        'group_members':group_members,
        'de_parent_groups':de_parent_groups,
        'group_graph':group_graph,
        'stats':{'groups':len(groups),'assy_keys':len(assy),
                 'assy_variant_nodes':sum(len(v) for v in assy_variants.values()),
                 'weld_combo_hints':len(weld_to_combos),'global_combos':len(global_combos)},
    }


def save_structure_metadata(meta,path):
    with open(path,'w',encoding='utf-8') as f: json.dump(meta,f,ensure_ascii=False,indent=2)
    return path


def load_structure_metadata(path):
    if not path or not __import__('os').path.exists(path): return {}
    with open(path,encoding='utf-8') as f: return json.load(f)


def token_matches_part(token,part):
    t,p=norm_part(token),norm_part(part)
    return bool(t and p and (t==p or p.startswith(t) or t.startswith(p)))


def combo_resolution_hints(combos, candidate_parts):
    """Type402 combo token을 geometry 후보에 보수적으로 resolve한다.

    반환 레코드의 ``resolved``에는 *유일하게 해석된 token*만 들어간다.
    짧은 token이 여러 품번에 걸리거나 후보가 없으면 임의 선택하지 않고
    ``unresolved``로 남긴다. 중요한 점은 token 하나가 모호하더라도 이미
    확정된 다른 token까지 버리지 않는다는 것이다.

    이 함수는 weld-specific/direct Type402 combo용이다. 도면 전체에서 모은
    global combo를 geometry 삭제 조건으로 승격시키는 용도로 사용하면 안 된다.
    """
    candidates = list(dict.fromkeys(candidate_parts or ()))
    out = []
    seen = set()
    for combo in combos or []:
        used = set()
        resolved = []
        unresolved = []
        for tok in combo:
            matches = [p for p in candidates
                       if p not in used and token_matches_part(tok, p)]
            if len(matches) == 1:
                picked = matches[0]
                used.add(picked)
                resolved.append(picked)
            else:
                # 0개/2개 이상 모두 미확정. 첫 후보를 임의 선택하지 않는다.
                unresolved.append({'token': tok, 'matches': list(matches)})

        sig = (tuple(resolved), tuple(x['token'] for x in unresolved), len(combo))
        if sig in seen:
            continue
        seen.add(sig)
        out.append({
            'tokens': list(combo),
            'resolved': resolved,
            'unresolved': unresolved,
            'complete': bool(combo) and not unresolved and len(resolved) == len(combo),
        })
    return out


def combo_matched_parts(combos, candidate_parts):
    """완전히 resolve된 combo만 반환한다(기존 API 호환).

    부분 해석 정보가 필요하면 :func:`combo_resolution_hints`를 사용한다.
    """
    out = []
    for rec in combo_resolution_hints(combos, candidate_parts):
        resolved = rec['resolved']
        if rec['complete'] and resolved and resolved not in out:
            out.append(resolved)
    return out
