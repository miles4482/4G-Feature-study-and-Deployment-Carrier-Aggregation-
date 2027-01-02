"""Decode Huawei Uu TMF files into capability and configured CA rows."""
import struct
from collections import Counter, defaultdict
from pathlib import Path

from pycrate_asn1dir import RRCLTE

from .earfcn import earfcn_band
from .extract import site_fields

RRC = RRCLTE.EUTRA_RRC_Definitions
DL = RRC.DL_DCCH_Message
UL = RRC.UL_DCCH_Message
BCCH = RRC.BCCH_DL_SCH_Message
CAP = RRC.UE_EUTRA_Capability
CLASS_CC = {'a': 1, 'b': 2, 'c': 2, 'd': 3, 'e': 4, 'f': 5}
MARK = bytes([0x4D, 0x02, 0xDA])


def exact(obj, buf):
    try:
        obj.from_uper(buf)
        enc = obj.to_uper()
        val = obj.get_val()
    except Exception:
        return None
    if enc == buf or (buf.startswith(enc) and set(buf[len(enc):]) <= {0} and len(buf) - len(enc) <= 2):
        return val
    return None


def stable(obj, buf):
    try:
        obj.from_uper(buf)
        enc = obj.to_uper()
        val = obj.get_val()
    except Exception:
        return None, 'fail'
    if enc == buf or (buf.startswith(enc) and set(buf[len(enc):]) <= {0} and len(buf) - len(enc) <= 2):
        return val, 'exact'
    try:
        obj.from_uper(enc)
        val2 = obj.get_val()
    except Exception:
        return val, 'unstable'
    return (val, 'stable') if val2 == val else (val, 'unstable')


def walk(obj, fn):
    if isinstance(obj, dict):
        for key, val in obj.items():
            fn(key, val)
            walk(val, fn)
    elif isinstance(obj, (list, tuple)):
        if isinstance(obj, tuple) and len(obj) == 2 and isinstance(obj[0], str):
            walk(obj[1], fn)
        else:
            for item in obj:
                walk(item, fn)


def msg_name(val):
    message = val.get('message') if isinstance(val, dict) else None
    if isinstance(message, tuple) and len(message) == 2 and message[0] == 'c1' and isinstance(message[1], tuple):
        return message[1][0]
    return None


def msg_ies(val):
    message = val.get('message') if isinstance(val, dict) else None
    if isinstance(message, tuple) and len(message) == 2 and isinstance(message[1], tuple):
        return message[1][1]
    return None


def combinations(cap):
    labels = {}

    def visit(key, val):
        if not (isinstance(key, str) and key.startswith('supportedBandCombination') and isinstance(val, list)):
            return
        for item in val:
            entries = item
            if isinstance(item, dict):
                entries = None
                for field in ('bandParameterList-r13', 'bandParameterList-r11', 'bandParameterList-r10'):
                    if field in item:
                        entries = item[field]
                        break
            if not isinstance(entries, list):
                continue
            bands, parts, total, bad = [], [], 0, False
            for entry in entries:
                if not isinstance(entry, dict):
                    continue
                band = entry.get('bandEUTRA-r10', entry.get('bandEUTRA-r13', entry.get('bandEUTRA')))
                if band is None:
                    continue
                classes = []
                for field in ('bandParametersDL-r10', 'bandParametersDL-r13'):
                    downlink = entry.get(field)
                    if isinstance(downlink, list):
                        for piece in downlink:
                            if isinstance(piece, dict):
                                cls = piece.get('ca-BandwidthClassDL-r10') or piece.get('ca-BandwidthClassDL-r13')
                                if cls:
                                    classes.append(str(cls).lower())
                if not classes:
                    classes = ['a']
                cc = 0
                letters = ''
                for cls in classes:
                    if cls not in CLASS_CC:
                        bad = True
                    cc += CLASS_CC.get(cls, 0)
                    letters += cls.upper()
                total += cc
                bands.append(int(band))
                parts.append(f'{int(band)}{letters}')
            if parts and not bad and total >= 2:
                labels['+'.join(parts)] = {'bands': bands, 'cc': total, 'source': key}

    walk(cap, visit)
    return labels


def bands_of(cap):
    out = []
    for item in (cap.get('rf-Parameters') or {}).get('supportedBandListEUTRA') or []:
        if isinstance(item, dict) and isinstance(item.get('bandEUTRA'), int):
            out.append(item['bandEUTRA'])
    return out


def scell_adds(ies):
    adds, releases = [], []

    def visit(key, val):
        if key in ('sCellToAddModList-r10', 'sCellToAddModListExt-r13') and isinstance(val, list):
            for item in val:
                if not isinstance(item, dict):
                    continue
                ident = item.get('cellIdentification-r10') or item.get('cellIdentification-r13') or {}
                freq = pci = None
                if isinstance(ident, dict):
                    freq = ident.get('dl-CarrierFreq-r10', ident.get('dl-CarrierFreq-r13'))
                    pci = ident.get('physCellId-r10', ident.get('physCellId-r13'))
                adds.append({
                    'index': item.get('sCellIndex-r10', item.get('sCellIndex-r13')),
                    'earfcn': freq,
                    'pci': pci,
                })
        if key in ('sCellToReleaseList-r10', 'sCellToReleaseListExt-r13') and isinstance(val, list):
            releases.extend(val)

    walk(ies, visit)
    return adds, releases


def ho_earfcn(ies):
    found = []

    def visit(key, val):
        if key == 'mobilityControlInfo' and isinstance(val, dict):
            found.append(val)

    walk(ies, visit)
    out = []
    for mob in found:
        freq = mob.get('carrierFreq')
        earfcn = freq.get('dl-CarrierFreq') if isinstance(freq, dict) else freq
        if isinstance(earfcn, int):
            out.append(earfcn)
    return out


def ts_of(payload):
    year = int.from_bytes(payload[20:22], 'big')
    return f'{year:04d}-{payload[22]:02d}-{payload[23]:02d} {payload[24]:02d}:{payload[25]:02d}:{payload[26]:02d}'


def iter_records(path):
    """Yield (payload,) from a TMF file without a size cap."""
    with open(path, 'rb') as fh:
        buf = b''
        started = False
        while True:
            chunk = fh.read(1024 * 1024)
            if chunk:
                buf += chunk
            if not started:
                at = buf.find(b'msg0')
                if at < 0:
                    if not chunk:
                        return
                    buf = buf[-3:]
                    continue
                buf = buf[at:]
                started = True
            while len(buf) >= 8 and buf[:4] == b'msg0':
                length = struct.unpack('>I', buf[4:8])[0]
                if length > 16 * 1024 * 1024:
                    raise ValueError(f'Record length {length} is not a TMF record in {path}')
                if len(buf) < 8 + length:
                    break
                yield buf[8:8 + length]
                buf = buf[8 + length:]
            if not chunk:
                return
            if buf and buf[:4] != b'msg0':
                at = buf.find(b'msg0')
                buf = buf[at:] if at >= 0 else buf[-3:]


def count_records(path):
    count = 0
    for _ in iter_records(path):
        count += 1
    return count


def _file_order(path):
    fields = site_fields(path.name)
    return (fields['tim'], path.name)


def discover_cells(paths, progress=None):
    sib = defaultdict(Counter)
    arrival = defaultdict(Counter)
    outgoing = defaultdict(Counter)
    pending = {}
    seen = Counter()
    for path in sorted(paths, key=_file_order):
        if progress:
            progress(f'Mapping cells in {path.name}')
        for payload in iter_records(path):
            if len(payload) < 54:
                continue
            cell = int.from_bytes(payload[52:54], 'big')
            marked = len(payload) > 108 and payload[103:106] == MARK
            if not marked:
                if len(payload) > 112:
                    val = exact(BCCH, payload[109:])
                    if val and msg_name(val) == 'systemInformationBlockType1':
                        ies = msg_ies(val)
                        band = ies.get('freqBandIndicator') if isinstance(ies, dict) else None
                        if isinstance(band, int):
                            sib[cell][band] += 1
                continue
            seen[cell] += 1
            if len(payload) < 64:
                continue
            ue = payload[56:64].hex()
            if ue in pending and pending[ue][1] != cell:
                earfcn, _src = pending.pop(ue)
                arrival[cell][earfcn] += 1
            if payload[108] != 1:
                continue
            val, quality = stable(DL, payload[109:])
            if not val or quality not in ('exact', 'stable') or msg_name(val) != 'rrcConnectionReconfiguration':
                continue
            for earfcn in ho_earfcn(msg_ies(val)):
                outgoing[cell][earfcn] += 1
                pending[ue] = (earfcn, cell)
    cell_map = {}
    for cell in sorted(set(seen) | set(sib) | set(arrival)):
        if sib[cell]:
            band, count = sib[cell].most_common(1)[0]
            freq = arrival[cell] or outgoing[cell]
            earfcn = freq.most_common(1)[0][0] if freq else None
            cell_map[cell] = {
                'band': band,
                'earfcn': earfcn,
                'source': f'SIB1 Band {band}',
            }
            continue
        source_counts = arrival[cell] or outgoing[cell]
        source_name = 'Handover arrival' if arrival[cell] else 'Handover target'
        if source_counts:
            earfcn, count = source_counts.most_common(1)[0]
            total = sum(source_counts.values())
            band = earfcn_band(earfcn)
            weak = '' if total and count / total >= 0.6 else ', weak plurality'
            cell_map[cell] = {
                'band': band,
                'earfcn': earfcn,
                'source': f'{source_name} EARFCN {earfcn}{weak}',
            }
            continue
        cell_map[cell] = {'band': None, 'earfcn': None, 'source': 'Band not found'}
    return cell_map


def decode_site(site_code, paths, progress=None):
    paths = sorted(paths, key=_file_order)
    cell_map = discover_cells(paths, progress)
    cap_ue = {}
    seen = {}
    messages = Counter()
    reconfig_q = Counter()
    cfg_events = []
    release_events = 0
    cap_not_exact = 0
    first_ts = last_ts = None
    file_stats = []

    for path in paths:
        if progress:
            progress(f'Decoding {path.name}')
        records = 0
        for payload in iter_records(path):
            records += 1
            messages['records'] += 1
            if len(payload) >= 27:
                stamp = ts_of(payload)
                first_ts = first_ts or stamp
                last_ts = stamp
            if not (len(payload) > 108 and payload[103:106] == MARK):
                messages['unmarked'] += 1
                continue
            cell = int.from_bytes(payload[52:54], 'big')
            ue = payload[56:64].hex()
            rec = seen.setdefault(ue, {'cells': set(), 'bands': set()})
            rec['cells'].add(cell)
            band = (cell_map.get(cell) or {}).get('band')
            if band:
                rec['bands'].add(band)
            if payload[108] == 2:
                val = exact(UL, payload[109:])
                if not val or msg_name(val) != 'ueCapabilityInformation':
                    continue
                messages['cap_info'] += 1
                try:
                    containers = val['message'][1][1]['criticalExtensions'][1][1]['ue-CapabilityRAT-ContainerList']
                except Exception:
                    continue
                raw = None
                for container in containers:
                    if container.get('rat-Type') == 'eutra' and isinstance(container.get('ueCapabilityRAT-Container'), (bytes, bytearray)):
                        raw = bytes(container['ueCapabilityRAT-Container'])
                if raw is None:
                    messages['cap_info_no_eutra'] += 1
                    continue
                messages['cap_info_eutra'] += 1
                cap = exact(CAP, raw)
                if cap is None:
                    cap_not_exact += 1
                    continue
                bands = bands_of(cap)
                combos = combinations(cap)
                row = cap_ue.get(ue)
                if row is None:
                    cap_ue[ue] = {
                        'bands': set(bands), 'combos': dict(combos), 'cells': {cell},
                        'category': cap.get('ue-Category'), 'release': cap.get('accessStratumRelease'),
                        'reports': 1,
                    }
                else:
                    row['bands'] |= set(bands)
                    row['combos'].update(combos)
                    row['cells'].add(cell)
                    row['reports'] += 1
            elif payload[108] == 1:
                val, quality = stable(DL, payload[109:])
                if not val:
                    continue
                name = msg_name(val)
                if name == 'ueCapabilityEnquiry':
                    messages['cap_enquiry'] += 1
                    try:
                        req = val['message'][1][1]['criticalExtensions'][1][1].get('ue-CapabilityRequest')
                    except Exception:
                        req = None
                    if req and 'eutra' in req:
                        messages['cap_enquiry_eutra'] += 1
                if name != 'rrcConnectionReconfiguration':
                    continue
                messages['reconfig'] += 1
                reconfig_q[quality] += 1
                if quality not in ('exact', 'stable'):
                    continue
                adds, releases = scell_adds(msg_ies(val))
                if releases:
                    release_events += 1
                if adds:
                    cfg_events.append({
                        'time': ts_of(payload), 'ue': ue, 'cell': cell,
                        'pcell_band': band, 'quality': quality, 'adds': adds,
                    })
        file_stats.append({'name': path.name, 'path': str(path), 'records': records, 'size': path.stat().st_size})

    cap_rows = []
    combo_ues = defaultdict(set)
    for ue, rec in cap_ue.items():
        combos = rec['combos']
        max_cc = max([item['cc'] for item in combos.values()] or [1])
        band_max = {}
        for band in sorted(rec['bands']):
            included = [item['cc'] for item in combos.values() if band in item['bands']]
            band_max[str(band)] = max(included) if included else 1
        for label in combos:
            combo_ues[label].add(ue)
        cap_rows.append({
            'ue': ue, 'reports': rec['reports'], 'cells': sorted(rec['cells']),
            'category': rec['category'], 'release': rec['release'],
            'bands': sorted(rec['bands']), 'max_cc': max_cc, 'ca': max_cc >= 2,
            'band_max_cc': band_max, 'combo_count': len(combos),
            'combos': sorted(combos, key=lambda item: (-combos[item]['cc'], item)),
        })

    site_bands = sorted({info['band'] for info in cell_map.values() if info.get('band')})
    combo_rows = []
    for label, ues in combo_ues.items():
        sample = next(rec['combos'][label] for rec in cap_ue.values() if label in rec['combos'])
        combo_rows.append({
            'combination': label, 'cc': sample['cc'], 'bands': sample['bands'],
            'site_bands': sorted(set(sample['bands']) & set(site_bands)),
            'ues': len(ues), 'source_fields': sample['source'],
        })
    combo_rows.sort(key=lambda row: (row['cc'], -row['ues'], row['combination']))

    cfg_ue = {}
    for event in cfg_events:
        freqs = [add['earfcn'] for add in event['adds']]
        has_freq = bool(freqs) and all(isinstance(freq, int) for freq in freqs)
        sbands = [earfcn_band(freq) if isinstance(freq, int) else None for freq in freqs]
        cc = 1 + len(event['adds']) if has_freq else None
        label = None
        if has_freq:
            label = 'B%s' % event['pcell_band'] + ''.join(' + B%s' % (band if band else '?') for band in sbands)
        row = cfg_ue.setdefault(event['ue'], {
            'ue': event['ue'], 'events': 0, 'freq_events': 0, 'mod_events': 0,
            'max_cc': None, 'pcell_bands': set(), 'cells': set(), 'labels': set(),
            'first': event['time'], 'last': event['time'],
        })
        row['events'] += 1
        row['cells'].add(event['cell'])
        if event['pcell_band']:
            row['pcell_bands'].add(event['pcell_band'])
        row['last'] = event['time']
        if has_freq:
            row['freq_events'] += 1
            row['max_cc'] = cc if row['max_cc'] is None else max(row['max_cc'], cc)
            row['labels'].add(label)
        else:
            row['mod_events'] += 1

    pair_events = Counter()
    pair_ues = defaultdict(set)
    cell_seen = Counter()
    cell_cfg = defaultdict(set)
    for ue, rec in seen.items():
        for cell in rec['cells']:
            cell_seen[cell] += 1
    for event in cfg_events:
        cell_cfg[event['cell']].add(event['ue'])
        freqs = [add['earfcn'] for add in event['adds']]
        if not freqs or not all(isinstance(freq, int) for freq in freqs):
            continue
        sbands = [earfcn_band(freq) for freq in freqs]
        cc = 1 + len(freqs)
        label = 'B%s' % event['pcell_band'] + ''.join(' + B%s' % band for band in sbands)
        pair_events[(cc, event['pcell_band'], label)] += 1
        pair_ues[(cc, event['pcell_band'], label)].add(event['ue'])

    pair_rows = []
    for key, count in pair_events.items():
        cc, pband, label = key
        pair_rows.append({'cc': cc, 'pcell_band': pband, 'carrier_set': label, 'events': count, 'ues': len(pair_ues[key])})
    pair_rows.sort(key=lambda row: (row['cc'], -row['ues'], row['carrier_set'] or ''))

    cfg_rows = []
    for row in cfg_ue.values():
        cfg_rows.append({
            'ue': row['ue'], 'events': row['events'], 'freq_events': row['freq_events'],
            'mod_events': row['mod_events'], 'max_cc': row['max_cc'],
            'pcell_bands': sorted(row['pcell_bands']), 'cells': sorted(row['cells']),
            'carrier_sets': sorted(label for label in row['labels'] if label),
            'first': row['first'], 'last': row['last'],
        })

    cell_rows = []
    for cell in sorted(set(cell_map) | set(cell_seen)):
        info = cell_map.get(cell) or {'band': None, 'earfcn': None, 'source': 'Band not found'}
        cell_rows.append({
            'local_cell': cell, 'band': info['band'], 'earfcn': info['earfcn'],
            'band_source': info['source'], 'ue_ids_seen': cell_seen.get(cell, 0),
            'ue_ids_with_scell_list': len(cell_cfg.get(cell, set())),
        })

    fields = site_fields(paths[0].name) if paths else {}
    site = site_code or fields.get('site_code') or 'UNKNOWN'
    tids = sorted({site_fields(path.name)['tid'] for path in paths if site_fields(path.name)['tid']})
    return {
        'site_code': site,
        'thana_code': site[:7],
        'short_name': site[:5],
        'window': [first_ts, last_ts],
        'tids': tids,
        'messages': dict(messages),
        'reconfig_quality': dict(reconfig_q),
        'capability_ues': len(cap_ue),
        'cap_not_exact': cap_not_exact,
        'unique_trace_ids': len(seen),
        'release_events': release_events,
        'cfg_events': len(cfg_events),
        'site_bands': site_bands,
        'files': [path.name for path in paths],
        'file_stats': file_stats,
        'cap_rows': cap_rows,
        'combo_rows': combo_rows,
        'cfg_rows': cfg_rows,
        'pair_rows': pair_rows,
        'cell_rows': cell_rows,
    }


def decode_all(tmf_paths, progress=None):
    groups = defaultdict(list)
    for path in tmf_paths:
        site = site_fields(Path(path).name)['site_code'] or 'UNKNOWN'
        groups[site].append(Path(path))
    sites = []
    for site in sorted(groups):
        if progress:
            progress(f'Site {site}: {len(groups[site])} TMF file(s)')
        sites.append(decode_site(site, groups[site], progress))
    return sites
