# -*- coding: utf-8 -*-
"""Full pipeline: profile -> checks -> reports -> autoverification.

Any failure aborts with a clear diagnosis:
  broken profile       -> ProfileError (edition never activates)
  form does not match  -> FormMismatch (masks of the edition cannot read it)
  data invariants fail -> report is NOT generated (strict mode)
  report differs from the reference -> ОШИБКИ_ПРОВЕРКИ.txt next to reports

Success means: report generated AND verified against the reference built
from the same edition.
"""

import datetime
import os


class PipelineResult:
    def __init__(self):
        self.report_path = None
        self.status = None      # 'сгенерирован, проверка ПРОЙДЕНА' | ...
        self.issues = []
        self.error = None       # fatal per-report error text

    @property
    def ok(self):
        return bool(self.report_path) and not self.issues and not self.error


def report_needs_yearly(profile, report_key):
    rep = profile['отчёты'][report_key]
    if rep.get('тип', 'таблица') == 'таблица':
        return bool(rep.get('годовые_поля'))
    if rep.get('тип') == 'свод':
        for m in rep.get('чтение', {}).get('меры', {}).values():
            if m.get('папка') == 'годовая':
                return True
    return False


def build_one_report(profile, report_key, base_dir, current_folder,
                    yearly_folder, month, year, output_dir, log=print):
    """Generate a single report. Returns PipelineResult (no verification)."""
    from .builder import collect_table_rows, collect_pivot, collect_zab, \
        load_mkb, FormMismatch
    from .reporter_table import build_table_report
    from .reporter_pivot import build_pivot_report
    from .reporter_zab import build_zab_report

    res = PipelineResult()
    rep = profile['отчёты'][report_key]
    rtype = rep.get('тип', 'таблица')
    try:
        if rtype == 'таблица':
            rows, _skipped = collect_table_rows(
                profile, report_key, current_folder, yearly_folder, log=log)
            res.report_path = build_table_report(
                rep, rows, month, year, output_dir, log=log)
        elif rtype == 'свод':
            mkb = load_mkb(base_dir, profile.get('справочники', {}).get(
                'мкб', 'СправочникМКБ.xlsx'))
            data = collect_pivot(profile, report_key, current_folder,
                                 yearly_folder, mkb, log=log)
            res.report_path = build_pivot_report(
                rep, data, month, year, output_dir, log=log)
        elif rtype == 'шаблон':
            form_data, _skipped = collect_zab(
                profile, report_key, current_folder, log=log)
            res.report_path = build_zab_report(
                rep, form_data, month, year, output_dir, base_dir, log=log)
        else:
            res.error = 'неизвестный тип отчёта: %r' % rtype
    except FormMismatch as e:
        res.error = ('форма не соответствует редакции "%s": %s'
                     % (profile.get('редакция'), e))
    except Exception as e:
        res.error = '%s: %s' % (type(e).__name__, e)
    return res


def _check_label(check):
    """Короткое имя проверки для сообщений об ошибках."""
    kind = check.get('тип')
    if kind == 'правило':
        return 'правило «%s»' % check.get('правило', '')
    if kind == 'сумма_районов_равна_области':
        return 'сумма районов = область (%s)' % ', '.join(
            check.get('показатели', []))
    return str(kind or '?')


def run_sanity_checks(profile, base_dir, current_folder, yearly_folder, log=print):
    """Data invariants from the profile (fire BEFORE generation)."""
    from .builder import collect_table_rows, FormMismatch

    issues = []
    for check in profile.get('проверки', []):
        rk = check.get('отчёт')
        if not rk or rk not in profile.get('отчёты', {}):
            issues.append('проверка ссылается на неизвестный отчёт %r' % rk)
            continue
        try:
            rows, _sk = collect_table_rows(
                profile, rk, current_folder, yearly_folder,
                log=lambda *a: None, quiet=True)
        except FormMismatch as e:
            issues.append('не удалось собрать данные для проверок '
                          '(%s, %s): %s' % (rk, _check_label(check), e))
            continue
        from .builder import check_sanity_rules
        check_profile = dict(profile, проверки=[check])
        issues.extend(check_sanity_rules(check_profile, rows, log=log))
    return issues


def _write_errors_file(output_dir, edition, month, year, all_issues):
    """ОШИБКИ_ПРОВЕРКИ.txt рядом с отчётами (общий формат для всех сценариев)."""
    try:
        os.makedirs(output_dir, exist_ok=True)
        path = os.path.join(output_dir, 'ОШИБКИ_ПРОВЕРКИ.txt')
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write('ПРОВЕРКА ОТЧЁТОВ НЕ ПРОЙДЕНА\n')
            fh.write('Дата: %s\n'
                     % datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
            fh.write('Редакция: %s\n' % edition)
            fh.write('Период: %s мес. %s г.\n' % (month, year))
            fh.write('=' * 60 + '\n\n')
            for iss in all_issues:
                fh.write('  - %s\n' % iss)
        return path
    except OSError:
        return None


def verify_existing(profile, report_keys, base_dir, current_folder,
                    yearly_folder, month, year, output_dir, log=print):
    """Проверить УЖЕ СГЕНЕРИРОВАННЫЕ файлы отчётов против эталона профиля.

    Отчёты не пересоздаются — только сверка (как отдельная проверка
    в старой программе). Возвращает {'results': {ключ: [ошибки]},
    'verdict': ..., 'errors_file': ...}.
    """
    from .reporter_table import _subst
    from .verification import verify_report

    edition = profile.get('редакция', '?')
    results = {}
    all_issues = []
    for rk in report_keys:
        rep = profile['отчёты'][rk]
        fname = _subst(rep['файл'], month, year)
        path = os.path.join(output_dir, fname)
        log('[%s] Проверка файла %s...' % (edition, fname))
        if not os.path.exists(path):
            issues = ['файл отчёта не найден: %s' % fname]
        else:
            try:
                issues = verify_report(profile, rk, path, month, year,
                                       base_dir, current_folder,
                                       yearly_folder, log=lambda *a: None)
            except Exception as e:
                issues = ['Не удалось построить эталон для сверки: %s' % e]
        results[rk] = issues or []
        all_issues.extend('"%s": %s' % (rk, i) for i in issues)
        if issues:
            log('  [НЕ ПРОЙДЕНА] %s: расхождений %d' % (rk, len(issues)))
        else:
            log('  [ПРОЙДЕНА] %s' % rk)

    verdict = 'НЕ ПРОЙДЕНА' if all_issues else 'ПРОЙДЕНА'
    errors_file = None
    if all_issues:
        errors_file = _write_errors_file(output_dir, edition, month, year,
                                         all_issues)
    return {'results': results, 'verdict': verdict, 'errors_file': errors_file}


def run_pipeline(profile, report_keys, base_dir, current_folder, yearly_folder,
                 month, year, output_dir, strict=True, log=print,
                 verify=True):
    """Generate the selected reports and verify them.

    Returns a dict:
      {'results': {report_key: PipelineResult},
       'sanity_issues': [...],
       'verdict': 'ПРОЙДЕНА' | 'НЕ ПРОЙДЕНА' | 'ПРЕРВАНО',
       'errors_file': path | None}
    """
    from .verification import verify_report

    edition = profile.get('редакция', '?')
    log('[%s] Сбор данных и проверка инвариантов...' % edition)
    sanity_issues = []
    try:
        sanity_issues = run_sanity_checks(profile, base_dir, current_folder,
                                          yearly_folder, log=log)
    except Exception as e:
        sanity_issues.append('проверки не выполнились: %s' % e)

    results = {}
    aborted = False
    if sanity_issues and strict:
        log('  [ПРЕРВАНО] инварианты редакции нарушены — отчёты не генерировались')
        aborted = True

    if not aborted:
        for rk in report_keys:
            rep = profile['отчёты'][rk]
            log('[%s] Генерация отчёта "%s"...' % (edition, rk))
            res = build_one_report(profile, rk, base_dir, current_folder,
                                   yearly_folder, month, year, output_dir,
                                   log=log)
            if res.error:
                log('  [ОШИБКА] %s' % res.error)
                if strict:
                    aborted = True
                    break
            elif verify:
                log('[%s] Автопроверка "%s" против эталона...' % (edition, rk))
                issues = verify_report(profile, rk, res.report_path, month,
                                       year, base_dir, current_folder,
                                       yearly_folder, log=log)
                res.issues = issues if issues else []
                if issues:
                    log('  [НЕ ПРОЙДЕНА] расхождений: %d' % len(issues))
                else:
                    log('  [ПРОЙДЕНА] отчёт совпадает с эталоном')
            results[rk] = res

    all_issues = list(sanity_issues)
    for rk, res in results.items():
        if res.error:
            all_issues.append('"%s": %s' % (rk, res.error))
        all_issues.extend('"%s": %s' % (rk, i) for i in res.issues)

    verdict = 'ПРЕРВАНО' if (aborted and not results) else \
        ('НЕ ПРОЙДЕНА' if all_issues else 'ПРОЙДЕНА')

    errors_file = None
    if all_issues:
        errors_file = _write_errors_file(output_dir, edition, month, year,
                                         all_issues)

    return {'results': results, 'sanity_issues': sanity_issues,
            'verdict': verdict, 'errors_file': errors_file}
