# tests

`TODO/test/Check.md` 的自动化实现位于 [`all-tools/`](all-tools/README.md)。

```powershell
py -X utf8 tests\all-tools\prepare_fixtures.py --force
py -X utf8 tests\all-tools\run_all.py --scenario both --parallel 4
py -X utf8 tests\all-tools\validate_matrix.py
```

- 结果：`tests/all-tools/results/run-<时间戳>.json|.md`
- 缺陷与契约差异：`tests/all-tools/FINDINGS.md`
- 只依赖 Python 3 标准库；不需要 requests 或 pywin32。
