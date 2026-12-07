"""Package only public runtime resources; never include users' input/output folders."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED,ZipInfo
import argparse

ROOT=Path(__file__).resolve().parents[1]
def build(out):
    selected=[ROOT/n for n in ['README.md','SKILL.md','requirements.txt','.gitignore','.gitattributes']]
    for folder in ['scripts','references','tools']:
        selected.extend(p for p in (ROOT/folder).rglob('*') if p.is_file() and p.suffix in ['.py','.mjs','.md'])
    selected.extend(ROOT/'assets'/n for n in ['公司规则.json','人效规则.json','打卡报表模板.xlsx','汇总报表模板.xlsx','人事报表模板.xlsx'])
    selected.extend(ROOT/'examples'/n for n in ['create_sample.py','原始月报_虚构示例.xlsx','人事工作簿_虚构示例.xlsx'])
    out=Path(out);out.parent.mkdir(exist_ok=True,parents=True)
    with ZipFile(out,'w',ZIP_DEFLATED) as z:
        for f in sorted(set(selected)):
            assert f.is_file(),f
            rel=f.relative_to(ROOT)
            assert not any(x in rel.parts for x in ['input','inputs','output','outputs','__pycache__'])
            if f.suffix=='.xlsx' and f.parent.name=='assets':
                with ZipFile(f) as source:
                    assert not any(x.startswith(('xl/comments','xl/threadedComments','xl/persons','xl/media','xl/drawings','xl/externalLinks')) for x in source.namelist()),'Template still contains private metadata'
            info=ZipInfo('hr-attendance/'+rel.as_posix(),date_time=(2020,1,1,0,0,0));info.compress_type=ZIP_DEFLATED
            info.external_attr=0o644<<16;z.writestr(info,f.read_bytes())
    print('Built public Skill package:',out)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--out',default=str(ROOT/'dist/hr-attendance-skill.zip'))
    build(p.parse_args().out)
