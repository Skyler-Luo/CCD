"""Publish completed files in the target directory with rollback on a partial failure."""

import os
import shutil
import uuid


def publish(pairs):
    backups = {}
    written = []
    try:
        for src, target in pairs:
            if not src.is_file() or not src.stat().st_size:
                raise ValueError("生成的文件无效：" + src.name)
            if target.exists():
                if not target.is_file():
                    raise ValueError("输出路径不是普通文件：" + str(target))
                backup = target.with_name(".ccd-backup-" + uuid.uuid4().hex + target.suffix)
                backups[target] = backup
                shutil.copy2(target, backup)
        for src, target in pairs:
            os.replace(src, target)
            written.append(target)
    except BaseException as cause:
        failed = []
        for target in reversed(written):
            backup = backups.pop(target, None)
            try:
                if backup:
                    os.replace(backup, target)
                else:
                    target.unlink(missing_ok=True)
            except OSError:
                failed.append(str(backup or target))
        if failed:
            raise RuntimeError("部分文件无法回滚，请检查：" + "、".join(failed)) from cause
        raise
    finally:
        for path in backups.values():
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
