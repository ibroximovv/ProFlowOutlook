using System;
using System.IO;
using System.IO.Compression;

namespace ProFlowOutlook.Deployment
{
    // Papkani xavfsiz almashtirish:
    //   Prepare : zip -> X.new          (X ga tegilmaydi)
    //   Apply   : X -> X.old, X.new -> X
    //   Commit  : X.old o'chiriladi     yoki   Rollback : X.old -> X
    internal class FolderSwap
    {
        private readonly string _target;
        private readonly string _new;
        private readonly string _old;
        private bool _applied;

        // Ochilgan, lekin hali joyiga qo'yilmagan nusxa.
        public string NewDir => _new;

        public FolderSwap(string targetDir)
        {
            _target = targetDir;
            _new = targetDir + ".new";
            _old = targetDir + ".old";
        }

        public void Prepare(string zipPath)
        {
            // Oldingi urinish almashtirish o'rtasida uzilgan bo'lsa (masalan tok o'chgan),
            // .old yagona ishlaydigan nusxa: uni o'chirmaymiz, joyiga qaytaramiz.
            if (!Directory.Exists(_target) && Directory.Exists(_old))
                Directory.Move(_old, _target);

            DeleteIfExists(_new);
            DeleteIfExists(_old);
            ZipFile.ExtractToDirectory(zipPath, _new);
        }

        public void Apply()
        {
            bool hadOld = Directory.Exists(_target);
            if (hadOld)
                Directory.Move(_target, _old);

            try
            {
                Directory.Move(_new, _target);
                _applied = true;
            }
            catch
            {
                if (hadOld)
                    Directory.Move(_old, _target);
                throw;
            }
        }
        public void Rollback()
        {
            DeleteIfExists(_new);
            if (!_applied)
                return;

            DeleteIfExists(_target);
            if (Directory.Exists(_old))
                Directory.Move(_old, _target);
            _applied = false;
        }

        // Uninstall uchun: X -> X.old. Biror fayl band bo'lsa, nom o'zgarmaydi va hech narsa buzilmaydi.
        // Keyin Commit() X.old ni o'chiradi.
        public void MoveAway()
        {
            DeleteIfExists(_new);
            if (Directory.Exists(_target))
            {
                DeleteIfExists(_old);
                Directory.Move(_target, _old);
            }
        }

        // Commit o'chira olmagan qoldiq bormi.
        public bool HasLeftover => Directory.Exists(_old);

        // .old o'chmasa ham o'rnatish bajarilgan: qoldiqni keyingi Prepare tozalaydi.
        public void Commit()
        {
            try { DeleteIfExists(_old); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private static void DeleteIfExists(string dir)
        {
            if (Directory.Exists(dir))
                Directory.Delete(dir, recursive: true);
        }
    }
}
