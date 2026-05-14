using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
//using Teigha.DatabaseServices;
//using Teigha.Runtime;
using System.IO;

namespace OHLD.Model.Structure
{
    //public class CadHealper
    //{


    //    ///使用 ODA / Teigha.NET 需要获得相应的商业授权。
    //    public void ReplaceTextInDwg(string dwgFilePath, string oldText, string newText)
    //    {
    //        using (new Services())
    //        {
    //            using (Database db = new Database(false, true))
    //            {
    //                // 读取 DWG 文件
    //                db.ReadDwgFile(dwgFilePath, FileOpenMode.OpenForReadAndAllShare, false, null);

    //                using (Transaction tr = db.TransactionManager.StartTransaction())
    //                {
    //                    BlockTable bt = tr.GetObject(db.BlockTableId, OpenMode.ForRead) as BlockTable;
    //                    BlockTableRecord btr = tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead) as BlockTableRecord;

    //                    foreach (ObjectId id in btr)
    //                    {
    //                        Entity ent = tr.GetObject(id, OpenMode.ForWrite) as Entity;
    //                        if (ent != null)
    //                        {
    //                            if (ent is DBText text)
    //                            {
    //                                if (text.TextString.Contains(oldText))
    //                                {
    //                                    text.TextString = text.TextString.Replace(oldText, newText);
    //                                }
    //                            }
    //                            else if (ent is MText mtext)
    //                            {
    //                                if (mtext.Contents.Contains(oldText))
    //                                {
    //                                    mtext.Contents = mtext.Contents.Replace(oldText, newText);
    //                                }
    //                            }
    //                        }
    //                    }

    //                    tr.Commit();
    //                }

    //                // 保存修改后的文件
    //                string newFilePath = Path.Combine(Path.GetDirectoryName(dwgFilePath),
    //                    Path.GetFileNameWithoutExtension(dwgFilePath) + "_modified.dwg");
    //                db.SaveAs(newFilePath, DwgVersion.Current);
    //            }
    //        }
    //    }



    //}
}
