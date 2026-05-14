using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OHLD.Model;
using OHLD.Model.Structure;
using OHLD.Common;

namespace OHLD
{
    public class ConfigHelp
    {
        private ProjInform _ProInf;
        private AntiVibrationHammer _AVHammer;
        private InsulatorAndStr _InsStr;
        private Opgw _OPGW;
        private Weather _WEATH;
        private DisTens _DiscTens;
        private IceTens _IceTens;

        public ProjInform ProInf
        {
            get { return _ProInf; }
            set
            {
                _ProInf = value;
                string SQL = "UPDATE form_projinform SET " +
                    "ProjName = '" + value.ProjName + "'," +
                    "ProjNum = '" + value.ProjNum + "', " +
                    "ProjVoltage = '" + value.ProjVoltage + "', " +
                    "ProjCircuit = '" + value.ProjCircuit + "', " +
                    "ProjPhase = '" + value.ProjPhase + "', " +
                    "ProjWire = '" + value.ProjWire + "', " +
                    "ProjGroundwire = '" + value.ProjGroundwire + "', " +
                    "ProjOpgw = '" + value.ProjOpgw + "', " +
                    "ProjWiremargin = '" + value.ProjWiremargin + "', " +
                    "ProjTx = '" + value.ProjTx + "', " +
                    "ProjSpacer = '" + value.ProjSpacer + "', " +
                    "ProjPage = '" + value.ProjPage + "', " +
                    "ProjStrmargin = '" + value.ProjStrmargin + "', " +
                    "ProjAbstract = '" + value.ProjAbstract + "', " +
                    " WHERE ID = 2";
                Global.dbProject.UpdateCmd(SQL, null);//载入工程数据中的金具串重裕度到本地数据库);
            }
        }

        public AntiVibrationHammer AVHammer
        {
            get { return _AVHammer; }
            set { _AVHammer = value;
                string SQL = "UPDATE form_anti_vibration_hammer SET " +
                    "WireSpan01 = '" + value.WireSpan01 + "'," +
                    "WireSpan02 = '" + value.WireSpan02 + "', " +
                    "WireSpan03 = '" + value.WireSpan03 + "', " +
                    "WireSpan04 = '" + value.WireSpan04 + "', " +
                    "WireSpan05 = '" + value.WireSpan05 + "', " +
                    "BWireSpan01 = '" + value.BWireSpan01 + "', " +
                    "BWireSpan02 = '" + value.BWireSpan02 + "', " +
                    "BWireSpan03 = '" + value.BWireSpan03 + "', " +
                    "BWireSpan04 = '" + value.BWireSpan04 + "', " +
                    "BWireSpan05 = '" + value.BWireSpan05 + "', " +
                    "OWireSpan01 = '" + value.OWireSpan01 + "', " +
                    "OWireSpan02 = '" + value.OWireSpan02 + "', " +
                    "OWireSpan03 = '" + value.OWireSpan03 + "', " +
                    "OWireSpan04 = '" + value.OWireSpan04 + "', " +
                    "OWireSpan05 = '" + value.OWireSpan05 + "', " +
                    "SpacerAvgSpan ='" + value.SpacerAvgSpan + "', " +
                    " WHERE ID = 2";
                Global.dbProject.UpdateCmd(SQL, null);//载入工程数据中的金具串重裕度到本地数据库);
            } 
        }

        public InsulatorAndStr InsStr
        {
            get { return _InsStr; }
            set
            {
                _InsStr = value;
                string SQL = "UPDATE form_insulator_and_str SET " +
                    "InsNzMaterial = '" + value.InsNzMaterial + "'," +
                    "InsNzType = '" + value.InsNzType + "', " +
                    "InsNzNum = '" + value.InsNzNum + "', " +
                    "InsXcMaterial = '" + value.InsXcMaterial + "', " +
                    "InsXcType = '" + value.InsXcType + "', " +
                    "InsXcNum = '" + value.InsXcNum + "', " +
                    "InsTxMaterial = '" + value.InsTxMaterial + "', " +
                    "InsTxType = '" + value.InsTxType + "', " +
                    "InsTxNum = '" + value.InsTxNum + "', " +
                    "TxYesno01 = '" + value.TxYesno01 + "', " +
                    "TxType01 = '" + value.TxType01 + "', " +
                    "TxNum01 = '" + value.TxNum01 + "', " +
                    "TxYesno02 = '" + value.TxYesno02 + "', " +
                    "TxType02 = '" + value.TxType02 + "', " +
                    "TxNum02 = '" + value.TxNum02 + "', " +
                    " WHERE ID = 2";
                Global.dbProject.UpdateCmd(SQL, null);//载入工程数据中的金具串重裕度到本地数据库);
            }
        }

        public Opgw OPGW
        {
            get { return _OPGW; }
            set
            {
                _OPGW = value;
                string SQL = "UPDATE form_opgw SET " +
                    "OpgwStrainsection = '" + value.OpgwStrainsection + "'," +                    
                    "OpgwGroundarm = '" + value.OpgwGroundarm + "', " +
                    "OpgwClamp = '" + value.OpgwClamp + "', " +
                    "OpgwMargin = '" + value.OpgwMargin + "', " +
                    "OpgwName = '" + value.OpgwName + "', " +
                    " WHERE ID = 2";
                Global.dbProject.UpdateCmd(SQL, null);//载入工程数据中的金具串重裕度到本地数据库);
            }
        }
        public Weather WEATH
        {
            get { return _WEATH; }
            set
            {
                _WEATH = value;
                string SQL = "UPDATE form_weather SET " +
                    "WeatherName = '" + value.WeatherName + "'," +
                    "Grh = '" + value.Grh + "', " +
                    "Hjz = '" + value.Hjz + "', " +
                    "Wire = '" + value.Wire + "', " +
                    " WHERE ID = 2";
                Global.dbProject.UpdateCmd(SQL, null);//载入工程数据中的金具串重裕度到本地数据库);
            }
        }



        public IceTens IceTens
        {
            get { return _IceTens; }
            set
            {

            }
        }

        public ConfigHelp()
        {
            _ProInf = Global.dbProject.GetDataTable("SELECT * FROM form_projinform WHERE ID = 2", null).ToSingleModel<ProjInform>();
            _AVHammer =Global.dbProject.GetDataTable("SELECT * FROM form_anti_vibration_hammer WHERE ID = 2", null).ToSingleModel<AntiVibrationHammer>();
            _InsStr = Global.dbProject.GetDataTable("SELECT * FROM form_insulator_and_str WHERE ID = 2", null).ToSingleModel<InsulatorAndStr>();
            _OPGW = Global.dbProject.GetDataTable("SELECT * FROM form_opgw WHERE ID = 2", null).ToSingleModel<Opgw>();
            _WEATH = Global.dbProject.GetDataTable("SELECT * FROM form_weather WHERE ID = 2", null).ToSingleModel<Weather>();

        }






    }
}
