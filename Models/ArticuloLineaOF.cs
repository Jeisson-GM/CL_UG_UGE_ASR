using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Models
{
    public class ArticuloLineaOF
    {
        public string Articulo { get; set; }
        public decimal CntRequerida { get; set; }
        public string Almacen { get; set; }
        public string Lote { get; set; }
        public DateTime FechaVencimiento { get; set; }
        public decimal CntLote { get; set; }
        public decimal PrnctPureza { get; set; }
        public decimal CntLotePureza { get; set; }
        public decimal CntCalculada { get; set; }
        public decimal CntPendiente { get; set; }

    }
}
