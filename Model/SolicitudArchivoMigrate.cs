using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Migracion.Model
{
    internal class SolicitudArchivoMigrate
    {
        public string SolicitudId { get; set; }
        public Guid ContraparteContractualID { get; set; }
        public string ArchivoURL { get; set; }
    }
}
 
