// =====================================================================
// DataShield 360 - MongoDB | Archivo 02: C = CREATE (insertar)
// Ejecutar: mongosh --file mongodb/02_create.js
// Registra el reclamo que un cliente envia por WhatsApp despues de su entrega.
// =====================================================================
db = db.getSiblingDB('andina_nosql');                  // base del componente NoSQL
const col = db.comentarios_clientes;                    // coleccion de comentarios

col.deleteMany({ venta_id: 200001 });                   // limpia una demo anterior (la prueba se puede repetir)

const r = col.insertOne({                               // inserta UN documento nuevo
  cliente_id: NumberInt(30),                            // mismo ClienteID que en SQL Server
  venta_id: NumberInt(200001),                          // venta registrada con usp_RegistrarVenta
  sede: 'ALMACEN LIMA NORTE',
  region: 'LIMA',
  fecha: new Date(),                                    // fecha y hora del comentario
  canal: 'WHATSAPP',
  calificacion: NumberInt(2),                           // 2 de 5 estrellas
  comentario: 'Llego sin una caja de leche, pido que la repongan',
  etiquetas: ['pedido_incompleto'],                     // arreglo de etiquetas
  reclamo: { tipo: 'FALTANTE', resuelto: false }        // subdocumento: solo existe si hay reclamo
});

print('CREATE OK -> _id del nuevo documento: ' + r.insertedId);
print('Total de comentarios en la coleccion: ' + col.countDocuments());
