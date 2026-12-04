// =====================================================================
// DataShield 360 - MongoDB | Archivo 04: U = UPDATE (actualizar)
// Ejecutar: mongosh --file mongodb/04_update.js
// Atencion al cliente resuelve el reclamo y agrega su respuesta.
// =====================================================================
db = db.getSiblingDB('andina_nosql');
const col = db.comentarios_clientes;

const r = col.updateOne(
  { cliente_id: 30, venta_id: 200001 },                 // que documento cambiar
  { $set: { 'reclamo.resuelto': true,                   // cambia un campo dentro del subdocumento
            respuesta: {                                // agrega un campo nuevo (no existia: esquema flexible)
              texto: 'Se envio la caja faltante sin costo',
              area: 'ATENCION AL CLIENTE',
              fecha: new Date() } } }
);

print('UPDATE OK -> encontrados: ' + r.matchedCount + ' | modificados: ' + r.modifiedCount);
printjson(col.findOne({ cliente_id: 30, venta_id: 200001 }, { _id: 0, reclamo: 1, respuesta: 1 }));
