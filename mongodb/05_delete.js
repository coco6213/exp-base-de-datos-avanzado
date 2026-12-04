// =====================================================================
// DataShield 360 - MongoDB | Archivo 05: D = DELETE (eliminar)
// Ejecutar: mongosh --file mongodb/05_delete.js
// Politica de retencion: se borra el comentario de prueba (en produccion se
// borrarian los comentarios con mas de 2 anios, segun la Ley 29733).
// =====================================================================
db = db.getSiblingDB('andina_nosql');
const col = db.comentarios_clientes;

print('Antes : ' + col.countDocuments() + ' comentarios');
const r = col.deleteOne({ cliente_id: 30, venta_id: 200001 });   // borra solo ese documento
print('DELETE OK -> eliminados: ' + r.deletedCount);
print('Despues: ' + col.countDocuments() + ' comentarios');
print('Existe todavia? ' + (col.findOne({ cliente_id: 30, venta_id: 200001 }) !== null));
