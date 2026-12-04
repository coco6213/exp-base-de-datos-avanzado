// =====================================================================
// DataShield 360 - MongoDB | Archivo 03: R = READ (consultar)
// Ejecutar: mongosh --file mongodb/03_read.js
// =====================================================================
db = db.getSiblingDB('andina_nosql');
const col = db.comentarios_clientes;

// 1) Buscar el comentario recien creado (filtro + proyeccion de campos)
print('--- Comentario del cliente 30 sobre la venta 200001 ---');
printjson(col.findOne({ cliente_id: 30, venta_id: 200001 },
                      { _id: 0, sede: 1, canal: 1, calificacion: 1, comentario: 1, reclamo: 1 }));

// 2) Agregacion: calificacion promedio y % de reclamos por sede (de peor a mejor)
print('--- Satisfaccion por sede ---');
col.aggregate([
  { $group: { _id: '$sede',                                         // agrupa por sede
              promedio: { $avg: '$calificacion' },                  // estrellas promedio
              comentarios: { $sum: 1 },                             // total de comentarios
              reclamos: { $sum: { $cond: [{ $ifNull: ['$reclamo', false] }, 1, 0] } } } },
  { $project: { _id: 0, sede: '$_id', promedio: { $round: ['$promedio', 2] }, comentarios: 1, reclamos: 1 } },
  { $sort: { promedio: 1 } }                                        // peor sede primero
]).forEach(d => print(d.sede.padEnd(26) + ' promedio ' + d.promedio + ' | reclamos ' + d.reclamos + ' de ' + d.comentarios));
