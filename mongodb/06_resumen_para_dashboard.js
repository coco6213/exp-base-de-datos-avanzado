// =====================================================================
// DataShield 360 - Componente NoSQL (MongoDB)
// Archivo 06: resume la satisfaccion de clientes por sede y la imprime en CSV
// para que Power BI la muestre junto a las ventas.
// Como ejecutar:  mongosh --quiet --file mongodb/06_resumen_para_dashboard.js > resultados/mongodb/satisfaccion_por_sede.csv
// =====================================================================

db = db.getSiblingDB('andina_nosql');
print('Sede;Region;Comentarios;CalificacionPromedio;Reclamos;PctReclamos');   // encabezado del CSV
db.comentarios_clientes.aggregate([
  { $group: {
      _id: { sede: '$sede', region: '$region' },                              // agrupa por sede
      comentarios: { $sum: 1 },                                               // cuantos comentarios
      promedio: { $avg: '$calificacion' },                                    // estrellas promedio
      reclamos: { $sum: { $cond: [{ $ifNull: ['$reclamo', false] }, 1, 0] } } // cuantos traen reclamo
  } },
  { $sort: { promedio: 1 } }                                                  // peor sede primero
]).forEach(d => {
  const pct = (100 * d.reclamos / d.comentarios).toFixed(1);
  print([d._id.sede, d._id.region, d.comentarios, d.promedio.toFixed(2), d.reclamos, pct].join(';'));
});

