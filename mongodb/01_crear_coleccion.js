// =====================================================================
// DataShield 360 - Componente NoSQL (MongoDB)
// Archivo 01: crea la base "andina_nosql" y la coleccion "comentarios_clientes"
// Como ejecutar:  mongosh --file mongodb/01_crear_coleccion.js
// Que guarda: opiniones de los clientes despues de cada entrega.
// Son datos NO estructurados: cada comentario puede traer campos distintos
// (fotos, reclamo, respuesta de la empresa), por eso no encajan bien en SQL.
// =====================================================================

db = db.getSiblingDB('andina_nosql');            // se ubica en la base (si no existe, MongoDB la crea)
db.comentarios_clientes.drop();                  // borra la coleccion anterior para empezar limpio

// Se crea la coleccion con una regla minima de calidad (validador JSON Schema):
// solo exige los campos basicos; el resto del documento es libre.
db.createCollection('comentarios_clientes', {
  validator: {
    $jsonSchema: {
      bsonType: 'object',
      required: ['cliente_id', 'sede', 'fecha', 'calificacion', 'comentario'],
      properties: {
        cliente_id:   { bsonType: 'int', description: 'mismo ClienteID de SQL Server' },
        calificacion: { bsonType: 'int', minimum: 1, maximum: 5, description: 'estrellas de 1 a 5' },
        comentario:   { bsonType: 'string', description: 'texto libre del cliente' }
      }
    }
  }
});

// Listas de apoyo para armar los documentos de ejemplo
const sedes = [
  { sede: 'ALMACEN LIMA NORTE', region: 'LIMA' },
  { sede: 'ALMACEN LIMA SUR', region: 'LIMA' },
  { sede: 'ALMACEN AREQUIPA CENTRO', region: 'AREQUIPA' },
  { sede: 'ALMACEN CAYMA', region: 'AREQUIPA' },
  { sede: 'ALMACEN TRUJILLO CENTRO', region: 'TRUJILLO' },
  { sede: 'ALMACEN LA ESPERANZA', region: 'TRUJILLO' }
];
const canales = ['WHATSAPP', 'LLAMADA', 'WEB', 'VENDEDOR'];
const textos = {                                  // un texto tipico por cada calificacion
  1: 'El pedido llego muy tarde y con cajas golpeadas',
  2: 'Faltaron productos en la entrega, tuve que reclamar',
  3: 'La entrega fue normal, pero el repartidor no aviso su llegada',
  4: 'Buen servicio, llego a tiempo y completo',
  5: 'Excelente atencion, el pedido llego antes de lo previsto'
};
const etiquetas = {
  1: ['demora', 'producto_danado'], 2: ['pedido_incompleto'], 3: ['comunicacion'],
  4: ['puntual'], 5: ['puntual', 'buena_atencion']
};

// Patron de calificaciones de cada sede (10 valores que se repiten).
// Las sedes de Trujillo reciben peores notas a proposito: simula un problema real de reparto.
const patron = [
  [5, 4, 4, 5, 3, 4, 5, 2, 4, 5],   // Lima Norte
  [4, 4, 3, 5, 4, 2, 4, 5, 3, 4],   // Lima Sur
  [5, 5, 4, 4, 5, 3, 4, 5, 4, 4],   // Arequipa Centro
  [4, 3, 4, 5, 4, 4, 3, 5, 4, 2],   // Cayma
  [3, 2, 4, 3, 1, 4, 3, 2, 4, 3],   // Trujillo Centro
  [2, 3, 1, 3, 2, 4, 2, 3, 1, 3]    // La Esperanza
];

// Se generan 600 comentarios con formulas fijas (sin azar): siempre salen los mismos datos
const docs = [];
for (let i = 1; i <= 600; i++) {
  const s = sedes[i % 6];                                   // reparte los comentarios en las 6 sedes
  const nota = patron[i % 6][Math.floor(i / 6) % 10];       // calificacion entre 1 y 5 segun la sede
  const d = {
    cliente_id: NumberInt(1 + ((i * 37) % 5000)),           // cliente existente en SQL Server (1..5000)
    venta_id: NumberInt(1 + ((i * 331) % 200000)),          // venta existente en SQL Server
    sede: s.sede,
    region: s.region,
    fecha: new Date(Date.UTC(2025, i % 12, 1 + (i % 28))),  // fechas repartidas en 2025
    canal: canales[i % 4],
    calificacion: NumberInt(nota),
    comentario: textos[nota],
    etiquetas: etiquetas[nota]                              // arreglo: varias etiquetas por comentario
  };
  // Campos opcionales: solo algunos documentos los tienen (esto es lo flexible de NoSQL)
  if (nota <= 2) {
    d.reclamo = { tipo: nota === 1 ? 'DEMORA' : 'FALTANTE', minutos_retraso: NumberInt(30 + (i % 90)), resuelto: false };
  }
  if (i % 10 === 0) {
    d.fotos = ['foto_' + i + '_1.jpg', 'foto_' + i + '_2.jpg'];
  }
  docs.push(d);
}

const r = db.comentarios_clientes.insertMany(docs);       // CREATE masivo
print('Documentos insertados: ' + Object.keys(r.insertedIds).length);

// Indices: aceleran las busquedas mas frecuentes (por cliente y por sede + fecha)
db.comentarios_clientes.createIndex({ cliente_id: 1 });
db.comentarios_clientes.createIndex({ sede: 1, fecha: -1 });
print('Indices creados: ' + db.comentarios_clientes.getIndexes().length);
