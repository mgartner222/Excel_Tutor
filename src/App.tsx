/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import {
  BookOpen,
  CheckCircle2,
  HelpCircle,
  MessageSquare,
  Copy,
  ArrowRight,
  ArrowLeft,
  Home,
  RotateCcw,
  Sparkles,
  AlertCircle,
  Check,
  X,
  ChevronRight,
  Menu,
  FileSpreadsheet,
  Send,
  Trash2
} from 'lucide-react';

// --- DATA DEFINITION FOR 8 GRANULES ---
interface ActivityState {
  completed: boolean;
  userAnswer: string;
  feedback: string | null;
  isCorrect: boolean | null;
}

interface GranuleData {
  id: number;
  title: string;
  subtitle: string;
  objective: string;
  explanation: string;
  example: {
    title: string;
    description: string;
    copyData: string;
    copyLabel: string;
    tableHeaders?: string[];
    tableRows?: string[][];
    explanationTable?: { formula: string; result: string; desc: string }[];
  };
  guidedPractice: {
    title: string;
    instruction: string;
    setupData?: string;
    copyFormula?: string;
    copyData?: string;
    copyLabel?: string;
    fields: { id: string; label: string; placeholder: string; type: 'number' | 'text' }[];
    expectedKeys: string[];
    explanationAfter: string;
  };
  independentExercise: {
    title: string;
    question: string;
    options: { id: string; text: string }[];
    correctOptionId: string;
    explanation: string;
  };
}

const GRANULES: GranuleData[] = [
  {
    id: 1,
    title: "Formatos y Reglas Visuales",
    subtitle: "Formatos numéricos, moneda, porcentajes, fechas y formato condicional",
    objective: "Distinguir con precisión valor, fórmula, tipo y presentación en celdas de Excel, aplicando correctamente formatos de porcentaje y número.",
    explanation: `En Excel, la apariencia visual de una celda (su formato) es independiente de su valor interno real. Por ejemplo:
- Si una celda contiene el número 25 y se aplica el formato Porcentaje, Excel multiplica el valor por 100 y añade '%' (mostrando 2500 %), manteniendo el valor numérico interno 25.
- Para mostrar 25% correctamente a partir de un entero, debe ingresarse '25%' o ingresar '0,25' en formato General y luego aplicar Porcentaje.
- Las funciones ESTEXTO y ESNUMERO comprueban tipos de datos sin realizar conversiones automáticas implícitas.`,
    example: {
      title: "Ejemplo: Valores vs Presentación de Porcentajes",
      description: "Diferencia entre digitar 25 con formato Porcentaje frente a digitar 0,25 o 25%.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Celda\tValor Ingresado\tFormato\n" +
                  "A1\t25\tPorcentaje\n" +
                  "B1\t0,25\tGeneral\n" +
                  "C1\t=25%\tPorcentaje",
      explanationTable: [
        { formula: "A1 (25 + %)", result: "2500 %", desc: "El valor 25 se multiplica por 100 visualmente." },
        { formula: "B1 (0,25)", result: "25 % (al aplicar %)", desc: "Representación exacta de una cuarta parte." },
        { formula: "C1 (=25%)", result: "25 %", desc: "Ingreso directo del porcentaje." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Cálculo con Porcentajes",
      instruction: "En la celda A1 escribe 25 y aplica Porcentaje (observa el resultado), luego corrige escribiendo 25%. En B1 escribe la fórmula =A1 con formato General, y en C1 escribe =200*A1 con formato General.",
      copyLabel: "Copiar instrucciones para práctica A1",
      copyFormula: "=200*A1",
      fields: [
        { id: 'c1_res', label: 'Resultado numérico esperado en C1:', placeholder: 'Escribe tu resultado', type: 'number' }
      ],
      expectedKeys: ['50'],
      explanationAfter: "Al operar 200 * A1 (donde A1 es 0,25 o equivalente a 25%), el resultado numérico exacto es 50."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Validación de Tipos",
      question: "La celda A1 contiene texto introducido mediante un apóstrofo inicial: '25%. ¿Qué fórmula comprueba directamente si A1 es numérico, sin convertirlo?",
      options: [
        { id: 'A', text: '=ESNUMERO(A1)' },
        { id: 'B', text: '=A1*1' },
        { id: 'C', text: 'Mirar si se alinea a la derecha' },
        { id: 'D', text: 'Aplicar formato Número' }
      ],
      correctOptionId: 'A',
      explanation: "Para texto precedido de apóstrofo, =ESNUMERO(A1) devuelve FALSO porque sigue almacenado como texto, mientras que operaciones aritméticas (*1) fuerzan conversión implícita."
    }
  },
  {
    id: 2,
    title: "Operaciones y Referencias",
    subtitle: "Fórmulas aritméticas, referencias relativas, absolutas y mixtas",
    objective: "Dominar el uso de operadores aritméticos, paréntesis y el comportamiento de referencias relativas (B2), absolutas ($B$2) y mixtas al copiar fórmulas.",
    explanation: `Las referencias en Excel determinan cómo se actualizan las fórmulas al copiarlas:
- Referencia relativa (B5): Cambia según la posición relativa del destino.
- Referencia absoluta ($B$2): Fija permanentemente la columna y la fila.
- Referencias mixtas (B$2 o $B2): Fijan únicamente la fila o únicamente la columna.`,
    example: {
      title: "Ejemplo: Tabla de Subtotales y Descuento Fijo",
      description: "Cálculo de descuento fijo ubicado en B2 aplicado a varios productos.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Parámetro\tValor\n" +
                  "Descuento fijo\t15%\n" +
                  "\t\n" +
                  "Producto\tSubtotal\n" +
                  "Libro\t20000\n" +
                  "Morral\t40000\n" +
                  "Lámpara\t60000",
      explanationTable: [
        { formula: "=B5*$B$2", result: "3000", desc: "Descuento para Libro (20000 * 15%)." },
        { formula: "=B6*$B$2", result: "6000", desc: "Descuento para Morral (40000 * 15%)." },
        { formula: "=B7*$B$2", result: "9000", desc: "Descuento para Lámpara (60000 * 15%)." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Aplicación de Referencia Absoluta",
      instruction: "Dada la tabla anterior con Descuento en $B$2 (15%) y subtotales en B5=20000, B6=40000 y B7=60000. Escribe la fórmula =B5*$B$2 en C5 y cópiala hasta C7.",
      copyLabel: "Copiar bloque de subtotales",
      copyFormula: "=B5*$B$2",
      fields: [
        { id: 'c7_desc', label: 'Descuento numérico calculado en C7 (para Lámpara):', placeholder: 'Escribe el valor', type: 'number' }
      ],
      expectedKeys: ['9000'],
      explanationAfter: "En C7 la fórmula evaluada es 60000 * 0,15 = 9000."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Error por Referencia Relativa",
      question: "Una persona escribe =B5*B2 en C5 (olvidando fijar B2) y copia a C6. ¿Qué fórmula queda en C6 y cómo debe corregirse C5?",
      options: [
        { id: 'A', text: 'C6 queda =B6*B3; corregir C5 con =B5*$B$2.' },
        { id: 'B', text: 'C6 queda =B6*B2 porque Excel fija automáticamente los porcentajes.' },
        { id: 'C', text: 'C6 queda =$B$5*$B$2 porque copiar convierte todo a absoluto.' },
        { id: 'D', text: 'C6 queda =B5*B3; corregir C5 con =B5*15.' }
      ],
      correctOptionId: 'A',
      explanation: "Al no usar referencias absolutas, B2 se desplaza a B3 en la fila siguiente, arruinando el cálculo. Debe fijarse como $B$2."
    }
  },
  {
    id: 3,
    title: "Funciones Estadísticas",
    subtitle: "PROMEDIO, MEDIANA, MIN, MAX, CONTAR y CONTARA",
    objective: "Calcular e interpretar medidas de tendencia central y recuento sobre conjuntos de datos en Excel.",
    explanation: `Las funciones estadísticas permiten resumir información:
- PROMEDIO: Suma los valores y divide entre la cantidad de números.
- MEDIANA: Valor central que divide el conjunto ordenado en dos mitades iguales.
- MIN / MAX: Valor menor y mayor del rango.
- CONTAR: Cuenta cuántas celdas contienen números.
- CONTARA: Cuenta cuántas celdas no están vacías (incluyendo texto).`,
    example: {
      title: "Ejemplo: Análisis de Puntajes",
      description: "Conjunto de puntajes: 10, 20, 20, 30, 70.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Puntajes\n10\n20\n20\n30\n70",
      explanationTable: [
        { formula: "=PROMEDIO(A2:A6)", result: "30", desc: "Suma 150 / 5 elementos." },
        { formula: "=MEDIANA(A2:A6)", result: "20", desc: "El valor central exacto de la lista ordenada." },
        { formula: "=MAX(A2:A6)-MIN(A2:A6)", result: "60", desc: "Rango de dispersión (70 - 10)." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Estadísticas Básicas",
      instruction: "Con el rango A2:A6 conteniendo {10, 20, 20, 30, 70}, calcula los 5 indicadores solicitados.",
      copyLabel: "Copiar puntajes para práctica",
      copyFormula: "=PROMEDIO(A2:A6)",
      fields: [
        { id: 'prom', label: 'PROMEDIO(A2:A6):', placeholder: 'Ej. 30', type: 'number' },
        { id: 'med', label: 'MEDIANA(A2:A6):', placeholder: 'Ej. 20', type: 'number' },
        { id: 'min', label: 'MIN(A2:A6):', placeholder: 'Ej. 10', type: 'number' },
        { id: 'max', label: 'MAX(A2:A6):', placeholder: 'Ej. 70', type: 'number' },
        { id: 'cnt', label: 'CONTAR(A2:A6):', placeholder: 'Ej. 5', type: 'number' }
      ],
      expectedKeys: ['30', '20', '10', '70', '5'],
      explanationAfter: "Se evaluaron correctamente las 5 funciones estadísticas sobre el rango numérico."
    },
    independentExercise: {
      title: "Ejercicio Independiente: CONTAR vs CONTARA",
      question: "Si agregamos el texto 'Pendiente' en la celda A7, ¿qué devuelven CONTAR(A2:A7) y CONTARA(A2:A7) respectivamente?",
      options: [
        { id: 'A', text: 'CONTAR=5 y CONTARA=6; el texto no es contado por CONTAR pero sí por CONTARA.' },
        { id: 'B', text: 'CONTAR=6 y CONTARA=5.' },
        { id: 'C', text: 'Ambas devuelven 6 porque Excel convierte textos en cero.' },
        { id: 'D', text: 'Ambas devuelven 5.' }
      ],
      correctOptionId: 'A',
      explanation: "CONTAR solo evalúa celdas con números (5), mientras CONTARA contabiliza cualquier celda no vacía (6)."
    }
  },
  {
    id: 4,
    title: "Funciones de Texto",
    subtitle: "ESPACIOS, LIMPIAR, IZQUIERDA, DERECHA, MAYUSC y operador &",
    objective: "Manipular cadenas de texto, limpiar espacios sobrantes y extraer subcadenas para estandarizar datos.",
    explanation: `Las funciones de texto permiten formatear y estructurar datos alfanuméricos:
- ESPACIOS: Elimina espacios dobles o sobrantes al inicio y final, dejando un solo espacio entre palabras.
- IZQUIERDA / DERECHA: Extraen caracteres desde los extremos de un texto.
- MAYUSC / MINUSC / NOMPROPIO: Ajustan mayúsculas y minúsculas.
- Operador &: Concatena fragmentos de texto.`,
    example: {
      title: "Ejemplo: Estandarización de Nombres y Códigos",
      description: "Limpieza de '  María   Gómez  ' y combinación con código EMP-2026-008.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Nombre\tCódigo\n  María   Gómez  \tEMP-2026-008",
      explanationTable: [
        { formula: "=ESPACIOS(A2)", result: "María Gómez", desc: "Elimina espacios excesivos." },
        { formula: "=MAYUSC(C2)", result: "MARÍA GÓMEZ", desc: "Convierte a mayúsculas." },
        { formula: "=IZQUIERDA(B2;3)", result: "EMP", desc: "Extrae los primeros 3 caracteres." },
        { formula: "=DERECHA(B2;3)", result: "008", desc: "Extrae los últimos 3 caracteres conservando ceros." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Extracción y Limpieza de Texto",
      instruction: "Dada la celda A2 con '  Ana   López  ' y B2 con 'EST-2026-015', calcula ESPACIOS(A2), IZQUIERDA(B2;3) y DERECHA(B2;3).",
      copyLabel: "Copiar datos base de práctica",
      copyData: "Nombre\tCódigo\n  Ana   López  \tEST-2026-015",
      fields: [
        { id: 'esp', label: 'ESPACIOS(A2):', placeholder: 'Texto limpio', type: 'text' },
        { id: 'izq', label: 'IZQUIERDA(B2;3):', placeholder: 'Prefijo', type: 'text' },
        { id: 'der', label: 'DERECHA(B2;3):', placeholder: 'Sufijo exacto', type: 'text' }
      ],
      expectedKeys: ['Ana López', 'EST', '015'],
      explanationAfter: "Se obtuvo el nombre limpio sin espacios excedentes y se preservaron los ceros iniciales del código ('015')."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Combinación de Funciones",
      question: "Si A2 contiene '  carlos   ruiz  ', ¿qué fórmula elimina los espacios sobrantes y convierte todo el nombre a mayúsculas?",
      options: [
        { id: 'A', text: '=MAYUSC(ESPACIOS(A2))' },
        { id: 'B', text: '=MINUSC(ESPACIOS(A2))' },
        { id: 'C', text: '=LIMPIAR(A2)' },
        { id: 'D', text: '=NOMPROPIO(A2)' }
      ],
      correctOptionId: 'A',
      explanation: "=MAYUSC(ESPACIOS(A2)) limpia los espacios interiores/exteriores y transforma el resultado en CARLOS RUIZ."
    }
  },
  {
    id: 5,
    title: "Funciones de Fecha y Hora",
    subtitle: "FECHA, AÑO, MES, DIA, HOY y AHORA",
    objective: "Comprender el almacenamiento interno de fechas y horas como números de serie y extraer sus componentes.",
    explanation: `En Excel:
- Las fechas son números enteros secuenciales (números de serie) contados desde el 1 de enero de 1900.
- Las horas son fracciones decimales del día (por ejemplo, 0,5 es mediodía).
- Las funciones AÑO, MES y DIA extraen partes de una fecha válida.
- HOY() y AHORA() devuelven la fecha y fecha/hora actuales del sistema.`,
    example: {
      title: "Ejemplo: Desglose de Fecha y Hora",
      description: "Fecha 27/11/2026 y hora 09:35:20.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Fecha\tHora\n=FECHA(2026;11;27)\t09:35:20",
      explanationTable: [
        { formula: "=AÑO(A2)", result: "2026", desc: "Extrae el año." },
        { formula: "=MES(A2)", result: "11", desc: "Extrae el mes." },
        { formula: "=DIA(A2)", result: "27", desc: "Extrae el día." },
        { formula: "=HORA(B2)", result: "9", desc: "Extrae la hora." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Componentes de Fecha",
      instruction: "Dada la celda A2 creada con =FECHA(2026;11;27), calcula AÑO(A2), MES(A2) y DIA(A2).",
      copyLabel: "Copiar fórmula para A2",
      copyFormula: "=FECHA(2026;11;27)",
      fields: [
        { id: 'ano', label: 'AÑO(A2):', placeholder: '2026', type: 'number' },
        { id: 'mes', label: 'MES(A2):', placeholder: '11', type: 'number' },
        { id: 'dia', label: 'DIA(A2):', placeholder: '27', type: 'number' }
      ],
      expectedKeys: ['2026', '11', '27'],
      explanationAfter: "Se desglosaron correctamente los componentes de la fecha de serie."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Fecha y Hora Dinámicas",
      question: "¿Qué pareja de funciones devuelve respectivamente la fecha actual y la fecha con hora actual de forma dinámica?",
      options: [
        { id: 'A', text: '=HOY() para fecha y =AHORA() para fecha y hora.' },
        { id: 'B', text: '=AHORA() para fecha y =HOY() para fecha y hora.' },
        { id: 'C', text: '=AÑO(HOY()) y =MINUTO(AHORA())' },
        { id: 'D', text: '=DIA(HOY()) y =HORA(AHORA())' }
      ],
      correctOptionId: 'A',
      explanation: "=HOY() entrega la fecha del sistema sin hora, y =AHORA() entrega fecha y hora actual."
    }
  },
  {
    id: 6,
    title: "Intervalos y Días Hábiles",
    subtitle: "DIAS, DIAS.LAB, DIA.LAB y formato de duración [h]:mm",
    objective: "Calcular intervalos de tiempo naturales y laborales descontando días no laborables.",
    explanation: `Funciones de intervalo:
- DIAS(fin; inicio): Diferencia natural entre dos fechas.
- DIAS.LAB(inicio; fin; [festivos]): Cuenta días hábiles (lunes a viernes) excluyendo fines de semana y festivos opcionales.
- DIA.LAB(inicio; dias; [festivos]): Calcula una fecha futura o pasada sumando o restando días hábiles.
- El formato personalizado [h]:mm permite acumular horas totales sin reiniciar el contador cada 24 horas.`,
    example: {
      title: "Ejemplo: Cálculo de Días Laborables",
      description: "Desde el lunes 04/01/2027 hasta el viernes 08/01/2027.",
      copyLabel: "Copiar datos base para Excel",
      copyData: "Inicio\tFin\tFestivo Excluido\n=FECHA(2027;1;4)\t=FECHA(2027;1;8)\t=FECHA(2027;1;6)",
      explanationTable: [
        { formula: "=DIAS(B2;A2)", result: "4", desc: "Días naturales de diferencia." },
        { formula: "=DIAS.LAB(A2;B2;C2)", result: "4", desc: "Días hábiles excluyendo el miércoles 6." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: DIAS.LAB con Exclusión",
      instruction: "En A2 tienes 2027-01-04 (lunes), en B2 tienes 2027-01-08 (viernes), y en E2 tienes 2027-01-06 (miércoles, día excluido ficticio). Calcula =DIAS.LAB(A2;B2;E2).",
      copyLabel: "Copiar matriz de práctica",
      copyData: "Inicio\tFin\t\t\tFestivo Excluido\n=FECHA(2027;1;4)\t=FECHA(2027;1;8)\t\t\t=FECHA(2027;1;6)",
      fields: [
        { id: 'dias_lab', label: 'Resultado de =DIAS.LAB(A2;B2;E2):', placeholder: 'Número de días hábiles', type: 'number' }
      ],
      expectedKeys: ['4'],
      explanationAfter: "Se contabilizan los días hábiles: lunes 4, martes 5, jueves 7 y viernes 8 (excluyendo el miércoles 6)."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Cálculo de Fecha Futura Hábil",
      question: "¿Qué fórmula calcula la fecha exacta después de 3 días hábiles desde A2 (lunes 4 de enero de 2027), considerando la exclusión del 6 de enero en E2?",
      options: [
        { id: 'A', text: '=DIA.LAB(A2;3;E2)' },
        { id: 'B', text: '=DIAS.LAB(A2;B2;E2)' },
        { id: 'C', text: '=A2+3' },
        { id: 'D', text: '=DIA.LAB(A2;3)' }
      ],
      correctOptionId: 'A',
      explanation: "=DIA.LAB(A2; 3; E2) avanza 3 días hábiles saltando el fin de semana y el festivo del 6 de enero, arrojando el 8 de enero de 2027."
    }
  },
  {
    id: 7,
    title: "Funciones de Búsqueda",
    subtitle: "BUSCARV, BUSCARH e INDICE con COINCIDIR",
    objective: "Buscar información en tablas verticales y horizontales utilizando referencias exactas y coordenadas relativas.",
    explanation: `Herramientas de búsqueda:
- BUSCARV(valor; matriz; col_index; FALSO): Busca un valor en la primera columna de una matriz y devuelve el dato de la columna indicada (FALSO = coincidencia exacta).
- BUSCARH: Realiza la búsqueda en la primera fila de la tabla.
- INDICE + COINCIDIR: La combinación más potente y flexible para buscar en cualquier dirección, donde COINCIDIR ubica la posición numérica e INDICE recupera el valor exacto.`,
    example: {
      title: "Ejemplo: Búsqueda Vertical (BUSCARV)",
      description: "Tabla de productos y precios.",
      copyLabel: "Copiar tabla vertical para Excel",
      copyData: "Código\tProducto\tPrecio\n" +
                  "P01\tCuaderno\t12000\n" +
                  "P02\tMorral\t40000\n" +
                  "P03\tLámpara\t60000",
      explanationTable: [
        { formula: '=BUSCARV("P01";$A$2:$C$4;3;FALSO)', result: "12000", desc: "Busca P01 y devuelve el precio de la columna 3." },
        { formula: '=BUSCARV("P02";$A$2:$C$4;2;FALSO)', result: "Morral", desc: "Devuelve el nombre del producto." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: BUSCARV Exacto",
      instruction: "Con la tabla anterior en A1:C4, escribes P02 en E2 y en F2 aplicas =BUSCARV(E2;$A$2:$C$4;3;FALSO).",
      copyLabel: "Copiar tabla vertical A1:C4",
      copyData: "Código\tProducto\tPrecio\n" +
                  "P01\tCuaderno\t12000\n" +
                  "P02\tMorral\t40000\n" +
                  "P03\tLámpara\t60000",
      fields: [
        { id: 'prec_p02', label: 'Precio encontrado para P02:', placeholder: 'Valor numérico', type: 'number' }
      ],
      expectedKeys: ['40000'],
      explanationAfter: "BUSCARV ubicó 'P02' en la segunda fila de la matriz y retornó 40000 de la tercera columna."
    },
    independentExercise: {
      title: "Ejercicio Independiente: INDICE y COINCIDIR",
      question: "¿Cuál es la fórmula correcta con INDICE y COINCIDIR para obtener el precio del código ubicado en E2, utilizando la columna de precios $C$2:$C$4 y de códigos $A$2:$A$4?",
      options: [
        { id: 'A', text: '=INDICE($C$2:$C$4;COINCIDIR(E2;$A$2:$A$4;0))' },
        { id: 'B', text: '=INDICE($B$2:$B$4;COINCIDIR(E2;$A$2;$A$4;0))' },
        { id: 'C', text: '=INDICE($A$2:$A$4;COINCIDIR(E2;$A$2:$A$4;0))' },
        { id: 'D', text: '=COINCIDIR(E2;$A$2:$A$4;0)' }
      ],
      correctOptionId: 'A',
      explanation: "COINCIDIR(E2; $A$2:$A$4; 0) encuentra la posición exacta de la fila, e INDICE extrae el valor correspondiente en la columna de precios."
    }
  },
  {
    id: 8,
    title: "Funciones Lógicas y Manejo de Errores",
    subtitle: "SI, Y, O, NO y SI.ERROR",
    objective: "Construir condiciones lógicas complejas y gestionar errores de fórmula profesionalmente.",
    explanation: `Funciones de control y lógica:
- SI(condición; si_verdadero; si_falso): Evalúa una prueba lógica y devuelve un resultado según se cumpla o no.
- Y / O / NO: Combinan múltiples criterios booleanos.
- SI.ERROR(fórmula; valor_si_error): Captura cualquier error de cálculo (#¡DIV/0!, #N/A, etc.) y muestra un mensaje o valor alternativo sin corregir la causa matemática subyacente.`,
    example: {
      title: "Ejemplo: Evaluación de Notas y Control de Errores",
      description: "Uso de SI y SI.ERROR.",
      copyLabel: "Copiar datos de ejemplo",
      copyData: "Nota\tResultado\n85\t=SI(A2>=80;\"Becado\";\"Normal\")\n120\t=SI.ERROR(120/0;\"Sin dato\")",
      explanationTable: [
        { formula: '=SI(85>=80;"Becado";"Normal")', result: "Becado", desc: "Condición verdadera." },
        { formula: '=SI.ERROR(50/0;"Sin datos")', result: "Sin datos", desc: "Captura la división por cero sin mostrar #¡DIV/0!." }
      ]
    },
    guidedPractice: {
      title: "Práctica Guiada: Función SI con Condición Y",
      instruction: "Con B2=78 (puntaje) y C2=85 (asistencia sobre 100). Regla: si puntaje >=60 Y asistencia >=80, devuelve 'Apto', de lo contrario 'Revisar'.",
      copyLabel: "Copiar datos de estudiantes",
      copyData: "Puntaje\tAsistencia\n78\t85",
      fields: [
        { id: 'res_si', label: 'Resultado textual de =SI(Y(B2>=60;C2>=80);"Apto";"Revisar"):', placeholder: 'Apto o Revisar', type: 'text' }
      ],
      expectedKeys: ['Apto'],
      explanationAfter: "Ambas condiciones se cumplen (78>=60 es Verdadero y 85>=80 es Verdadero), por lo que la función SI devuelve 'Apto'."
    },
    independentExercise: {
      title: "Ejercicio Independiente: Comportamiento de SI.ERROR",
      question: "Si F2=120 y G2=0, ¿qué muestra =SI.ERROR(F2/G2; 'Sin dato') y por qué?",
      options: [
        { id: 'A', text: 'Muestra “Sin dato” porque dividir entre cero genera un error; el mensaje evita mostrar #¡DIV/0! sin corregir el denominador.' },
        { id: 'B', text: 'Muestra 0 porque SI.ERROR convierte automáticamente cualquier divisor cero en uno.' },
        { id: 'C', text: 'Muestra 120 porque ignora el divisor cero.' },
        { id: 'D', text: 'Muestra #¡VALOR! porque texto y números no se pueden mezclar.' }
      ],
      correctOptionId: 'A',
      explanation: "SI.ERROR intercepta el error de división por cero y devuelve el texto alternativo especificado."
    }
  }
];

export default function App() {
  // Navigation state: 'home' | 'granule' | 'consulta'
  const [currentView, setCurrentView] = useState<'home' | 'granule' | 'consulta'>('home');
  const [selectedGranuleId, setSelectedGranuleId] = useState<number>(1);

  // Progress state: 16 activities mapped to stable IDs
  // g1_practica, g1_independiente ... g8_practica, g8_independiente
  const [progress, setProgress] = useState<Record<string, boolean>>({});

  // Guided practice local inputs state
  // key: `${granuleId}_guided_${fieldId}` -> string value
  const [guidedInputs, setGuidedInputs] = useState<Record<string, string>>({});
  const [guidedFeedback, setGuidedFeedback] = useState<Record<string, { success: boolean; msg: string }>>({});

  // Independent exercise selected option state
  // key: granuleId -> optionId
  const [independentAnswers, setIndependentAnswers] = useState<Record<number, string>>({});
  const [independentFeedback, setIndependentFeedback] = useState<Record<number, { success: boolean; msg: string }>>({});

  // AI Tutor Panel state
  const [isTutorOpen, setIsTutorOpen] = useState<boolean>(false);
  const [tutorScope, setTutorScope] = useState<{ mode: 'granule' | 'consulta'; granuleId?: number; granuleTitle?: string; activityId?: string }>({ mode: 'consulta' });
  const [chatHistories, setChatHistories] = useState<Record<string, { role: 'user' | 'model'; text: string }[]>>({
    consulta: [{ role: 'model', text: '¡Hola! Soy tu tutor IA de Excel Básico CUN. ¿En qué puedo ayudarte hoy con tus fórmulas, funciones o dudas de Excel?' }]
  });
  const [tutorInput, setTutorInput] = useState<string>('');
  const [isTutorSending, setIsTutorSending] = useState<boolean>(false);
  const [tutorError, setTutorError] = useState<string | null>(null);

  const chatEndRef = useRef<HTMLDivElement>(null);

  // Load progress from localStorage on mount
  useEffect(() => {
    try {
      const saved = localStorage.getItem('exceltutor_progress_cun');
      if (saved) {
        setProgress(JSON.parse(saved));
      }
    } catch (e) {
      console.error('Error loading progress:', e);
    }
  }, []);

  // Save progress to localStorage
  const saveProgressToStorage = (newProg: Record<string, boolean>) => {
    setProgress(newProg);
    try {
      localStorage.setItem('exceltutor_progress_cun', JSON.stringify(newProg));
    } catch (e) {
      console.error('Error saving progress:', e);
    }
  };

  // Helper to get total completed count (out of 16)
  const totalCompletedCount = Object.values(progress).filter(Boolean).length;

  // Copy to clipboard helper with success toast / feedback
  const [copyToast, setCopyToast] = useState<string | null>(null);
  const handleCopy = (textToCopy: string, label: string) => {
    navigator.clipboard.writeText(textToCopy).then(() => {
      setCopyToast(`¡${label} copiado al portapapeles! Pégalo en tu celda A1 de Excel.`);
      setTimeout(() => setCopyToast(null), 3500);
    }).catch(() => {
      setCopyToast('Error al copiar al portapapeles.');
      setTimeout(() => setCopyToast(null), 3500);
    });
  };

  // Check guided practice answer
  const handleCheckGuided = (granule: GranuleData) => {
    const actKey = `g${granule.id}_practica`;
    const expected = granule.guidedPractice.expectedKeys;
    const fields = granule.guidedPractice.fields;

    let allCorrect = true;
    fields.forEach((f, idx) => {
      const val = (guidedInputs[`${granule.id}_${f.id}`] || '').trim().toLowerCase();
      const exp = (expected[idx] || '').trim().toLowerCase();
      // Normalize comma vs dot for numbers if applicable
      const normVal = val.replace(',', '.');
      const normExp = exp.replace(',', '.');
      if (normVal !== normExp) {
        allCorrect = false;
      }
    });

    if (allCorrect) {
      setGuidedFeedback(prev => ({ ...prev, [granule.id]: { success: true, msg: '¡Excelente! Práctica guiada correcta.' } }));
      const newProg = { ...progress, [actKey]: true };
      saveProgressToStorage(newProg);
    } else {
      setGuidedFeedback(prev => ({ ...prev, [granule.id]: { success: false, msg: 'Revisa tus resultados. Hay diferencias con el valor esperado.' } }));
    }
  };

  // Check independent exercise answer
  const handleCheckIndependent = (granule: GranuleData) => {
    const actKey = `g${granule.id}_independiente`;
    const selectedOpt = independentAnswers[granule.id];
    const correctOpt = granule.independentExercise.correctOptionId;

    if (!selectedOpt) {
      setIndependentFeedback(prev => ({ ...prev, [granule.id]: { success: false, msg: 'Por favor selecciona una opción antes de comprobar.' } }));
      return;
    }

    if (selectedOpt === correctOpt) {
      setIndependentFeedback(prev => ({ ...prev, [granule.id]: { success: true, msg: '¡Respuesta correcta! Has superado el ejercicio independiente.' } }));
      const newProg = { ...progress, [actKey]: true };
      saveProgressToStorage(newProg);
    } else {
      setIndependentFeedback(prev => ({ ...prev, [granule.id]: { success: false, msg: 'Respuesta incorrecta. Consulta la explicación o pregunta al tutor.' } }));
    }
  };

  // Open Tutor with context draft or pre-filled message
  const openTutorWithContext = (mode: 'granule' | 'consulta', granuleId?: number, granuleTitle?: string, activityId?: string, initialDraft?: string) => {
    setTutorScope({ mode, granuleId, granuleTitle, activityId });
    setIsTutorOpen(true);
    if (initialDraft) {
      setTutorInput(initialDraft);
    }
  };

  // Get scope chat history key
  const getScopeKey = () => {
    if (tutorScope.mode === 'granule' && tutorScope.granuleId) {
      return `granule_${tutorScope.granuleId}`;
    }
    return 'consulta';
  };

  const currentScopeKey = getScopeKey();
  const currentHistory = chatHistories[currentScopeKey] || [
    { role: 'model', text: tutorScope.mode === 'granule' 
        ? `Hola, estoy listo para ayudarte con el Gránulo ${tutorScope.granuleId}: ${tutorScope.granuleTitle}. ¿Qué duda tienes?`
        : '¡Hola! Soy tu tutor IA de Excel Básico CUN. ¿En qué puedo ayudarte hoy con tus fórmulas o dudas de Excel?' 
    }
  ];

  // Send message to backend /api/tutor
  const handleSendTutorMessage = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (!tutorInput.trim() || isTutorSending) return;

    const userMsg = tutorInput.trim();
    setTutorInput('');
    setTutorError(null);

    const updatedHistory = [...currentHistory, { role: 'user' as const, text: userMsg }];
    setChatHistories(prev => ({ ...prev, [currentScopeKey]: updatedHistory }));
    setIsTutorSending(true);

    try {
      const res = await fetch('/api/tutor', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          message: userMsg,
          context: tutorScope,
          history: updatedHistory.slice(0, -1) // send preceding history
        })
      });

      const data = await res.json();

      if (!res.ok) {
        if (data.error === 'RESOURCE_EXHAUSTED' || res.status === 429) {
          setTutorError('Cuota diaria del tutor agotada o límite alcanzado en el proveedor de IA. Intente más tarde.');
        } else {
          setTutorError(data.message || 'Error en el servicio del tutor.');
        }
        setIsTutorSending(false);
        return;
      }

      const modelReply = data.reply || 'Sin respuesta del tutor.';
      setChatHistories(prev => ({
        ...prev,
        [currentScopeKey]: [...updatedHistory, { role: 'model' as const, text: modelReply }]
      }));
    } catch (err) {
      console.error('Tutor request error:', err);
      setTutorError('Error de red o conexión con el servidor del tutor.');
    } finally {
      setIsTutorSending(false);
    }
  };

  const handleResetScopeChat = () => {
    const initialText = tutorScope.mode === 'granule'
      ? `Conversación reiniciada para Gránulo ${tutorScope.granuleId}: ${tutorScope.granuleTitle}. ¿En qué te ayudo?`
      : 'Conversación de Consulta libre reiniciada. ¿Qué tema de Excel deseas revisar?';
    setChatHistories(prev => ({
      ...prev,
      [currentScopeKey]: [{ role: 'model', text: initialText }]
    }));
    setTutorError(null);
  };

  // Auto scroll chat
  useEffect(() => {
    if (chatEndRef.current) {
      chatEndRef.current.scrollIntoView({ behavior: 'smooth' });
    }
  }, [currentHistory, isTutorOpen]);

  const currentGranule = GRANULES.find(g => g.id === selectedGranuleId) || GRANULES[0];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans flex flex-col">
      {/* Toast notification for clipboard copy */}
      {copyToast && (
        <div className="fixed bottom-6 right-6 z-50 bg-emerald-600 text-white px-5 py-3 rounded-xl shadow-xl flex items-center gap-3 animate-fade-in">
          <CheckCircle2 className="w-5 h-5 flex-shrink-0" />
          <span className="text-sm font-medium">{copyToast}</span>
        </div>
      )}

      {/* HEADER */}
      <header className="bg-slate-900 text-white shadow-lg sticky top-0 z-30">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-20 flex items-center justify-between">
          <div className="flex items-center gap-4 cursor-pointer" onClick={() => setCurrentView('home')}>
            <div className="w-11 h-11 bg-emerald-500 rounded-xl flex items-center justify-center shadow-md">
              <FileSpreadsheet className="w-6 h-6 text-slate-950 font-bold" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-xl sm:text-2xl font-bold tracking-tight">ExcelTutor IA</h1>
                <span className="bg-emerald-500/20 text-emerald-400 text-xs px-2.5 py-0.5 rounded-full font-semibold border border-emerald-500/30">CUN</span>
              </div>
              <p className="text-xs text-slate-400">Tutor interactivo de Excel Básico con Inteligencia Artificial</p>
            </div>
          </div>

          <div className="flex items-center gap-3 sm:gap-4">
            {/* Progress Badge */}
            <div className="hidden sm:flex items-center gap-2 bg-slate-800/80 px-3.5 py-1.5 rounded-xl border border-slate-700">
              <div className="w-7 h-7 rounded-lg bg-emerald-500/10 text-emerald-400 flex items-center justify-center font-bold text-xs">
                {totalCompletedCount}/16
              </div>
              <div className="text-left">
                <div className="text-[10px] uppercase tracking-wider text-slate-400 font-semibold">Progreso CUN</div>
                <div className="text-xs font-bold text-slate-200">
                  {Math.round((totalCompletedCount / 16) * 100)}% Completado
                </div>
              </div>
            </div>

            {/* Nav Buttons */}
            <button
              onClick={() => setCurrentView('home')}
              className={`px-3.5 py-2 rounded-xl text-sm font-medium transition flex items-center gap-2 ${
                currentView === 'home' ? 'bg-emerald-600 text-white shadow-md' : 'text-slate-300 hover:bg-slate-800 hover:text-white'
              }`}
            >
              <Home className="w-4 h-4" />
              <span className="hidden md:inline">Inicio</span>
            </button>

            <button
              onClick={() => setCurrentView('consulta')}
              className={`px-3.5 py-2 rounded-xl text-sm font-medium transition flex items-center gap-2 ${
                currentView === 'consulta' ? 'bg-emerald-600 text-white shadow-md' : 'text-slate-300 hover:bg-slate-800 hover:text-white'
              }`}
            >
              <HelpCircle className="w-4 h-4" />
              <span className="hidden md:inline">Consulta Libre</span>
            </button>

            {/* Open Tutor Button */}
            <button
              onClick={() => openTutorWithContext(currentView === 'granule' ? 'granule' : 'consulta', currentGranule.id, currentGranule.title)}
              className="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-semibold px-4 py-2 rounded-xl text-sm shadow-md transition flex items-center gap-2"
            >
              <Sparkles className="w-4 h-4 fill-slate-950" />
              <span>Abrir Tutor IA</span>
            </button>
          </div>
        </div>
      </header>

      {/* MAIN CONTENT AREA */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-8">
        
        {/* --- VIEW 1: HOME --- */}
        {currentView === 'home' && (
          <div className="space-y-8 animate-fade-in">
            {/* Hero Banner */}
            <div className="bg-gradient-to-r from-slate-900 via-slate-800 to-slate-900 text-white rounded-3xl p-8 sm:p-10 shadow-xl border border-slate-800 relative overflow-hidden">
              <div className="absolute right-0 top-0 translate-x-12 -translate-y-12 w-80 h-80 bg-emerald-500/10 rounded-full blur-3xl pointer-events-none"></div>
              <div className="max-w-3xl relative z-10">
                <div className="inline-flex items-center gap-2 bg-emerald-500/20 text-emerald-300 px-3 py-1 rounded-full text-xs font-semibold mb-4 border border-emerald-500/30">
                  <FileSpreadsheet className="w-3.5 h-3.5" /> Asignatura: Excel Básico — CUN
                </div>
                <h2 className="text-3xl sm:text-4xl font-extrabold tracking-tight mb-4">
                  Domina Excel desde los fundamentos hasta funciones avanzadas
                </h2>
                <p className="text-slate-300 text-base sm:text-lg mb-6 leading-relaxed">
                  Recorre nuestra ruta estructurada de 8 gránulos formales con 16 actividades prácticas. Copia datos reales a tu propia hoja de Excel, pon a prueba tus fórmulas y consulta al tutor de IA integrado cuando lo necesites.
                </p>
                <div className="flex flex-wrap items-center gap-4">
                  <button
                    onClick={() => { setSelectedGranuleId(1); setCurrentView('granule'); }}
                    className="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-6 py-3 rounded-2xl shadow-lg transition flex items-center gap-2 text-base"
                  >
                    <span>Comenzar Ruta (Gránulo 1)</span>
                    <ArrowRight className="w-5 h-5" />
                  </button>
                  <button
                    onClick={() => setCurrentView('consulta')}
                    className="bg-slate-800 hover:bg-slate-700 text-slate-200 font-semibold px-6 py-3 rounded-2xl border border-slate-700 transition flex items-center gap-2 text-base"
                  >
                    <HelpCircle className="w-5 h-5 text-emerald-400" />
                    <span>Preguntar en Consulta Libre</span>
                  </button>
                </div>
              </div>
            </div>

            {/* Progress Overview Bar */}
            <div className="bg-white rounded-2xl p-6 shadow-sm border border-slate-200 flex flex-col sm:flex-row items-center justify-between gap-4">
              <div className="flex items-center gap-4">
                <div className="w-12 h-12 rounded-2xl bg-emerald-100 text-emerald-700 flex items-center justify-center font-bold text-lg">
                  {totalCompletedCount}/16
                </div>
                <div>
                  <h3 className="font-bold text-slate-900 text-lg">Progreso General del Curso</h3>
                  <p className="text-sm text-slate-600">Has superado {totalCompletedCount} de 16 actividades independientes y guiadas.</p>
                </div>
              </div>
              <div className="w-full sm:w-64 bg-slate-100 h-3.5 rounded-full overflow-hidden border border-slate-200">
                <div
                  className="bg-emerald-500 h-full transition-all duration-500 rounded-full"
                  style={{ width: `${(totalCompletedCount / 16) * 100}%` }}
                ></div>
              </div>
            </div>

            {/* 8 Granules Grid */}
            <div>
              <div className="flex items-center justify-between mb-6">
                <h3 className="text-xl font-bold text-slate-900">Ruta de los 8 Gránulos</h3>
                <span className="text-sm text-slate-500 font-medium">16 actividades locales en total</span>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                {GRANULES.map((granule) => {
                  const p1Key = `g${granule.id}_practica`;
                  const p2Key = `g${granule.id}_independiente`;
                  const c1 = progress[p1Key] ? 1 : 0;
                  const c2 = progress[p2Key] ? 1 : 0;
                  const granuleCompleted = c1 + c2;

                  return (
                    <div
                      key={granule.id}
                      onClick={() => { setSelectedGranuleId(granule.id); setCurrentView('granule'); }}
                      className="bg-white rounded-2xl p-6 shadow-sm hover:shadow-md border border-slate-200 hover:border-emerald-500 transition cursor-pointer flex flex-col justify-between group"
                    >
                      <div>
                        <div className="flex items-center justify-between mb-3">
                          <span className="text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-50 px-2.5 py-1 rounded-lg border border-emerald-200">
                            Gránulo {granule.id}
                          </span>
                          <div className="flex items-center gap-1.5 text-xs font-bold text-slate-600 bg-slate-100 px-2 py-1 rounded-lg">
                            <CheckCircle2 className={`w-3.5 h-3.5 ${granuleCompleted === 2 ? 'text-emerald-600' : 'text-slate-400'}`} />
                            <span>{granuleCompleted}/2 act.</span>
                          </div>
                        </div>

                        <h4 className="font-bold text-slate-900 text-base mb-2 group-hover:text-emerald-700 transition">
                          {granule.title}
                        </h4>
                        <p className="text-xs text-slate-600 line-clamp-2 mb-4 leading-relaxed">
                          {granule.subtitle}
                        </p>
                      </div>

                      <div className="pt-4 border-t border-slate-100 flex items-center justify-between">
                        <span className="text-xs font-semibold text-emerald-700 group-hover:underline flex items-center gap-1">
                          Estudiar gránulo <ChevronRight className="w-3.5 h-3.5" />
                        </span>
                        <div className="w-7 h-7 rounded-xl bg-slate-100 group-hover:bg-emerald-500 group-hover:text-white text-slate-700 flex items-center justify-center transition">
                          <ArrowRight className="w-3.5 h-3.5" />
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        )}

        {/* --- VIEW 2: GRANULE DETAIL --- */}
        {currentView === 'granule' && currentGranule && (
          <div className="space-y-8 animate-fade-in max-w-5xl mx-auto">
            {/* Top Navigation Bar inside Granule */}
            <div className="flex items-center justify-between bg-white px-6 py-4 rounded-2xl shadow-sm border border-slate-200">
              <button
                onClick={() => setCurrentView('home')}
                className="text-sm font-semibold text-slate-700 hover:text-emerald-700 flex items-center gap-2 transition"
              >
                <ArrowLeft className="w-4 h-4" />
                <span>Volver al Inicio</span>
              </button>

              <div className="flex items-center gap-3">
                <button
                  disabled={selectedGranuleId === 1}
                  onClick={() => setSelectedGranuleId(prev => Math.max(1, prev - 1))}
                  className="px-3 py-1.5 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-1"
                >
                  <ArrowLeft className="w-3.5 h-3.5" /> Anterior
                </button>
                <span className="text-xs font-bold text-slate-900 px-2">
                  Gránulo {selectedGranuleId} de 8
                </span>
                <button
                  disabled={selectedGranuleId === 8}
                  onClick={() => setSelectedGranuleId(prev => Math.min(8, prev + 1))}
                  className="px-3 py-1.5 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-1"
                >
                  Siguiente <ArrowRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

            {/* Granule Header */}
            <div className="bg-white rounded-3xl p-8 shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <span className="bg-emerald-50 text-emerald-700 font-bold text-xs px-3 py-1 rounded-full border border-emerald-200">
                  Gránulo {currentGranule.id} / 8
                </span>
                <button
                  onClick={() => openTutorWithContext('granule', currentGranule.id, currentGranule.title)}
                  className="text-xs font-semibold bg-slate-900 text-emerald-400 px-3.5 py-1.5 rounded-xl hover:bg-slate-800 transition flex items-center gap-1.5 shadow-sm"
                >
                  <Sparkles className="w-3.5 h-3.5" /> Consultar duda de este gránulo
                </button>
              </div>

              <h2 className="text-2xl sm:text-3xl font-extrabold text-slate-900 mb-2">
                {currentGranule.title}
              </h2>
              <p className="text-slate-600 text-base mb-6 font-medium">
                {currentGranule.subtitle}
              </p>

              {/* 1. Objetivo */}
              <div className="bg-slate-50 rounded-2xl p-5 border border-slate-200 mb-6">
                <h4 className="text-xs font-bold uppercase tracking-wider text-slate-600 mb-1 flex items-center gap-1.5">
                  <BookOpen className="w-4 h-4 text-emerald-600" /> Objetivo de Aprendizaje
                </h4>
                <p className="text-slate-800 text-sm leading-relaxed font-medium">
                  {currentGranule.objective}
                </p>
              </div>

              {/* 2. Explicación Corta */}
              <div className="mb-6">
                <h4 className="text-sm font-bold text-slate-900 mb-3 flex items-center gap-2">
                  <span className="w-6 h-6 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center text-xs">2</span>
                  Explicación Conceptual y Técnica
                </h4>
                <div className="text-slate-700 text-sm leading-relaxed space-y-3 bg-white p-5 rounded-2xl border border-slate-200">
                  {currentGranule.explanation.split('\n').map((para, idx) => (
                    <p key={idx}>{para}</p>
                  ))}
                </div>
              </div>

              {/* 3. Ejemplo Resuelto & Copia a Excel */}
              <div className="mb-6 bg-slate-900 text-white rounded-2xl p-6 shadow-md">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-4">
                  <div>
                    <span className="text-xs font-bold text-emerald-400 uppercase tracking-wider">3. Ejemplo Resuelto</span>
                    <h4 className="text-lg font-bold text-white mt-1">{currentGranule.example.title}</h4>
                    <p className="text-xs text-slate-300">{currentGranule.example.description}</p>
                  </div>
                  <button
                    onClick={() => handleCopy(currentGranule.example.copyData, currentGranule.example.copyLabel)}
                    className="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-4 py-2.5 rounded-xl text-xs shadow-md transition flex items-center gap-2 self-start sm:self-auto"
                  >
                    <Copy className="w-4 h-4" />
                    <span>{currentGranule.example.copyLabel}</span>
                  </button>
                </div>

                {/* Explanation Table */}
                {currentGranule.example.explanationTable && (
                  <div className="bg-slate-800/80 rounded-xl p-4 border border-slate-700 overflow-x-auto">
                    <table className="w-full text-left text-xs">
                      <thead>
                        <tr className="border-b border-slate-700 text-emerald-400">
                          <th className="pb-2 font-semibold">Fórmula / Celda</th>
                          <th className="pb-2 font-semibold">Resultado Esperado</th>
                          <th className="pb-2 font-semibold">Descripción</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-700/50 text-slate-300">
                        {currentGranule.example.explanationTable.map((row, idx) => (
                          <tr key={idx}>
                            <td className="py-2 font-mono text-emerald-300">{row.formula}</td>
                            <td className="py-2 font-mono text-white font-bold">{row.result}</td>
                            <td className="py-2 text-slate-400">{row.desc}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>

              {/* 4. Práctica Guiada (Actividad 1 de 2) */}
              <div className="mb-8 bg-emerald-50/60 rounded-2xl p-6 border border-emerald-200">
                <div className="flex items-center justify-between mb-3">
                  <div className="flex items-center gap-2">
                    <span className="w-7 h-7 rounded-lg bg-emerald-600 text-white flex items-center justify-center font-bold text-xs">4</span>
                    <h4 className="font-bold text-slate-900 text-base">{currentGranule.guidedPractice.title}</h4>
                  </div>
                  <div className="flex items-center gap-2">
                    {progress[`g${currentGranule.id}_practica`] && (
                      <span className="bg-emerald-200 text-emerald-800 text-xs px-2.5 py-1 rounded-full font-bold flex items-center gap-1">
                        <Check className="w-3.5 h-3.5" /> Superada
                      </span>
                    )}
                    {currentGranule.guidedPractice.copyFormula && (
                      <button
                        onClick={() => handleCopy(currentGranule.guidedPractice.copyFormula!, currentGranule.guidedPractice.copyLabel || 'Fórmula')}
                        className="bg-white hover:bg-slate-100 text-slate-800 border border-slate-300 px-3 py-1.5 rounded-xl text-xs font-semibold flex items-center gap-1.5 transition shadow-sm"
                      >
                        <Copy className="w-3.5 h-3.5 text-emerald-600" /> {currentGranule.guidedPractice.copyLabel || 'Copiar fórmula'}
                      </button>
                    )}
                  </div>
                </div>

                <p className="text-sm text-slate-700 mb-4 leading-relaxed font-medium">
                  {currentGranule.guidedPractice.instruction}
                </p>

                {currentGranule.guidedPractice.copyData && (
                  <div className="mb-4">
                    <button
                      onClick={() => handleCopy(currentGranule.guidedPractice.copyData!, 'Datos base de práctica')}
                      className="bg-slate-900 text-white hover:bg-slate-800 px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-2 shadow-sm transition"
                    >
                      <Copy className="w-4 h-4 text-emerald-400" /> Copiar datos base para Excel
                    </button>
                  </div>
                )}

                {/* Input Fields */}
                <div className="space-y-4 bg-white p-5 rounded-xl border border-emerald-200 shadow-sm">
                  {currentGranule.guidedPractice.fields.map((field) => {
                    const valKey = `${currentGranule.id}_${field.id}`;
                    return (
                      <div key={field.id} className="space-y-1.5">
                        <label className="block text-xs font-bold text-slate-800">{field.label}</label>
                        <input
                          type={field.type}
                          placeholder={field.placeholder}
                          value={guidedInputs[valKey] || ''}
                          onChange={(e) => setGuidedInputs(prev => ({ ...prev, [valKey]: e.target.value }))}
                          className="w-full sm:w-80 px-4 py-2 rounded-xl border border-slate-300 focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 text-sm font-mono"
                        />
                      </div>
                    );
                  })}

                  <div className="flex flex-wrap items-center gap-3 pt-2">
                    <button
                      onClick={() => handleCheckGuided(currentGranule)}
                      className="bg-emerald-600 hover:bg-emerald-500 text-white font-bold px-5 py-2.5 rounded-xl text-xs shadow-md transition flex items-center gap-2"
                    >
                      <CheckCircle2 className="w-4 h-4" /> Comprobar práctica guiada
                    </button>

                    <button
                      onClick={() => openTutorWithContext(
                        'granule',
                        currentGranule.id,
                        currentGranule.title,
                        `g${currentGranule.id}_practica`,
                        `Tengo dudas con la práctica guiada del Gránulo ${currentGranule.id}: ${currentGranule.title}. ¿Podrías darme una pista?`
                      )}
                      className="bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold px-4 py-2.5 rounded-xl text-xs transition flex items-center gap-1.5"
                    >
                      <Sparkles className="w-3.5 h-3.5 text-emerald-600" /> Cargar pregunta en el tutor
                    </button>
                  </div>

                  {guidedFeedback[currentGranule.id] && (
                    <div className={`p-3 rounded-xl text-xs font-semibold flex items-center gap-2 ${
                      guidedFeedback[currentGranule.id].success ? 'bg-emerald-100 text-emerald-800' : 'bg-red-50 text-red-700'
                    }`}>
                      {guidedFeedback[currentGranule.id].success ? <CheckCircle2 className="w-4 h-4" /> : <AlertCircle className="w-4 h-4" />}
                      <span>{guidedFeedback[currentGranule.id].msg}</span>
                    </div>
                  )}

                  {progress[`g${currentGranule.id}_practica`] && (
                    <p className="text-xs text-slate-600 pt-2 font-medium">
                      {currentGranule.guidedPractice.explanationAfter}
                    </p>
                  )}
                </div>
              </div>

              {/* 5. Ejercicio Independiente (Actividad 2 de 2) */}
              <div className="bg-slate-900 text-white rounded-2xl p-6 shadow-md">
                <div className="flex items-center justify-between mb-3">
                  <div className="flex items-center gap-2">
                    <span className="w-7 h-7 rounded-lg bg-emerald-500 text-slate-950 flex items-center justify-center font-bold text-xs">5</span>
                    <h4 className="font-bold text-white text-base">{currentGranule.independentExercise.title}</h4>
                  </div>
                  {progress[`g${currentGranule.id}_independiente`] && (
                    <span className="bg-emerald-500/20 text-emerald-400 text-xs px-2.5 py-1 rounded-full font-bold border border-emerald-500/30 flex items-center gap-1">
                      <Check className="w-3.5 h-3.5" /> Superado
                    </span>
                  )}
                </div>

                <p className="text-sm text-slate-300 mb-6 leading-relaxed font-medium">
                  {currentGranule.independentExercise.question}
                </p>

                {/* Multiple choice options */}
                <div className="space-y-3 mb-6">
                  {currentGranule.independentExercise.options.map((opt) => {
                    const isSelected = independentAnswers[currentGranule.id] === opt.id;
                    return (
                      <div
                        key={opt.id}
                        onClick={() => setIndependentAnswers(prev => ({ ...prev, [currentGranule.id]: opt.id }))}
                        className={`p-4 rounded-xl border cursor-pointer transition flex items-center gap-3 ${
                          isSelected
                            ? 'bg-emerald-500/10 border-emerald-500 text-white'
                            : 'bg-slate-800/80 border-slate-700 text-slate-300 hover:bg-slate-800'
                        }`}
                      >
                        <div className={`w-5 h-5 rounded-full border flex items-center justify-center text-xs font-bold ${
                          isSelected ? 'bg-emerald-500 border-emerald-500 text-slate-950' : 'border-slate-600 text-slate-400'
                        }`}>
                          {opt.id}
                        </div>
                        <span className="text-sm font-mono">{opt.text}</span>
                      </div>
                    );
                  })}
                </div>

                <div className="flex flex-wrap items-center gap-3">
                  <button
                    onClick={() => handleCheckIndependent(currentGranule)}
                    className="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-5 py-2.5 rounded-xl text-xs shadow-md transition flex items-center gap-2"
                  >
                    <CheckCircle2 className="w-4 h-4" /> Comprobar ejercicio independiente
                  </button>

                  <button
                    onClick={() => openTutorWithContext(
                      'granule',
                      currentGranule.id,
                      currentGranule.title,
                      `g${currentGranule.id}_independiente`,
                      `Tengo dudas con el ejercicio independiente del Gránulo ${currentGranule.id}: ${currentGranule.title}. ¿Podrías explicarme por qué opción elegir?`
                    )}
                    className="bg-slate-800 hover:bg-slate-700 text-emerald-400 font-semibold px-4 py-2.5 rounded-xl text-xs border border-slate-700 transition flex items-center gap-1.5"
                  >
                    <Sparkles className="w-3.5 h-3.5" /> Consultar duda al tutor
                  </button>
                </div>

                {independentFeedback[currentGranule.id] && (
                  <div className={`mt-4 p-3 rounded-xl text-xs font-semibold flex items-center gap-2 ${
                    independentFeedback[currentGranule.id].success ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/30' : 'bg-red-500/20 text-red-300 border border-red-500/30'
                  }`}>
                    {independentFeedback[currentGranule.id].success ? <CheckCircle2 className="w-4 h-4" /> : <AlertCircle className="w-4 h-4" />}
                    <span>{independentFeedback[currentGranule.id].msg}</span>
                  </div>
                )}

                {progress[`g${currentGranule.id}_independiente`] && (
                  <div className="mt-4 p-4 rounded-xl bg-slate-800 border border-slate-700 text-xs text-slate-300 leading-relaxed">
                    <strong className="text-emerald-400 block mb-1">Retroalimentación:</strong>
                    {currentGranule.independentExercise.explanation}
                  </div>
                )}
              </div>

              {/* Bottom Nav Footer */}
              <div className="pt-6 border-t border-slate-200 flex items-center justify-between">
                <button
                  disabled={selectedGranuleId === 1}
                  onClick={() => setSelectedGranuleId(prev => Math.max(1, prev - 1))}
                  className="px-4 py-2 rounded-xl border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2"
                >
                  <ArrowLeft className="w-4 h-4" /> Gránulo Anterior
                </button>

                <button
                  disabled={selectedGranuleId === 8}
                  onClick={() => setSelectedGranuleId(prev => Math.min(8, prev + 1))}
                  className="px-5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold shadow-md transition flex items-center gap-2 disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  Gránulo Siguiente <ArrowRight className="w-4 h-4" />
                </button>
              </div>

            </div>
          </div>
        )}

        {/* --- VIEW 3: CONSULTA LIBRE --- */}
        {currentView === 'consulta' && (
          <div className="space-y-6 max-w-4xl mx-auto animate-fade-in">
            <div className="bg-white rounded-3xl p-8 shadow-sm border border-slate-200">
              <div className="inline-flex items-center gap-2 bg-emerald-50 text-emerald-700 px-3 py-1 rounded-full text-xs font-semibold mb-4 border border-emerald-200">
                <HelpCircle className="w-3.5 h-3.5" /> Consulta Libre de Excel
              </div>
              <h2 className="text-2xl sm:text-3xl font-extrabold text-slate-900 mb-3">
                Resuelve cualquier duda avanzada o académica de Excel
              </h2>
              <p className="text-slate-600 text-base mb-6 leading-relaxed">
                Aquí puedes consultar sobre temas avanzados de Excel (tablas dinámicas, BUSCARX, macros, gráficos complejos) o recibir orientación académica general. Las preguntas realizadas en este espacio no modifican el progreso de los 8 gránulos de la ruta obligatoria.
              </p>

              <div className="bg-slate-900 text-white rounded-2xl p-6 shadow-md flex flex-col sm:flex-row items-center justify-between gap-6">
                <div>
                  <h4 className="text-lg font-bold text-white mb-2">¿Listo para chatear con el tutor IA?</h4>
                  <p className="text-xs text-slate-300 leading-relaxed">
                    El asistente responderá con base en las directrices pedagógicas de la CUN.
                  </p>
                </div>
                <button
                  onClick={() => openTutorWithContext('consulta')}
                  className="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-6 py-3 rounded-xl text-sm shadow-lg transition flex items-center gap-2 whitespace-nowrap"
                >
                  <Sparkles className="w-4 h-4 fill-slate-950" />
                  <span>Abrir Chat de Consulta Libre</span>
                </button>
              </div>
            </div>
          </div>
        )}

      </main>

      {/* --- GLOBAL AI TUTOR DRAWER / PANEL --- */}
      {isTutorOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex justify-end animate-fade-in">
          <div className="w-full max-w-lg bg-white h-full shadow-2xl flex flex-col border-l border-slate-200 animate-slide-left">
            
            {/* Drawer Header */}
            <div className="bg-slate-900 text-white p-5 flex items-center justify-between border-b border-slate-800">
              <div className="flex items-center gap-3">
                <div className="w-9 h-9 rounded-xl bg-emerald-500 text-slate-950 flex items-center justify-center font-bold shadow-md">
                  <Sparkles className="w-5 h-5 fill-slate-950" />
                </div>
                <div>
                  <h3 className="font-bold text-base flex items-center gap-2">
                    Tutor IA ExcelTutor
                    <span className="bg-emerald-500/20 text-emerald-400 text-[10px] px-2 py-0.5 rounded-full font-semibold border border-emerald-500/30">Gemini</span>
                  </h3>
                  <p className="text-xs text-slate-400 truncate max-w-[260px]">
                    {tutorScope.mode === 'granule' ? `Gránulo ${tutorScope.granuleId}: ${tutorScope.granuleTitle}` : 'Consulta Libre de Excel'}
                  </p>
                </div>
              </div>

              <div className="flex items-center gap-2">
                <button
                  onClick={handleResetScopeChat}
                  title="Reiniciar conversación actual"
                  className="p-2 rounded-xl text-slate-400 hover:text-white hover:bg-slate-800 transition"
                >
                  <RotateCcw className="w-4 h-4" />
                </button>
                <button
                  onClick={() => setIsTutorOpen(false)}
                  className="p-2 rounded-xl text-slate-400 hover:text-white hover:bg-slate-800 transition"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
            </div>

            {/* Chat Messages List */}
            <div className="flex-1 overflow-y-auto p-5 space-y-4 bg-slate-50">
              {currentHistory.map((msg, index) => (
                <div
                  key={index}
                  className={`flex ${msg.role === 'user' ? 'justify-end' : 'justify-start'}`}
                >
                  <div className={`max-w-[85%] rounded-2xl px-4 py-3 text-sm leading-relaxed shadow-sm ${
                    msg.role === 'user'
                      ? 'bg-emerald-600 text-white rounded-br-xs'
                      : 'bg-white text-slate-800 border border-slate-200 rounded-bl-xs'
                  }`}>
                    <div className="font-semibold text-[11px] mb-1 opacity-80">
                      {msg.role === 'user' ? 'Tú' : 'Tutor IA CUN'}
                    </div>
                    <div className="whitespace-pre-wrap">{msg.text}</div>
                  </div>
                </div>
              ))}

              {isTutorSending && (
                <div className="flex justify-start">
                  <div className="bg-white text-slate-600 border border-slate-200 rounded-2xl rounded-bl-xs px-4 py-3 text-xs shadow-sm flex items-center gap-2.5">
                    <div className="w-2 h-2 rounded-full bg-emerald-500 animate-bounce"></div>
                    <div className="w-2 h-2 rounded-full bg-emerald-500 animate-bounce [animation-delay:0.2s]"></div>
                    <div className="w-2 h-2 rounded-full bg-emerald-500 animate-bounce [animation-delay:0.4s]"></div>
                    <span className="font-medium">El tutor está pensando...</span>
                  </div>
                </div>
              )}

              {tutorError && (
                <div className="bg-red-50 border border-red-200 text-red-800 rounded-2xl p-4 text-xs font-medium flex items-start gap-3">
                  <AlertCircle className="w-5 h-5 text-red-600 flex-shrink-0 mt-0.5" />
                  <div>
                    <div className="font-bold mb-1">Aviso del Tutor</div>
                    <div>{tutorError}</div>
                  </div>
                </div>
              )}

              <div ref={chatEndRef} />
            </div>

            {/* Chat Input Footer */}
            <form onSubmit={handleSendTutorMessage} className="p-4 bg-white border-t border-slate-200 flex items-center gap-3">
              <input
                type="text"
                placeholder={tutorScope.mode === 'granule' ? `Pregunta sobre Gránulo ${tutorScope.granuleId}...` : 'Escribe tu duda de Excel...'}
                value={tutorInput}
                onChange={(e) => setTutorInput(e.target.value)}
                disabled={isTutorSending}
                className="flex-1 bg-slate-100 border border-slate-300 px-4 py-3 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:bg-white disabled:opacity-50"
              />
              <button
                type="submit"
                disabled={!tutorInput.trim() || isTutorSending}
                className="bg-emerald-600 hover:bg-emerald-500 disabled:opacity-40 disabled:cursor-not-allowed text-white p-3 rounded-xl shadow-md transition flex items-center justify-center"
              >
                <Send className="w-5 h-5" />
              </button>
            </form>

          </div>
        </div>
      )}

      {/* FOOTER */}
      <footer className="bg-white border-t border-slate-200 py-6 text-center text-xs text-slate-500">
        <p>ExcelTutor IA — Asignatura de Excel Básico, CUN. Desarrollado para uso en computadores de escritorio.</p>
      </footer>
    </div>
  );
}
