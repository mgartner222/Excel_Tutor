import express from 'express';
import { createServer as createViteServer } from 'vite';
import path from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import { GoogleGenAI } from '@google/genai';

dotenv.config();

const __dirname = path.dirname(fileURLToPath(import.meta.url));

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '1mb' }));

  // Initialize Gemini AI SDK (server-side only)
  const apiKey = process.env.GEMINI_API_KEY;
  const ai = new GoogleGenAI(apiKey ? { apiKey } : {});

  // API endpoint for Excel Tutor AI
  app.post('/api/tutor', async (req, res) => {
    try {
      const { message, context, history } = req.body;

      if (!message || typeof message !== 'string') {
        return res.status(400).json({ error: 'Mensaje inválido o vacío.' });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(500).json({
          error: 'CONFIG_ERROR',
          message: 'Falta la clave GEMINI_API_KEY en el servidor. Configura el secreto en AI Studio.'
        });
      }

      const modelName = process.env.GEMINI_MODEL || 'gemini-3.5-flash-lite';

      // System instructions as specified in the prompt maestro
      const systemInstruction = `
Eres el tutor IA de ExcelTutor IA, una aplicación de apoyo pedagógico para la asignatura de Excel Básico de la CUN.
Contexto actual del estudiante: ${context?.mode === 'granule' ? `Gránulo ${context.granuleId}: ${context.granuleTitle} ${context.activityId ? `(Actividad: ${context.activityId})` : ''}` : 'Consulta libre de Excel'}.

Reglas obligatorias de comportamiento:
- Responde en español, con claridad, respeto y adaptado al nivel universitario básico.
- Ante una duda puntual, presenta una orientación principal y pocos pasos.
- Si se solicita una pista, comienza con orientación conceptual y amplía según el intento. No revelar inmediatamente el dato o fórmula exactos a menos que se solicite explícitamente la solución completa.
- Evalúa la respuesta a la pregunta original. No agregues silenciosamente pasos para convertir una respuesta incompleta en correcta.
- Reconoce procedimientos equivalentes válidos en Excel (por ejemplo, separadores, alternativas de funciones).
- Distingue claramente entre valor, fórmula, formato, tipo, comprobación y conversión.
- No afirmes que has abierto la hoja del estudiante ni ejecutado sus fórmulas sin una integración real.
- No inventes funciones, fuentes, resultados, logros ni calificaciones. No declares que un gránulo está oficialmente completado desde el chat.
- No avances automáticamente al siguiente gránulo.
`;

      // Build chat contents from history if provided
      const contents = [];
      if (Array.isArray(history)) {
        for (const h of history) {
          contents.push({
            role: h.role === 'user' ? 'user' : 'model',
            parts: [{ text: h.text }]
          });
        }
      }
      contents.push({
        role: 'user',
        parts: [{ text: message }]
      });

      const response = await ai.models.generateContent({
        model: modelName,
        contents: contents,
        config: {
          systemInstruction: systemInstruction,
          temperature: 0.3,
          maxOutputTokens: 1000,
        }
      });

      const replyText = response.text || 'No se pudo generar una respuesta en este momento.';
      return res.json({ reply: replyText });

    } catch (error: any) {
      console.error('Error in /api/tutor:', error);
      
      const errString = error?.toString() || '';
      const status = error?.status || error?.statusCode || 500;
      
      if (status === 429 || errString.includes('429') || errString.includes('RESOURCE_EXHAUSTED')) {
        return res.status(429).json({
          error: 'RESOURCE_EXHAUSTED',
          message: 'Cuota diaria del tutor agotada o límite temporal alcanzado en el proveedor de IA. Intente más tarde.'
        });
      }

      return res.status(500).json({
        error: 'SERVICE_ERROR',
        message: 'Ocurrió un error al comunicarse con el tutor de IA. Verifique la conexión o el estado del servicio.'
      });
    }
  });

  // Vite development middleware or static production serving
  const isProduction = process.env.NODE_ENV === 'production';
  if (!isProduction) {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_, res) => {
      res.sendFile(path.resolve(distPath, 'index.html'));
    });
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`ExcelTutor IA server running at http://localhost:${port}`);
  });
}

startServer();
