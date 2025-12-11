const express = require('express');
  const multer = require('multer');
  const mammoth = require('mammoth');
  const PizZip = require('pizzip');
  const Docxtemplater = require('docxtemplater');
  const cors = require('cors');

  const app = express();
  app.use(cors());
  app.use(express.json({ limit: '50mb' }));

  // Configurar multer para recibir archivos
  const storage = multer.memoryStorage();
  const upload = multer({ storage: storage });

  // ===========================================
  // ENDPOINT 1: Extraer texto de un documento Word
  // ===========================================
  app.post('/extraer-texto', upload.single('documento'), async (req, res) => {
    try {
      if (!req.file) {
        return res.status(400).json({ error: 'No se recibió ningún archivo' });
      }

      // Extraer texto del documento Word
      const resultado = await mammoth.extractRawText({ buffer: req.file.buffer });

      res.json({
        success: true,
        texto: resultado.value,
        mensajes: resultado.messages
      });
    } catch (error) {
      res.status(500).json({
        success: false,
        error: error.message
      });
    }
  });

  // ===========================================
  // ENDPOINT 2: Aplicar reemplazos a un documento Word
  // ===========================================
  app.post('/aplicar-reemplazos', upload.single('documento'), async (req, res) => {
    try {
      if (!req.file) {
        return res.status(400).json({ error: 'No se recibió ningún archivo' });
      }

      // Los reemplazos vienen en el body como JSON string
      let reemplazos;
      try {
        reemplazos = JSON.parse(req.body.reemplazos);
      } catch (e) {
        return res.status(400).json({ error: 'El formato de reemplazos no es válido' });
      }

      // Cargar el documento
      const zip = new PizZip(req.file.buffer);
      const doc = new Docxtemplater(zip, {
        paragraphLoop: true,
        linebreaks: true,
      });

      // Obtener el XML del documento
      let xmlContent = zip.file('word/document.xml').asText();

      // Aplicar cada reemplazo
      for (const reemplazo of reemplazos) {
        const { texto_original, texto_nuevo } = reemplazo;

        // Escapar caracteres especiales para XML
        const textoOriginalEscapado = texto_original
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');

        const textoNuevoEscapado = texto_nuevo
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');

        // Reemplazar en el XML (preserva el formato)
        xmlContent = xmlContent.split(textoOriginalEscapado).join(textoNuevoEscapado);
      }

      // Guardar el XML modificado
      zip.file('word/document.xml', xmlContent);

      // Generar el documento modificado
      const documentoModificado = zip.generate({
        type: 'base64',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });

      res.json({
        success: true,
        documento_base64: documentoModificado,
        reemplazos_aplicados: reemplazos.length
      });
    } catch (error) {
      res.status(500).json({
        success: false,
        error: error.message
      });
    }
  });

  // ===========================================
  // ENDPOINT 3: Health check (para verificar que funciona)
  // ===========================================
  app.get('/health', (req, res) => {
    res.json({ status: 'ok', mensaje: 'El servicio está funcionando' });
  });

  // Iniciar el servidor
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => {
    console.log(`Servidor corriendo en puerto ${PORT}`);
  });