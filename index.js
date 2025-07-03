const express = require('express');
const multer = require('multer');
const nodemailer = require('nodemailer');
const xlsx = require('xlsx');
const backoff = require('exponential-backoff');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  fileFilter: (req, file, cb) => {
    if (file.fieldname === 'template') {
      if (file.mimetype !== 'application/pdf') {
        cb(new Error('Template must be a PDF file'));
      } else {
        cb(null, true);
      }
    } else if (file.fieldname === 'sheet') {
      if (!['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 
            'application/vnd.ms-excel'].includes(file.mimetype)) {
        cb(new Error('Please upload a valid Excel file'));
      } else {
        cb(null, true);
      }
    } else {
      cb(null, true);
    }
  },
  limits: {
    fileSize: 5 * 1024 * 1024 // 5MB limit
  }
});

app.use(express.json({ limit: '10mb' }));
app.use(express.static('public'));

// Store active SSE clients
const clients = new Set();

// Email configuration variables
let emailTransporter = null;
let lastConnectionTime = null;
const CONNECTION_TIMEOUT = 1000 * 60 * 30; // 30 minutes

// Track progress
let progress = {
  current: 0,
  total: 0,
  percentage: 0,
  recipients: [],
  failures: []
};

// Function to send progress updates to all connected clients
function sendProgressToClients() {
  const data = `data: ${JSON.stringify(progress)}\n\n`;
  clients.forEach(client => {
    client.write(data);
  });
}

// SSE endpoint for progress updates
app.get('/progress', (req, res) => {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream',
    'Cache-Control': 'no-cache',
    'Connection': 'keep-alive'
  });

  // Add client to set
  clients.add(res);

  // Send initial progress
  res.write(`data: ${JSON.stringify(progress)}\n\n`);

  // Remove client on connection close
  req.on('close', () => {
    clients.delete(res);
  });
});

// Email transport management
async function getEmailTransporter(email, password) {
  try {
    if (emailTransporter && lastConnectionTime && 
        (Date.now() - lastConnectionTime < CONNECTION_TIMEOUT)) {
      return { success: true, transporter: emailTransporter };
    }

    emailTransporter = nodemailer.createTransport({
      host: 'smtp.gmail.com',
      port: 465,
      secure: true,
      auth: { user: email, pass: password },
      tls: { rejectUnauthorized: true },
      pool: true,
      maxConnections: 1,
      maxMessages: 100,
      rateDelta: 1000,
      rateLimit: 30,
    });

    await emailTransporter.verify();
    lastConnectionTime = Date.now();
    return { success: true, transporter: emailTransporter };
  } catch (error) {
    emailTransporter = null;
    lastConnectionTime = null;
    console.error('Transporter setup error:', error);
    return { 
      success: false, 
      error: `Email configuration error: ${error.message}`
    };
  }
}

async function generateCertificate(templateBuffer, name) {
  try {
    const pdfDoc = await PDFDocument.load(templateBuffer);
    const form = pdfDoc.getForm();

    form.getTextField('receiver_name').setText(name);
    const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    
    form.getTextField('receiver_name').updateAppearances(boldFont);

    form.flatten();
    return await pdfDoc.save();
  } catch (error) {
    console.error('Error generating certificate:', error);
    throw error;
  }
}

async function sendEmailWithRetry(mailOptions, retries = 3) {
  const backoffOptions = {
    numOfAttempts: retries,
    startingDelay: 1000,
    timeMultiple: 2,
    maxDelay: 10000
  };

  let attemptCount = 0;
  
  return backoff.backOff(
    async () => {
      try {
        attemptCount++;
        const result = await emailTransporter.sendMail(mailOptions);
        console.log(`Email sent to ${mailOptions.to} (attempt ${attemptCount}/${retries})`);
        return result;
      } catch (error) {
        if (error.code === 'EAUTH' || error.code === 'ESOCKET') {
          emailTransporter = null;
          lastConnectionTime = null;
        }
        console.error(`Failed attempt ${attemptCount}/${retries} for ${mailOptions.to}:`, error.message);
        throw error;
      }
    },
    backoffOptions
  );
}

function processExcelSheet(buffer) {
  const workbook = xlsx.read(buffer, { type: 'buffer' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  return xlsx.utils.sheet_to_json(firstSheet);
}

app.post('/validate-email-config', async (req, res) => {
  const { email, password } = req.body;
  if (!email.endsWith('@gmail.com')) {
    return res.status(400).json({
      success: false,
      error: 'Only Gmail accounts are supported'
    });
  }
  
  try {
    const result = await getEmailTransporter(email, password);
    res.json({ success: result.success, error: result.error });
  } catch (error) {
    res.status(500).json({ 
      success: false, 
      error: `Server error validating email: ${error.message}`
    });
  }
});

app.post('/send-certificates', upload.fields([
  { name: 'template', maxCount: 1 },
  { name: 'sheet', maxCount: 1 }
]), async (req, res) => {
  try {
    const templateBuffer = req.files.template[0].buffer;
    const recipients = processExcelSheet(req.files.sheet[0].buffer);
    const emailConfig = JSON.parse(req.body.emailConfig);

    // Initialize progress with all recipients
    progress = {
      current: 0,
      total: recipients.length,
      percentage: 0,
      recipients: recipients.map(r => ({ 
        name: r.name, 
        email: r.email, 
        status: 'pending' 
      })),
      failures: []
    };

    // Send initial progress to all clients
    sendProgressToClients();

    // Send immediate response
    res.json({ success: true, message: 'Process started' });

    // Get email transporter
    const transporterResult = await getEmailTransporter(emailConfig.email, emailConfig.password);
    if (!transporterResult.success) {
      throw new Error(transporterResult.error);
    }

    // Process each recipient
    for (const recipient of recipients) {
      try {
        // Update recipient status to processing
        const recipientIndex = progress.recipients.findIndex(r => r.email === recipient.email);
        if (recipientIndex !== -1) {
          progress.recipients[recipientIndex].status = 'processing';
          sendProgressToClients();
        }

        // Generate and send certificate
        const certificateBuffer = await generateCertificate(templateBuffer, recipient.name);
        await sendEmailWithRetry({
          from: emailConfig.email,
          to: recipient.email,
          subject: 'Your Certificate',
          text: 'Please find your certificate attached.',
          attachments: [{
            filename: `certificate_${recipient.name.replace(/\s+/g, '_')}.pdf`,
            content: certificateBuffer
          }]
        });

        // Update progress
        progress.current++;
        progress.percentage = Math.round((progress.current / progress.total) * 100);
        if (recipientIndex !== -1) {
          progress.recipients[recipientIndex].status = 'sent';
        }

      } catch (error) {
        console.error(`Error processing certificate for ${recipient.name}:`, error);
        progress.failures.push({
          name: recipient.name,
          email: recipient.email,
          error: error.message
        });
        
        const recipientIndex = progress.recipients.findIndex(r => r.email === recipient.email);
        if (recipientIndex !== -1) {
          progress.recipients[recipientIndex].status = 'failed';
        }
      }

      // Send progress update after each recipient
      sendProgressToClients();
    }

  } catch (error) {
    console.error('Error processing certificates:', error);
    // Update all pending recipients to failed status
    progress.recipients.forEach(recipient => {
      if (recipient.status === 'pending') {
        recipient.status = 'failed';
      }
    });
    sendProgressToClients();
  }
});

// Error handling middleware
app.use((err, req, res, next) => {
  console.error(err.stack);
  res.status(500).json({
    success: false,
    error: 'Internal server error'
  });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Server is running on http://localhost:${PORT}`);
});