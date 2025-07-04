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

// Track progress and prevent duplicates
let progress = {
  current: 0,
  total: 0,
  percentage: 0,
  recipients: [],
  failures: []
};

// Store processed emails to prevent duplicates
const processedEmails = new Set();
let isProcessing = false;

// Function to send progress updates to all connected clients
function sendProgressToClients() {
  const data = `data: ${JSON.stringify(progress)}\n\n`;
  clients.forEach(client => {
    try {
      client.write(data);
    } catch (error) {
      console.error('Error sending progress to client:', error);
      clients.delete(client);
    }
  });
}

// SSE endpoint for progress updates
app.get('/progress', (req, res) => {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream',
    'Cache-Control': 'no-cache',
    'Connection': 'keep-alive',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Cache-Control'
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

function generateCertificateEmailHTML(participant) {
  return `
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>Your Certificate - CodeWars Competition</title>
        <style>
            /* Reset and Base Styles */
            * {
                margin: 0;
                padding: 0;
                box-sizing: border-box;
            }
            
            body { 
                font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Oxygen, Ubuntu, Cantarell, sans-serif;
                line-height: 1.6; 
                color: #2c3e50; 
                margin: 0;
                padding: 0;
                background-color: #f8f9fa;
                -webkit-text-size-adjust: 100%;
                -ms-text-size-adjust: 100%;
            }
            
            /* Container */
            .container { 
                max-width: 600px; 
                width: 100%;
                margin: 0 auto; 
                background-color: white;
                border-radius: 12px;
                box-shadow: 0 8px 32px rgba(0, 0, 0, 0.1);
                overflow: hidden;
            }
            
            /* Header Section */
            .header { 
                background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                color: white; 
                padding: 32px 24px; 
                text-align: center; 
                position: relative;
            }
            
            .header::before {
                content: '';
                position: absolute;
                top: 0;
                left: 0;
                right: 0;
                bottom: 0;
                background: url('data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100"><circle cx="50" cy="50" r="2" fill="rgba(255,255,255,0.1)"/><circle cx="20" cy="20" r="1" fill="rgba(255,255,255,0.1)"/><circle cx="80" cy="30" r="1.5" fill="rgba(255,255,255,0.1)"/></svg>');
                opacity: 0.3;
            }
            
            .header-content {
                position: relative;
                z-index: 2;
            }
            
            .logo {
                font-size: 32px;
                font-weight: 800;
                margin-bottom: 12px;
                text-shadow: 2px 2px 4px rgba(0, 0, 0, 0.3);
                letter-spacing: 2px;
            }
            
            .competition-title {
                font-size: 22px;
                font-weight: 600;
                margin-bottom: 8px;
                color: #ffd700;
                text-shadow: 1px 1px 2px rgba(0, 0, 0, 0.2);
            }
            
            .tagline {
                font-size: 16px;
                opacity: 0.9;
                font-weight: 400;
            }
            
            /* Content Section */
            .content { 
                padding: 32px 24px;
                background-color: #ffffff;
            }
            
            .greeting {
                font-size: 18px;
                color: #2c3e50;
                margin-bottom: 24px;
                text-align: center;
                font-weight: 500;
            }
            
            .greeting strong {
                color: #667eea;
                font-weight: 700;
            }
            
            /* Congratulations Section */
            .congratulations-section {
                background: linear-gradient(135deg, #fff5f5 0%, #fed7d7 100%);
                border: 2px solid #fc8181;
                border-radius: 16px;
                padding: 28px;
                margin: 28px 0;
                text-align: center;
                box-shadow: 0 4px 20px rgba(252, 129, 129, 0.15);
            }
            
            .congratulations-section h2 {
                color: #c53030;
                font-size: 28px;
                font-weight: 800;
                margin-bottom: 16px;
                text-shadow: 1px 1px 2px rgba(0, 0, 0, 0.1);
            }
            
            .congratulations-section p {
                font-size: 16px;
                color: #742a2a;
                font-weight: 500;
                line-height: 1.6;
            }
            
            /* Achievement Highlight */
            .achievement-highlight {
                background: linear-gradient(135deg, #f0fff4 0%, #c6f6d5 100%);
                border: 2px solid #48bb78;
                border-radius: 16px;
                padding: 24px;
                margin: 24px 0;
                text-align: center;
                box-shadow: 0 4px 20px rgba(72, 187, 120, 0.15);
            }
            
            .achievement-highlight h3 {
                color: #2f855a;
                font-size: 20px;
                font-weight: 700;
                margin-bottom: 12px;
            }
            
            .achievement-highlight p {
                color: #276749;
                font-size: 15px;
                font-weight: 500;
                line-height: 1.6;
            }
            
            /* Certificate Details */
            .certificate-details {
                background: linear-gradient(135deg, #faf5ff 0%, #e9d8fd 100%);
                border: 2px solid #9f7aea;
                border-radius: 16px;
                padding: 28px;
                margin: 28px 0;
                box-shadow: 0 4px 20px rgba(159, 122, 234, 0.15);
            }
            
            .certificate-title {
                color: #553c9a;
                font-size: 20px;
                font-weight: 700;
                margin-bottom: 20px;
                text-align: center;
                border-bottom: 2px solid #9f7aea;
                padding-bottom: 12px;
            }
            
            .certificate-info {
                display: grid;
                gap: 16px;
            }
            
            .info-item {
                background: rgba(255, 255, 255, 0.8);
                padding: 16px;
                border-radius: 12px;
                border-left: 4px solid #9f7aea;
                box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
                backdrop-filter: blur(10px);
            }
            
            .info-label {
                font-weight: 600;
                color: #44337a;
                font-size: 14px;
                margin-bottom: 6px;
                text-transform: uppercase;
                letter-spacing: 0.5px;
            }
            
            .info-value {
                color: #553c9a;
                font-size: 16px;
                font-weight: 700;
            }
            
            /* Future Events */
            .future-events {
                background: linear-gradient(135deg, #fffaf0 0%, #feebc8 100%);
                border: 2px solid #ed8936;
                border-radius: 16px;
                padding: 24px;
                margin: 24px 0;
                text-align: center;
                box-shadow: 0 4px 20px rgba(237, 137, 54, 0.15);
            }
            
            .future-events h3 {
                color: #c05621;
                font-size: 18px;
                font-weight: 700;
                margin-bottom: 16px;
            }
            
            .future-events p {
                color: #9c4221;
                font-size: 15px;
                line-height: 1.6;
                font-weight: 500;
            }
            
            /* CTA Button */
            .cta-button {
                display: inline-block;
                background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                color: white;
                padding: 16px 32px;
                text-decoration: none;
                border-radius: 50px;
                font-weight: 700;
                font-size: 16px;
                margin: 24px 0;
                box-shadow: 0 6px 20px rgba(102, 126, 234, 0.4);
                transition: all 0.3s ease;
                text-align: center;
                letter-spacing: 0.5px;
            }
            
            .divider {
                height: 4px;
                background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                margin: 32px 0;
                border-radius: 2px;
            }
            
            /* Footer */
            .footer { 
                background: linear-gradient(135deg, #2d3748 0%, #4a5568 100%);
                color: white;
                text-align: center; 
                padding: 32px 24px;
                font-size: 14px; 
            }
            
            .footer-title {
                font-size: 18px;
                font-weight: 700;
                margin-bottom: 12px;
                color: #ffd700;
            }
            
            .footer p {
                margin: 8px 0;
                opacity: 0.9;
            }
            
            .contact-info {
                margin-top: 20px;
                padding-top: 20px;
                border-top: 1px solid rgba(255, 255, 255, 0.2);
            }
            
            .contact-info p {
                font-size: 13px;
                margin: 6px 0;
            }
            
            /* Responsive Design */
            @media only screen and (max-width: 640px) {
                .container {
                    margin: 0;
                    border-radius: 0;
                    box-shadow: none;
                }
                
                .header {
                    padding: 24px 16px;
                }
                
                .logo {
                    font-size: 24px;
                }
                
                .competition-title {
                    font-size: 18px;
                }
                
                .tagline {
                    font-size: 14px;
                }
                
                .content {
                    padding: 24px 16px;
                }
                
                .greeting {
                    font-size: 16px;
                }
                
                .congratulations-section,
                .certificate-details,
                .achievement-highlight,
                .future-events {
                    padding: 20px 16px;
                    margin: 20px 0;
                }
                
                .congratulations-section h2 {
                    font-size: 22px;
                }
                
                .certificate-title {
                    font-size: 18px;
                }
                
                .info-item {
                    padding: 12px;
                }
                
                .cta-button {
                    padding: 14px 24px;
                    font-size: 14px;
                }
                
                .footer {
                    padding: 24px 16px;
                }
            }
            
            @media only screen and (max-width: 480px) {
                .logo {
                    font-size: 20px;
                    letter-spacing: 1px;
                }
                
                .competition-title {
                    font-size: 16px;
                }
                
                .congratulations-section,
                .certificate-details,
                .achievement-highlight,
                .future-events {
                    padding: 16px 12px;
                }
                
                .congratulations-section h2 {
                    font-size: 20px;
                }
                
                .certificate-title {
                    font-size: 16px;
                }
                
                .info-item {
                    padding: 10px;
                }
                
                .info-value {
                    font-size: 14px;
                }
            }
            
            /* Dark mode support */
            @media (prefers-color-scheme: dark) {
                .container {
                    background-color: #1a202c;
                    color: #e2e8f0;
                }
                
                .content {
                    background-color: #1a202c;
                }
                
                .greeting {
                    color: #e2e8f0;
                }
                
                .info-item {
                    background: rgba(45, 55, 72, 0.8);
                    color: #e2e8f0;
                }
            }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <div class="header-content">
                    <div class="logo">🏆 CODEWARS 🏆</div>
                    <div class="competition-title">Certificate of Achievement</div>
                    <div class="tagline">Celebrating Your Coding Excellence</div>
                </div>
            </div>
            
            <div class="content">
                <div class="greeting">
                    Dear <strong>${participant.name}</strong>,
                </div>
                
                <div class="congratulations-section">
                    <h2>🎉 Congratulations!</h2>
                    <p>
                        You have successfully completed the <strong>CodeWars</strong> competitive programming competition! 
                        Your dedication, skills, and perseverance have earned you this certificate of achievement.
                    </p>
                </div>

                <div class="achievement-highlight">
                    <h3>🌟 Your Achievement</h3>
                    <p>
                        You've demonstrated exceptional problem-solving skills and coding expertise. 
                        This certificate recognizes your participation and commitment to excellence in competitive programming.
                    </p>
                </div>

                <div class="future-events">
                    <h3>🎯 Stay Connected for Future Events!</h3>
                    <p>
                        Keep an eye out for more exciting coding competitions and events. 
                        Your coding journey doesn't end here - there are many more challenges ahead!
                    </p>
                </div>

                <div class="divider"></div>

                <p style="font-size: 16px; text-align: center; color: #2c3e50; font-weight: 600;">
                    Thank you for being part of CodeWars! Your coding spirit inspires us all.
                </p>

                <div style="text-align: center;">
                    <div class="cta-button">Keep Coding, Keep Growing! 🚀</div>
                </div>
            </div>
            
            <div class="footer">
                <div class="footer-title">CodeWars Team</div>
                <p>Congratulations once again on your achievement! 🎊</p>
                <div class="contact-info">
                    <p><strong>Contact Information:</strong></p>
                    <p>📧 Email: codewars2025@gmail.com</p>
                </div>
                <p style="font-size: 12px; opacity: 0.8; margin-top: 16px;">
                    This is an automated email. Please do not reply to this message.
                </p>
            </div>
        </div>
    </body>
    </html>
  `;
}

app.post('/send-certificates', upload.fields([
  { name: 'template', maxCount: 1 },
  { name: 'sheet', maxCount: 1 }
]), async (req, res) => {
  try {
    // Check if already processing
    if (isProcessing) {
      return res.status(429).json({ 
        success: false, 
        message: 'Certificate sending is already in progress' 
      });
    }

    isProcessing = true;
    
    const templateBuffer = req.files.template[0].buffer;
    const recipients = processExcelSheet(req.files.sheet[0].buffer);
    const emailConfig = JSON.parse(req.body.emailConfig);

    // Filter out already processed emails
    const newRecipients = recipients.filter(recipient => 
      !processedEmails.has(recipient.email.toLowerCase())
    );

    if (newRecipients.length === 0) {
      isProcessing = false;
      return res.json({ 
        success: true, 
        message: 'All certificates have already been sent' 
      });
    }

    // Initialize progress with new recipients only
    progress = {
      current: 0,
      total: newRecipients.length,
      percentage: 0,
      recipients: newRecipients.map(r => ({ 
        name: r.name, 
        email: r.email, 
        status: 'pending' 
      })),
      failures: []
    };

    // Send initial progress to all clients
    sendProgressToClients();

    // Send immediate response
    res.json({ 
      success: true, 
      message: `Processing ${newRecipients.length} certificates` 
    });

    // Get email transporter
    const transporterResult = await getEmailTransporter(emailConfig.email, emailConfig.password);
    if (!transporterResult.success) {
      throw new Error(transporterResult.error);
    }

    // Process each new recipient
    for (const recipient of newRecipients) {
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
          subject: `🏆 Your CodeWars Certificate - Congratulations ${recipient.name}!`,
          html: generateCertificateEmailHTML(recipient),
          text: `Dear ${recipient.name},\n\nCongratulations on completing the CodeWars competitive programming competition!\n\nYour certificate is attached to this email. Please download and save it for your records.\n\nThank you for participating!\n\nBest regards,\nCodeWars Team`,
          attachments: [{
            filename: `CodeWars_Certificate_${recipient.name.replace(/\s+/g, '_')}.pdf`,
            content: certificateBuffer,
            contentType: 'application/pdf'
          }]
        });

        // Mark as processed
        processedEmails.add(recipient.email.toLowerCase());

        // Update progress
        progress.current++;
        progress.percentage = Math.round((progress.current / progress.total) * 100);
        if (recipientIndex !== -1) {
          progress.recipients[recipientIndex].status = 'sent';
        }

        console.log(`Certificate sent to ${recipient.email} (${progress.current}/${progress.total})`);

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

    console.log(`Certificate sending completed. Processed: ${progress.current}, Failed: ${progress.failures.length}`);
    
  } catch (error) {
    console.error('Error processing certificates:', error);
    // Update all pending recipients to failed status
    progress.recipients.forEach(recipient => {
      if (recipient.status === 'pending') {
        recipient.status = 'failed';
      }
    });
    sendProgressToClients();
  } finally {
    isProcessing = false;
  }
});

// Reset processed emails endpoint (for testing)
app.post('/reset-processed', (req, res) => {
  processedEmails.clear();
  progress = {
    current: 0,
    total: 0,
    percentage: 0,
    recipients: [],
    failures: []
  };
  isProcessing = false;
  sendProgressToClients();
  res.json({ success: true, message: 'Processed emails reset' });
});

// Error handling middleware
app.use((err, req, res, next) => {
  console.error('Server error:', err.stack);
  res.status(500).json({
    success: false,
    error: 'Internal server error'
  });
});

// Graceful shutdown
process.on('SIGINT', () => {
  console.log('\nGracefully shutting down...');
  if (emailTransporter) {
    emailTransporter.close();
  }
  process.exit(0);
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Server is running on http://localhost:${PORT}`);
  console.log('Certificate email server started with duplicate prevention');
});