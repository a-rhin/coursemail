// ============================================================
//  CourseMailer — Email Send API (Vercel Serverless Function)
//  Receives POST request from the frontend and sends via Gmail
// ============================================================

const nodemailer = require('nodemailer');

module.exports = async function handler(req, res) {

  // Only allow POST
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  const { to, senderName, senderEmail, password, subject, body } = req.body;

  // Validate required fields
  if (!to || !senderEmail || !password || !subject || !body) {
    return res.status(400).json({ error: 'Missing required fields' });
  }

  try {
    // Create Gmail SMTP transporter using App Password
    const transporter = nodemailer.createTransport({
      service: 'gmail',
      auth: {
        user: senderEmail,
        pass: password, // Gmail App Password (not regular password)
      },
    });

    // Send the email
    await transporter.sendMail({
      from:    `"${senderName}" <${senderEmail}>`,
      to:      to,
      subject: subject,
      text:    body,
      html:    `<div style="font-family:Georgia,serif;font-size:15px;line-height:1.8;color:#2d3142;max-width:600px;margin:0 auto;padding:32px 24px">
                  ${body.replace(/\n/g, '<br>')}
                </div>`,
    });

    return res.status(200).json({ success: true });

  } catch (error) {
    console.error('Email send error:', error.message);
    return res.status(500).json({ error: error.message });
  }

};
