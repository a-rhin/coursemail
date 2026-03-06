// ============================================================
//  CourseMailer — Email Send API (Vercel Serverless Function)
//  Supports multiple attachments: PDF, Word, Excel, PNG, JPG
// ============================================================

const nodemailer = require('nodemailer');

module.exports = async function handler(req, res) {

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  const { to, senderName, senderEmail, password, subject, body, attachments } = req.body;

  if (!to || !senderEmail || !password || !subject || !body) {
    return res.status(400).json({ error: 'Missing required fields' });
  }

  try {
    const transporter = nodemailer.createTransport({
      service: 'gmail',
      auth: {
        user: senderEmail,
        pass: password,
      },
    });

    // Build attachments array for nodemailer
    // Each attachment from the frontend is: { filename, contentType, data (base64) }
    const mailAttachments = (attachments || []).map(function (att) {
      return {
        filename:    att.filename,
        contentType: att.contentType,
        content:     Buffer.from(att.data, 'base64'),
      };
    });

    await transporter.sendMail({
      from:        `"${senderName}" <${senderEmail}>`,
      to:          to,
      subject:     subject,
      text:        body,
      html:        `<div style="font-family:Georgia,serif;font-size:15px;line-height:1.8;color:#2d3142;max-width:600px;margin:0 auto;padding:32px 24px">${body.replace(/\n/g, '<br>')}</div>`,
      attachments: mailAttachments,
    });

    return res.status(200).json({ success: true });

  } catch (error) {
    console.error('Send error:', error.message);
    return res.status(500).json({ error: error.message });
  }
};