require('dotenv').config();
const express = require('express');
const cors = require('cors');
const path = require('path');
const Razorpay = require('razorpay');
const axios = require('axios');
const FormData = require('form-data');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, HeadingLevel } = require('docx');

const app = express();
const PORT = process.env.PORT || 8001;

// Middleware
app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));

// Serve static React build
app.use(express.static(path.join(__dirname, 'public')));

// Environment summary for startup
console.log('ENV LOADED:', {
  RAZORPAY_KEY_ID: !!process.env.RAZORPAY_KEY_ID,
  RAZORPAY_KEY_SECRET: !!process.env.RAZORPAY_KEY_SECRET,
  OPENAI_API_KEY: !!process.env.OPENAI_API_KEY,
  GOTENBERG_URL: process.env.GOTENBERG_URL || 'NOT SET'
});

// Razorpay client
const razorpay = new Razorpay({
  key_id: process.env.RAZORPAY_KEY_ID,
  key_secret: process.env.RAZORPAY_KEY_SECRET
});

// API Routes
app.get('/api', (req, res) => {
  res.json({ message: 'Dawnlit Education Resume Builder API' });
});

// New consolidated config endpoint
app.get('/api/config', (req, res) => {
  res.json({ razorpayKeyId: process.env.RAZORPAY_KEY_ID });
});

// Backwards compatible endpoint
app.get('/api/razorpay-key', (req, res) => {
  res.json({ key_id: process.env.RAZORPAY_KEY_ID });
});

// AI Improve endpoint using OpenAI
app.post('/api/ai-improve', async (req, res) => {
  try {
    const { text, field_type } = req.body;
    
    if (!text || text.trim().length < 5) {
      return res.status(400).json({ detail: 'Text too short to improve' });
    }
    
    const apiKey = process.env.OPENAI_API_KEY;
    if (!apiKey) {
      return res.status(500).json({ detail: 'OpenAI API key not configured' });
    }
    
    const prompt = "You are a professional resume writer. Improve this text for an Indian student or young professional's resume. Fix grammar, make it more professional and concise, keep the meaning intact. Return only the improved text, nothing else.";
    
    const response = await axios.post(
      'https://api.openai.com/v1/chat/completions',
      {
        model: 'gpt-4o-mini',
        messages: [
          { role: 'system', content: prompt },
          { role: 'user', content: text }
        ],
        temperature: 0.7,
        max_tokens: 500
      },
      {
        headers: {
          'Authorization': `Bearer ${apiKey}`,
          'Content-Type': 'application/json'
        },
        timeout: 30000
      }
    );
    
    if (response.data.choices && response.data.choices.length > 0) {
      const improvedText = response.data.choices[0].message?.content;
      if (improvedText) {
        return res.json({ improved_text: improvedText.trim() });
      }
    }
    
    res.status(500).json({ detail: 'Could not generate improvement' });
  } catch (error) {
    console.error('AI improve failed:', error.response?.data || error.message);
    
    if (error.response?.status === 429) {
      return res.status(429).json({ detail: 'AI service is busy. Please try again in a few seconds.' });
    }
    
    res.status(500).json({ detail: 'AI service temporarily unavailable' });
  }
});

// Create Razorpay order
app.post('/api/create-order', async (req, res) => {
  try {
    const options = {
      amount: 14900, // ₹149 in paise
      currency: 'INR',
      receipt: `resume_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`
    };
    
    const order = await razorpay.orders.create(options);
    res.json({
      order_id: order.id,
      amount: order.amount,
      currency: order.currency
    });
  } catch (error) {
    console.error('Order creation failed:', error);
    res.status(500).json({ error: error.message });
  }
});

// Template generators
function mapEducationLabel(type) {
  if (!type) return '';
  const t = String(type).toLowerCase();
  if (t === 'class10' || t === 'class_10' || t === 'class 10') return 'Class X';
  if (t === 'class12' || t === 'class_12' || t === 'class 12') return 'Class XII';
  if (t === 'ug' || t.includes('undergrad') || t.includes('undergraduate')) return 'Undergraduate';
  if (t === 'pg' || t.includes('postgrad') || t.includes('postgraduate')) return 'Postgraduate';
  if (t === 'phd') return 'PhD';
  if (t === 'diploma') return 'Diploma/ITI';
  return String(type).replace(/([a-z])([A-Z])/g, '$1 $2');
}

function getSidebarTemplate(data) {
  const photoHtml = data.photo
    ? `<img src="${data.photo}" style="width:100%;height:auto;border-radius:4px;margin-bottom:12px;" />`
    : `<div style="width:100%;aspect-ratio:3/4;background:#fff;border:2px dashed #ccc;display:flex;align-items:center;justify-content:center;margin-bottom:12px;border-radius:4px;">
        <span style="color:#666;font-size:11px;text-align:center;">Paste Photo Here</span>
      </div>`;

  const eduRows = data.education.map(edu => {
    const degree = edu.degree || mapEducationLabel(edu.type) || edu.type;
    let inst = edu.institution;
    if (edu.board) inst += ` (${edu.board})`;
    if (edu.university) inst = edu.university;
    return `<tr><td>${degree}</td><td>${inst}</td><td>${edu.year}</td><td>${edu.result}</td></tr>`;
  }).join('');

  let expHtml = '';
  if (data.hasExperience && data.experiences && data.experiences.length > 0) {
    expHtml = '<h3>Professional Experience</h3>';
    data.experiences.forEach(exp => {
      const bullets = exp.bullets.map(b => `<li>${b}</li>`).join('');
      expHtml += `<div style="margin-bottom:12px;">
        <strong>${exp.title}</strong> at ${exp.organization}<br/>
        <span style="font-size:11px;color:#666;">${exp.duration}</span>
        <ul style="margin:8px 0 0 20px;padding:0;">${bullets}</ul>
      </div>`;
    });
  }

  const skillsHtml = (data.skills || []).map(s => `<span class="tag">${s}</span>`).join('');
  const competenciesHtml = (data.competencies || []).map(c => `<span class="tag">${c}</span>`).join('');
  const languagesHtml = (data.languages || []).map(l => `<span class="tag">${l}</span>`).join('');

  let personalDetails = `<p><strong>Email:</strong> ${data.email}</p><p><strong>Phone:</strong> ${data.phone}</p><p><strong>Address:</strong> ${data.presentAddress}</p>`;
  if (data.fatherName) personalDetails += `<p><strong>Father's Name:</strong> ${data.fatherName}</p>`;
  if (data.dob) personalDetails += `<p><strong>DOB:</strong> ${data.dob}</p>`;
  if (data.bloodGroup) personalDetails += `<p><strong>Blood Group:</strong> ${data.bloodGroup}</p>`;
  if (data.category) personalDetails += `<p><strong>Category:</strong> ${data.category}</p>`;
  if (data.permanentAddress) personalDetails += `<p><strong>Permanent Address:</strong> ${data.permanentAddress}</p>`;

  let customSection = '';
  if (data.customSectionTitle && data.customSectionContent) {
    customSection = `<h3>${data.customSectionTitle}</h3><p>${data.customSectionContent}</p>`;
  }

  let certificationsHtml = '';
  if (data.certifications) {
    certificationsHtml = `<h3>Certifications</h3><p>${data.certifications}</p>`;
  }

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
:root { --accent-color: ${data.color}; }
* { margin: 0; padding: 0; box-sizing: border-box; }
body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 11px; line-height: 1.4; }
.page { width: 210mm; min-height: 297mm; display: flex; }
.sidebar { width: 70mm; background: var(--accent-color); color: #fff; padding: 15px; }
.sidebar h3 { font-size: 12px; margin: 15px 0 8px; border-bottom: 1px solid rgba(255,255,255,0.3); padding-bottom: 4px; }
.sidebar p { margin: 4px 0; font-size: 10px; }
.main { flex: 1; padding: 20px; }
.main h1 { font-size: 22px; color: var(--accent-color); margin-bottom: 2px; }
.main h2 { font-size: 13px; color: #444; margin-bottom: 15px; font-weight: normal; }
.main h3 { font-size: 13px; color: var(--accent-color); margin: 18px 0 8px; border-bottom: 2px solid var(--accent-color); padding-bottom: 4px; }
table { width: 100%; border-collapse: collapse; font-size: 10px; margin: 8px 0; }
th, td { border: 1px solid #ddd; padding: 6px 8px; text-align: left; }
th { background: var(--accent-color); color: #fff; }
.tag { display: inline-block; background: rgba(255,255,255,0.2); padding: 3px 8px; margin: 2px; border-radius: 3px; font-size: 10px; }
.main .tag { background: #f0f0f0; color: #333; }
.footer { position: fixed; bottom: 8mm; left: 0; right: 0; text-align: center; font-size: 8px; color: #999; }
ul { margin-left: 15px; }
li { margin: 3px 0; }
</style>
</head>
<body>
<div class="page">
  <div class="sidebar">
    ${photoHtml}
    <h3>Contact</h3>
    ${personalDetails}
    <h3>Skills</h3>
    <div>${skillsHtml}</div>
    <h3>Languages</h3>
    <div>${languagesHtml}</div>
    <h3>Competencies</h3>
    <div>${competenciesHtml}</div>
  </div>
  <div class="main">
    <h1>${data.fullName}</h1>
    <h2>${data.title}</h2>
    <h3>Career Objective</h3>
    <p>${data.careerObjective}</p>
    ${expHtml}
    <h3>Education</h3>
    <table>
      <tr><th>Degree/Class</th><th>Institution/Board</th><th>Year</th><th>Result</th></tr>
      ${eduRows}
    </table>
    ${certificationsHtml}
    ${customSection}
  </div>
</div>
<div class="footer">Prepared by Dawnlit Education · dawnliteducation.in</div>
</body>
</html>`;
}

function getClassicTemplate(data) {
  const photoHtml = data.photo
    ? `<img src="${data.photo}" style="width:80px;height:100px;object-fit:cover;border-radius:4px;" />`
    : `<div style="width:80px;height:100px;background:#f5f5f5;border:2px dashed #ccc;display:flex;align-items:center;justify-content:center;border-radius:4px;">
        <span style="color:#666;font-size:9px;text-align:center;">Paste<br/>Photo<br/>Here</span>
      </div>`;

  const eduRows = data.education.map(edu => {
    const degree = edu.degree || mapEducationLabel(edu.type) || edu.type;
    let inst = edu.institution;
    if (edu.board) inst += ` (${edu.board})`;
    if (edu.university) inst = edu.university;
    return `<tr><td>${degree}</td><td>${inst}</td><td>${edu.year}</td><td>${edu.result}</td></tr>`;
  }).join('');

  let expHtml = '';
  if (data.hasExperience && data.experiences && data.experiences.length > 0) {
    expHtml = '<h3>Professional Experience</h3>';
    data.experiences.forEach(exp => {
      const bullets = exp.bullets.map(b => `<li>${b}</li>`).join('');
      expHtml += `<div style="margin-bottom:12px;">
        <strong>${exp.title}</strong> — ${exp.organization}<br/>
        <span style="font-size:10px;color:#666;">${exp.duration}</span>
        <ul style="margin:6px 0 0 18px;padding:0;">${bullets}</ul>
      </div>`;
    });
  }

  const skillsHtml = (data.skills || []).map(s => `<span class="tag">${s}</span>`).join('');
  const languagesHtml = (data.languages || []).map(l => `<span class="tag">${l}</span>`).join('');

  let personalInfo = '';
  if (data.fatherName) personalInfo += `<span>Father: ${data.fatherName}</span> | `;
  if (data.dob) personalInfo += `<span>DOB: ${data.dob}</span> | `;
  if (data.bloodGroup) personalInfo += `<span>Blood: ${data.bloodGroup}</span> | `;
  if (data.category) personalInfo += `<span>Category: ${data.category}</span>`;

  let customSection = '';
  if (data.customSectionTitle && data.customSectionContent) {
    customSection = `<h3>${data.customSectionTitle}</h3><p>${data.customSectionContent}</p>`;
  }

  let certificationsHtml = '';
  if (data.certifications) {
    certificationsHtml = `<h3>Certifications</h3><p>${data.certifications}</p>`;
  }

  let achievementsHtml = '';
  if (data.competencies && data.competencies.length > 0) {
    const compHtml = data.competencies.map(c => `<li>${c}</li>`).join('');
    achievementsHtml = `<h3>Key Competencies</h3><ul>${compHtml}</ul>`;
  }

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
:root { --accent-color: ${data.color}; }
* { margin: 0; padding: 0; box-sizing: border-box; }
body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 11px; line-height: 1.5; padding: 15mm; }
.page { width: 210mm; min-height: 297mm; }
.header { display: flex; gap: 20px; align-items: flex-start; padding-bottom: 15px; border-bottom: 2px solid var(--accent-color); margin-bottom: 15px; }
.header-info { flex: 1; }
.header h1 { font-size: 24px; color: var(--accent-color); }
.header h2 { font-size: 13px; color: #555; font-weight: normal; margin: 4px 0; }
.contact { font-size: 10px; color: #666; margin-top: 8px; }
.contact span { margin-right: 15px; }
h3 { font-size: 13px; color: var(--accent-color); margin: 15px 0 8px; border-bottom: 1px solid #ddd; padding-bottom: 4px; }
table { width: 100%; border-collapse: collapse; font-size: 10px; margin: 8px 0; }
th, td { border: 1px solid #ddd; padding: 6px 8px; text-align: left; }
th { background: var(--accent-color); color: #fff; }
.tag { display: inline-block; background: #f0f0f0; padding: 3px 8px; margin: 2px; border-radius: 3px; font-size: 10px; }
.footer { position: fixed; bottom: 8mm; left: 0; right: 0; text-align: center; font-size: 8px; color: #999; }
ul { margin-left: 18px; }
li { margin: 3px 0; }
</style>
</head>
<body>
<div class="page">
  <div class="header">
    ${photoHtml}
    <div class="header-info">
      <h1>${data.fullName}</h1>
      <h2>${data.title}</h2>
      <div class="contact">
        <span>${data.email}</span>
        <span>${data.phone}</span>
        <span>${data.presentAddress}</span>
      </div>
      <div class="contact" style="margin-top:4px;">${personalInfo}</div>
    </div>
  </div>
  
  <h3>Career Objective</h3>
  <p>${data.careerObjective}</p>
  
  ${expHtml}
  
  <h3>Education</h3>
  <table>
    <tr><th>Degree/Class</th><th>Institution/Board</th><th>Year</th><th>Result</th></tr>
    ${eduRows}
  </table>
  
  <h3>Skills</h3>
  <div>${skillsHtml}</div>
  
  <h3>Languages</h3>
  <div>${languagesHtml}</div>
  
  ${achievementsHtml}
  ${certificationsHtml}
  ${customSection}
</div>
<div class="footer">Prepared by Dawnlit Education · dawnliteducation.in</div>
</body>
</html>`;
}

function getModernTemplate(data) {
  const photoHtml = data.photo
    ? `<img src="${data.photo}" style="width:70px;height:70px;object-fit:cover;border-radius:50%;border:3px solid #fff;" />`
    : `<div style="width:70px;height:70px;background:rgba(255,255,255,0.2);border:2px dashed rgba(255,255,255,0.5);display:flex;align-items:center;justify-content:center;border-radius:50%;">
        <span style="color:rgba(255,255,255,0.7);font-size:9px;">Photo</span>
      </div>`;

  const eduRows = data.education.map(edu => {
    const degree = edu.degree || mapEducationLabel(edu.type) || edu.type;
    let inst = edu.institution;
    if (edu.board) inst += ` (${edu.board})`;
    if (edu.university) inst = edu.university;
    return `<tr><td>${degree}</td><td>${inst}</td><td>${edu.year}</td><td>${edu.result}</td></tr>`;
  }).join('');

  let expHtml = '';
  if (data.hasExperience && data.experiences && data.experiences.length > 0) {
    expHtml = '<div class="section"><h3>Professional Experience</h3>';
    data.experiences.forEach(exp => {
      const bullets = exp.bullets.map(b => `<li>${b}</li>`).join('');
      expHtml += `<div style="margin-bottom:12px;">
        <strong>${exp.title}</strong> — ${exp.organization}<br/>
        <span style="font-size:10px;color:#666;">${exp.duration}</span>
        <ul style="margin:6px 0 0 18px;padding:0;">${bullets}</ul>
      </div>`;
    });
    expHtml += '</div>';
  }

  const skillsHtml = (data.skills || []).map(s => `<span class="tag">${s}</span>`).join('');
  const competenciesHtml = (data.competencies || []).map(c => `<span class="tag">${c}</span>`).join('');
  const languagesHtml = (data.languages || []).map(l => `<span class="tag">${l}</span>`).join('');

  let personalInfo = `<p>Email: ${data.email} | Phone: ${data.phone}</p><p>Address: ${data.presentAddress}</p>`;
  if (data.permanentAddress) personalInfo += `<p>Permanent: ${data.permanentAddress}</p>`;
  let extraInfo = '';
  if (data.fatherName) extraInfo += `Father: ${data.fatherName} | `;
  if (data.dob) extraInfo += `DOB: ${data.dob} | `;
  if (data.bloodGroup) extraInfo += `Blood: ${data.bloodGroup} | `;
  if (data.category) extraInfo += `Category: ${data.category}`;
  if (extraInfo) personalInfo += `<p>${extraInfo}</p>`;

  let customSection = '';
  if (data.customSectionTitle && data.customSectionContent) {
    customSection = `<div class="section"><h3>${data.customSectionTitle}</h3><p>${data.customSectionContent}</p></div>`;
  }

  let certificationsHtml = '';
  if (data.certifications) {
    certificationsHtml = `<div class="section"><h3>Certifications</h3><p>${data.certifications}</p></div>`;
  }

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
:root { --accent-color: ${data.color}; }
* { margin: 0; padding: 0; box-sizing: border-box; }
body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 11px; line-height: 1.5; }
.page { width: 210mm; min-height: 297mm; }
.header { background: var(--accent-color); color: #fff; padding: 20px 25px; display: flex; align-items: center; gap: 20px; }
.header-text h1 { font-size: 26px; margin-bottom: 4px; }
.header-text h2 { font-size: 12px; font-weight: normal; opacity: 0.9; }
.header-contact { font-size: 10px; margin-top: 8px; opacity: 0.85; }
.content { padding: 20px 25px; }
.section { margin-bottom: 15px; }
.section h3 { font-size: 13px; color: var(--accent-color); margin-bottom: 8px; padding-left: 10px; border-left: 3px solid var(--accent-color); }
table { width: 100%; border-collapse: collapse; font-size: 10px; margin: 8px 0; }
th, td { border: 1px solid #ddd; padding: 6px 8px; text-align: left; }
th { background: var(--accent-color); color: #fff; }
.tag { display: inline-block; background: #f0f0f0; padding: 3px 8px; margin: 2px; border-radius: 3px; font-size: 10px; }
.footer { position: fixed; bottom: 8mm; left: 0; right: 0; text-align: center; font-size: 8px; color: #999; }
ul { margin-left: 18px; }
li { margin: 3px 0; }
.two-col { display: flex; gap: 30px; }
.two-col > div { flex: 1; }
</style>
</head>
<body>
<div class="page">
  <div class="header">
    ${photoHtml}
    <div class="header-text">
      <h1>${data.fullName}</h1>
      <h2>${data.title}</h2>
      <div class="header-contact">${data.email} | ${data.phone} | ${data.presentAddress}</div>
    </div>
  </div>
  
  <div class="content">
    <div class="section">
      <h3>Career Objective</h3>
      <p>${data.careerObjective}</p>
    </div>
    
    ${expHtml}
    
    <div class="section">
      <h3>Education</h3>
      <table>
        <tr><th>Degree/Class</th><th>Institution/Board</th><th>Year</th><th>Result</th></tr>
        ${eduRows}
      </table>
    </div>
    
    <div class="two-col">
      <div class="section">
        <h3>Skills</h3>
        <div>${skillsHtml}</div>
      </div>
      <div class="section">
        <h3>Languages</h3>
        <div>${languagesHtml}</div>
      </div>
    </div>
    
    <div class="section">
      <h3>Competencies</h3>
      <div>${competenciesHtml}</div>
    </div>
    
    ${certificationsHtml}
    ${customSection}
  </div>
</div>
<div class="footer">Prepared by Dawnlit Education · dawnliteducation.in</div>
</body>
</html>`;
}

// Generate DOCX
async function generateDocx(data) {
  const children = [];
  
  // Header
  children.push(new Paragraph({
    children: [new TextRun({ text: data.fullName, bold: true, size: 36 })],
    alignment: AlignmentType.CENTER
  }));
  children.push(new Paragraph({
    children: [new TextRun({ text: data.title, size: 24, color: '666666' })],
    alignment: AlignmentType.CENTER
  }));
  children.push(new Paragraph({
    children: [new TextRun({ text: `${data.email} | ${data.phone} | ${data.presentAddress}`, size: 20 })],
    alignment: AlignmentType.CENTER
  }));
  children.push(new Paragraph({ text: '' }));

  // Career Objective
  children.push(new Paragraph({
    children: [new TextRun({ text: 'Career Objective', bold: true, size: 26 })]
  }));
  children.push(new Paragraph({
    children: [new TextRun({ text: data.careerObjective, size: 22 })]
  }));
  children.push(new Paragraph({ text: '' }));

  // Experience
  if (data.hasExperience && data.experiences && data.experiences.length > 0) {
    children.push(new Paragraph({
      children: [new TextRun({ text: 'Professional Experience', bold: true, size: 26 })]
    }));
    data.experiences.forEach(exp => {
      children.push(new Paragraph({
        children: [
          new TextRun({ text: exp.title, bold: true, size: 22 }),
          new TextRun({ text: ` at ${exp.organization}`, size: 22 }),
          new TextRun({ text: ` (${exp.duration})`, size: 20, italics: true })
        ]
      }));
      exp.bullets.forEach(bullet => {
        children.push(new Paragraph({
          children: [new TextRun({ text: `• ${bullet}`, size: 20 })],
          indent: { left: 720 }
        }));
      });
    });
    children.push(new Paragraph({ text: '' }));
  }

  // Education
  children.push(new Paragraph({
    children: [new TextRun({ text: 'Education', bold: true, size: 26 })]
  }));
  
  const eduTableRows = [
    new TableRow({
      children: [
        new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Degree/Class', bold: true })] })] }),
        new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Institution', bold: true })] })] }),
        new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Year', bold: true })] })] }),
        new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Result', bold: true })] })] })
      ]
    })
  ];
  
  data.education.forEach(edu => {
    const degree = edu.degree || mapEducationLabel(edu.type) || edu.type;
    let inst = edu.institution;
    if (edu.board) inst += ` (${edu.board})`;
    if (edu.university) inst = edu.university;
    
    eduTableRows.push(new TableRow({
      children: [
        new TableCell({ children: [new Paragraph({ text: degree })] }),
        new TableCell({ children: [new Paragraph({ text: inst })] }),
        new TableCell({ children: [new Paragraph({ text: edu.year })] }),
        new TableCell({ children: [new Paragraph({ text: edu.result })] })
      ]
    }));
  });
  
  children.push(new Table({ rows: eduTableRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
  children.push(new Paragraph({ text: '' }));

  // Skills
  if (data.skills && data.skills.length > 0) {
    children.push(new Paragraph({
      children: [new TextRun({ text: 'Skills', bold: true, size: 26 })]
    }));
    children.push(new Paragraph({
      children: [new TextRun({ text: data.skills.join(' • '), size: 20 })]
    }));
    children.push(new Paragraph({ text: '' }));
  }

  // Languages
  if (data.languages && data.languages.length > 0) {
    children.push(new Paragraph({
      children: [new TextRun({ text: 'Languages', bold: true, size: 26 })]
    }));
    children.push(new Paragraph({
      children: [new TextRun({ text: data.languages.join(' • '), size: 20 })]
    }));
    children.push(new Paragraph({ text: '' }));
  }

  // Competencies
  if (data.competencies && data.competencies.length > 0) {
    children.push(new Paragraph({
      children: [new TextRun({ text: 'Key Competencies', bold: true, size: 26 })]
    }));
    children.push(new Paragraph({
      children: [new TextRun({ text: data.competencies.join(' • '), size: 20 })]
    }));
    children.push(new Paragraph({ text: '' }));
  }

  // Footer
  children.push(new Paragraph({ text: '' }));
  children.push(new Paragraph({
    children: [new TextRun({ text: 'Prepared by Dawnlit Education · dawnliteducation.in', size: 16, color: '999999' })],
    alignment: AlignmentType.CENTER
  }));

  const doc = new Document({
    sections: [{
      children: children
    }]
  });

  return await Packer.toBuffer(doc);
}

// Generate resume
app.post('/api/generate', async (req, res) => {
  try {
    const data = req.body;
    
    // Select template
    let html;
    switch (data.template) {
      case 'sidebar':
        html = getSidebarTemplate(data);
        break;
      case 'classic':
        html = getClassicTemplate(data);
        break;
      default:
        html = getModernTemplate(data);
    }

    // Generate PDF via Gotenberg
    if (!process.env.GOTENBERG_URL) {
      return res.status(500).json({ error: 'GOTENBERG_URL not configured. Set GOTENBERG_URL to enable PDF generation.' });
    }

    const formData = new FormData();
    formData.append('files', Buffer.from(html), {
      filename: 'index.html',
      contentType: 'text/html'
    });
    formData.append('paperWidth', '8.27');
    formData.append('paperHeight', '11.69');
    formData.append('marginTop', '0');
    formData.append('marginBottom', '0');
    formData.append('marginLeft', '0');
    formData.append('marginRight', '0');

    const gotenbergUrl = process.env.GOTENBERG_URL;
    const pdfResponse = await axios.post(
      `${gotenbergUrl}/forms/chromium/convert/html`,
      formData,
      {
        headers: formData.getHeaders(),
        responseType: 'arraybuffer',
        timeout: 30000
      }
    );

    const pdfBase64 = Buffer.from(pdfResponse.data).toString('base64');

    // Generate DOCX
    const docxBuffer = await generateDocx(data);
    const docxBase64 = docxBuffer.toString('base64');

    res.json({ pdfBase64, docxBase64 });
  } catch (error) {
    console.error('Resume generation failed:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// Verify payment
app.post('/api/verify-payment', (req, res) => {
  try {
    const { razorpay_order_id, razorpay_payment_id, razorpay_signature } = req.body;
    
    const crypto = require('crypto');
    const generated_signature = crypto
      .createHmac('sha256', process.env.RAZORPAY_KEY_SECRET)
      .update(razorpay_order_id + '|' + razorpay_payment_id)
      .digest('hex');

    if (generated_signature === razorpay_signature) {
      res.json({ verified: true });
    } else {
      res.status(400).json({ verified: false, error: 'Invalid signature' });
    }
  } catch (error) {
    console.error('Payment verification failed:', error);
    res.status(400).json({ verified: false, error: error.message });
  }
});

// Catch-all route for React SPA
app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Dawnlit Resume Builder running on port ${PORT}`);
});
