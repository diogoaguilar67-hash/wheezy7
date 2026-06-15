<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Termômetro da Segurança Psicológica</title>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/@emailjs/browser@3/dist/email.min.js"></script>

    <style>
        :root {
            --primary: #3498db;
            --secondary: #9b59b6;
            --background: #f5f7fa;
            --text: #2c3e50;
        }
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background-color: var(--background);
            color: var(--text);
            display: flex;
            justify-content: center;
            align-items: center;
            min-height: 100vh;
            padding: 20px;
        }
        .container {
            background: white;
            padding: 40px;
            border-radius: 12px;
            box-shadow: 0 4px 20px rgba(0,0,0,0.1);
            max-width: 600px;
            width: 100%;
            position: relative;
        }
        .progress-container {
            width: 100%;
            background: #eee;
            height: 8px;
            border-radius: 4px;
            margin-bottom: 30px;
            overflow: hidden;
        }
        .progress-bar {
            height: 100%;
            background: var(--primary);
            width: 0%;
            transition: width 0.3s ease;
        }
        .header { text-align: center; margin-bottom: 30px; }
        .header h1 { font-size: 1.8rem; color: #2c3e50; }
        .step { display: none; }
        .step.active { display: block; }
        h2 { font-size: 1.3rem; margin-bottom: 20px; color: #34495e; }
        p { margin-bottom: 15px; line-height: 1.6; }
        
        .input-group {
            margin-bottom: 20px;
            text-align: left;
        }
        .input-group label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
            color: #34495e;
        }
        .input-group input {
            width: 100%;
            padding: 12px;
            border: 2px solid #e2e8f0;
            border-radius: 8px;
            font-size: 1rem;
            transition: border-color 0.2s;
        }
        .input-group input:focus {
            border-color: var(--primary);
            outline: none;
        }

        .question-block { margin-bottom: 25px; }
        .question-title { font-weight: 600; margin-bottom: 15px; }
        .scale-group {
            display: flex;
            justify-content: space-between;
            gap: 10px;
            flex-wrap: wrap;
        }
        .radio-btn {
            flex: 1;
            min-width: 80px;
            text-align: center;
        }
        .radio-btn input { display: none; }
        .radio-btn label {
            display: block;
            padding: 10px 5px;
            background: #f8f9fa;
            border: 2px solid #e2e8f0;
            border-radius: 8px;
            cursor: pointer;
            font-weight: bold;
            transition: all 0.2s;
        }
        .radio-btn input:checked + label {
            background: var(--primary);
            color: white;
            border-color: var(--primary);
        }
        textarea {
            width: 100%;
            padding: 12px;
            border: 2px solid #e2e8f0;
            border-radius: 6px;
            resize: vertical;
            min-height: 100px;
            font-family: inherit;
        }
        .btn-container {
            display: flex;
            justify-content: space-between;
            margin-top: 20px;
        }
        button {
            padding: 12px 24px;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-weight: 600;
            font-size: 1rem;
            transition: opacity 0.3s;
        }
        button:hover { opacity: 0.9; }
        .btn-next { background: var(--primary); color: white; margin-left: auto; }
        .btn-prev { background: #95a5a6; color: white; }
        .btn-action { background: var(--secondary); color: white; margin-top: 10px; width: 100%; display: flex; align-items: center; justify-content: center; gap: 10px;}
        .btn-reload { background: #34495e; color: white; margin-top: 10px; width: 100%; display: flex; align-items: center; justify-content: center; gap: 10px; }
        .result-box {
            text-align: center;
            padding: 30px;
            border-radius: 12px;
            margin-bottom: 20px;
            color: white;
        }
        .chart-container {
            position: relative;
            height: 250px;
            width: 100%;
            margin-bottom: 20px;
        }
    </style>
</head>
<body>

<div class="container">
    <div class="progress-container"><div class="progress-bar" id="progressBar"></div></div>
    
    <div class="header">
        <h1><i class="fa-solid fa-temperature-half"></i> Termômetro da Segurança Psicológica</h1>
    </div>

    <div class="step active" id="step-0">
        <h2>Identificação e Boas-vindas</h2>
        <p>Responda com total franqueza. Para cada frase a seguir, marque a opção que melhor representa o seu dia a dia.</p>
        
        <div class="input-group">
            <label for="studentName"><i class="fa-solid fa-user"></i> Nome Completo:</label>
            <input type="text" id="studentName" placeholder="Digite seu nome completo">
        </div>

        <div class="input-group">
            <label for="studentClass"><i class="fa-solid fa-users"></i> Turma / Grupo:</label>
            <input type="text" id="studentClass" placeholder="Ex: 3º Ano B, TI-02, etc.">
        </div>

        <p><small>1 – Discordo Totalmente | 5 – Concordo Totalmente</small></p>
        <div class="btn-container">
            <button class="btn-next" onclick="validateAndStart()">Iniciar Pesquisa <i class="fa-solid fa-arrow-right"></i></button>
        </div>
    </div>

    <div class="step" id="step-1" data-questions="q1,q2,q3">
        <h2><i class="fa-solid fa-brain"></i> Bloco 1: Tolerância ao Erro e Vulnerabilidade</h2>
        <div class="question-block" data-id="q1" data-inverted="true">
            <div class="question-title">1. Se você cometer um erro nesta equipe, isso costuma ser apontado ou usado contra você no futuro?</div>
            <div class="scale-group" id="q1-scale"></div>
        </div>
        <div class="question-block" data-id="q2" data-inverted="false">
            <div class="question-title">2. É fácil e seguro admitir para o seu gestor ou colegas que você não sabe como fazer alguma tarefa?</div>
            <div class="scale-group" id="q2-scale"></div>
        </div>
        <div class="question-block" data-id="q3" data-inverted="true">
            <div class="question-title">3. Quando algo dá errado no setor, o foco principal do time é encontrar o culpado em vez de focar no aprendizado?</div>
            <div class="scale-group" id="q3-scale"></div>
        </div>
        <div class="btn-container">
            <button class="btn-prev" onclick="prevStep(0)">Anterior</button>
            <button class="btn-next" onclick="validateAndNext(1, 2)">Próximo <i class="fa-solid fa-arrow-right"></i></button>
        </div>
    </div>

    <div class="step" id="step-2" data-questions="q4,q5,q6">
        <h2><i class="fa-solid fa-handshake"></i> Bloco 2: Colaboração e Abertura</h2>
        <div class="question-block" data-id="q4" data-inverted="false">
            <div class="question-title">4. Os membros desta equipe são capazes de trazer à tona problemas, preocupações e temas difíceis sem medo de retaliação?</div>
            <div class="scale-group" id="q4-scale"></div>
        </div>
        <div class="question-block" data-id="q5" data-inverted="true">
            <div class="question-title">5. Você sente que existe um clima de competição excessiva entre as pessoas da equipe, prejudicando a ajuda mútua?</div>
            <div class="scale-group" id="q5-scale"></div>
        </div>
        <div class="question-block" data-id="q6" data-inverted="false">
            <div class="question-title">6. É seguro arriscar, apresentar novas ideias ou sugerir mudanças nos processos atuais da empresa?</div>
            <div class="scale-group" id="q6-scale"></div>
        </div>
        <div class="btn-container">
            <button class="btn-prev" onclick="prevStep(1)">Anterior</button>
            <button class="btn-next" onclick="validateAndNext(2, 3)">Próximo <i class="fa-solid fa-arrow-right"></i></button>
        </div>
    </div>

    <div class="step" id="step-3" data-questions="q7,q8">
        <h2><i class="fa-solid fa-shield-heart"></i> Bloco 3: Respeito e Valorização</h2>
        <div class="question-block" data-id="q7" data-inverted="true">
            <div class="question-title">7. As pessoas desta equipe às vezes rejeitam ou desvalorizam os outros por terem opiniões ou pensamentos diferentes?</div>
            <div class="scale-group" id="q7-scale"></div>
        </div>
        <div class="question-block" data-id="q8" data-inverted="false">
            <div class="question-title">8. Você sente que suas habilidades, talentos únicos e perspectivas são valorizados e aproveitados pela liderança?</div>
            <div class="scale-group" id="q8-scale"></div>
        </div>
        <div class="btn-container">
            <button class="btn-prev" onclick="prevStep(2)">Anterior</button>
            <button class="btn-next" onclick="validateAndNext(3, 4)">Próximo <i class="fa-solid fa-arrow-right"></i></button>
        </div>
    </div>

    <div class="step" id="step-4">
        <h2><i class="fa-solid fa-comment-dots"></i> Bloco 4: Percepções Qualitativas</h2>
        <div class="question-block">
            <div class="question-title">Em termos práticos, o que mais bloqueia ou dá medo em você na hora de dar uma ideia ou apontar um erro na empresa?</div>
            <textarea id="qa1" placeholder="Sua resposta..."></textarea>
        </div>
        <div class="question-block">
            <div class="question-title">Se você pudesse sugerir uma única mudança imediata no comportamento dos gestores para tornar o ambiente mais acolhedor, qual seria?</div>
            <textarea id="qa2" placeholder="Sua resposta..."></textarea>
        </div>
        <div class="btn-container">
            <button class="btn-prev" onclick="prevStep(3)">Anterior</button>
            <button class="btn-next" style="background-color: var(--secondary);" onclick="calculateResults()">Finalizar e Ver Resultado <i class="fa-solid fa-check"></i></button>
        </div>
    </div>

    <div class="step" id="step-5">
        <h2><i class="fa-solid fa-chart-pie"></i> Seu Resultado</h2>
        <div class="chart-container">
            <canvas id="gaugeChart"></canvas>
        </div>
        <div id="result-message" class="result-box"></div>
        <p style="text-align: center; font-weight: 600; margin-top: 20px;">"Obrigado por contribuir para um ambiente de trabalho mais seguro."</p>
        <div style="margin-top: 30px;">
            <button class="btn-action" onclick="exportPDF()"><i class="fa-solid fa-file-pdf"></i> Baixar Relatório Correto (PDF)</button>
            <button class="btn-action" style="background: #27ae60;" onclick="exportExcel()"><i class="fa-solid fa-file-excel"></i> Exportar Dados (Excel)</button>
            <button class="btn-reload" onclick="restartQuiz()"><i class="fa-solid fa-rotate-left"></i> Responder Novamente</button>
        </div>
    </div>
</div>

<script>
    const EMAILJS_PUBLIC_KEY = "RoICWrANUEU93WU2w"; 
    const EMAILJS_SERVICE_ID = "service_yxsmacw"; 
    const EMAILJS_TEMPLATE_ID = "template_default"; 

    // Inicialização segura do EmailJS contra AdBlocks
    try {
        if (typeof emailjs !== 'undefined') {
            emailjs.init(EMAILJS_PUBLIC_KEY); 
        }
    } catch (e) {
        console.warn("EmailJS bloqueado ou indisponível:", e);
    }

    const scales = ["1", "2", "3", "4", "5"];
    const labels = ["Discordo", "Parcial", "Neutro", "Parcial", "Concordo"];
    
    document.querySelectorAll('.scale-group').forEach(group => {
        const qId = group.parentElement.getAttribute('data-id');
        let html = '';
        for(let i=0; i<5; i++) {
            html += `
            <div class="radio-btn">
                <input type="radio" name="${qId}" id="${qId}_${scales[i]}" value="${scales[i]}">
                <label for="${qId}_${scales[i]}">${scales[i]}<br><small style="font-size:0.6rem; font-weight:normal;">${labels[i]}</small></label>
            </div>`;
        }
        group.innerHTML = html;
    });

    function validateAndStart() {
        try {
            const name = document.getElementById('studentName').value.trim();
            const classRoom = document.getElementById('studentClass').value.trim();
            if(!name || !classRoom) {
                alert("Por favor, preencha o seu Nome e a sua Turma antes de começar!");
                return;
            }
            nextStep(1);
        } catch (e) {
            nextStep(1); // Força avanço em caso de falha mecânica
        }
    }

    function validateAndNext(currentStep, nextStepNum) {
        try {
            const currentStepDiv = document.getElementById('step-' + currentStep);
            const questionsList = currentStepDiv.getAttribute('data-questions').split(',');
            
            for (let qId of questionsList) {
                const checked = document.querySelector(`input[name="${qId.trim()}"]:checked`);
                if (!checked) {
                    alert("Por favor, responda todas as questões desta tela antes de avançar!");
                    return;
                }
            }
            nextStep(nextStepNum);
        } catch (e) {
            nextStep(nextStepNum); // Força avanço (Garante que nunca trave)
        }
    }

    const totalSteps = 5;
    function updateProgress(step) {
        const pb = document.getElementById('progressBar');
        if(pb) {
            const percent = (step / totalSteps) * 100;
            pb.style.width = percent + '%';
        }
    }

    function nextStep(step) {
        document.querySelectorAll('.step').forEach(el => el.classList.remove('active'));
        const nextStepDiv = document.getElementById('step-' + step);
        if (nextStepDiv) {
            nextStepDiv.classList.add('active');
            updateProgress(step);
        }
    }

    function prevStep(step) {
        document.querySelectorAll('.step').forEach(el => el.classList.remove('active'));
        const prevStepDiv = document.getElementById('step-' + step);
        if (prevStepDiv) {
            prevStepDiv.classList.add('active');
            updateProgress(step);
        }
    }

    let finalScore = 0;
    let gaugeChart = null;
    let textClassification = "";

    function calculateResults() {
        try {
            finalScore = 0;
            const questions = document.querySelectorAll('.question-block[data-id]');
            for (let q of questions) {
                const id = q.getAttribute('data-id');
                const selected = document.querySelector(`input[name="${id}"]:checked`);
                const val = selected ? parseInt(selected.value) : 3;
                const inverted = q.getAttribute('data-inverted') === 'true';
                finalScore += inverted ? (6 - val) : val;
            }
            renderResult(finalScore);
            sendEmailReport(finalScore); 
            nextStep(5);
        } catch (e) {
            nextStep(5);
        }
    }

    function renderResult(score) {
        const resultBox = document.getElementById('result-message');
        let color;

        if(score >= 8 && score <= 20) {
            color = '#e74c3c';
            textClassification = "Ambiente Crítico: Sua percepção indica um ambiente com baixa segurança psicológica. Existem sinais de medo, dificuldade para expor opiniões e receio de cometer erros.";
        } else if(score >= 21 && score <= 30) {
            color = '#f1c40f';
            textClassification = "Ambiente em Desenvolvimento: Sua equipe apresenta características positivas, mas ainda existem barreiras que podem dificultar a colaboração plena.";
        } else {
            color = '#2ecc71';
            textClassification = "Ambiente Saudável: Sua percepção indica um ambiente com forte segurança psicológica. As pessoas tendem a se sentir respeitadas, ouvidas e seguras.";
        }

        if(resultBox) {
            resultBox.style.backgroundColor = color;
            resultBox.innerHTML = `<h3>Pontuação: ${score}/40</h3><p style="color:white; margin:0; font-size:0.9rem; margin-top:5px;">${textClassification}</p>`;
        }
        drawGauge(score, color);
    }

    function drawGauge(score, color) {
        const canvasEl = document.getElementById('gaugeChart');
        if(!canvasEl) return;
        const ctx = canvasEl.getContext('2d');
        if(gaugeChart) gaugeChart.destroy();
        const percent = ((score - 8) / 32) * 100;
        gaugeChart = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels: ['Pontuação', 'Restante'],
                datasets: [{ data: [percent, 100 - percent], backgroundColor: [color, '#e0e0e0'], borderWidth: 0 }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                rotation: -90,
                circumference: 180,
                cutout: '75%',
                plugins: { legend: { display: false }, tooltip: { enabled: false } }
            }
        });
    }

    function sendEmailReport(score) {
        try {
            if (typeof emailjs !== 'undefined') {
                const templateParams = {
                    to_email: 'diogoaguilar67@gmail.com',
                    student_name: document.getElementById('studentName').value,
                    student_class: document.getElementById('studentClass').value,
                    score: score,
                    feedback_1: document.getElementById('qa1').value || "Não respondido",
                    feedback_2: document.getElementById('qa2').value || "Não respondido"
                };
                emailjs.send(EMAILJS_SERVICE_ID, EMAILJS_TEMPLATE_ID, templateParams);
            }
        } catch (e) {
            console.error("Erro ao disparar e-mail:", e);
        }
    }

    function restartQuiz() {
        document.querySelectorAll('input[type="radio"]').forEach(radio => radio.checked = false);
        document.getElementById('qa1').value = "";
        document.getElementById('qa2').value = "";
        document.getElementById('studentName').value = "";
        document.getElementById('studentClass').value = "";
        finalScore = 0;
        if(gaugeChart) gaugeChart.destroy();
        nextStep(0);
    }

    function exportPDF() {
        const name = document.getElementById('studentName').value || "Não informado";
        const classRoom = document.getElementById('studentClass').value || "Não informada";
        
        let reportHTML = `
            <div style="font-family: 'Segoe UI', Arial, sans-serif; padding: 40px; color: #2c3e50; line-height: 1.6;">
                <div style="text-align: center; border-bottom: 3px solid #3498db; padding-bottom: 15px; margin-bottom: 30px;">
                    <h1 style="margin: 0; color: #2c3e50; font-size: 24px;">Relatório de Desempenho</h1>
                    <p style="margin: 5px 0 0 0; color: #7f8c8d; font-size: 14px;">Termômetro da Segurança Psicológica</p>
                </div>
                
                <div style="background: #f8f9fa; padding: 20px; border-radius: 8px; border-left: 5px solid #3498db; margin-bottom: 30px; font-size: 15px;">
                    <p style="margin: 0 0 8px 0;"><strong>Nome do Aluno:</strong> ${name}</p>
                    <p style="margin: 0 0 8px 0;"><strong>Turma / Grupo:</strong> ${classRoom}</p>
                    <p style="margin: 0;"><strong>Data de Conclusão:</strong> ${new Date().toLocaleDateString('pt-BR')}</p>
                </div>
                
                <div style="background: #f1f2f6; padding: 25px; border-radius: 8px; text-align: center; margin-bottom: 35px;">
                    <h2 style="margin: 0 0 10px 0; color: #2c3e50; font-size: 22px;">Pontuação Final: ${finalScore} de 40</h2>
                    <p style="margin: 0; font-weight: bold; color: #34495e; font-size: 14px;">${textClassification}</p>
                </div>
                
                <h3 style="color: #2c3e50; border-bottom: 2px solid #bdc3c7; padding-bottom: 5px; margin-bottom: 15px; font-size: 16px;">Gabarito das Questões</h3>
                <table style="width: 100%; border-collapse: collapse; margin-bottom: 35px; font-size: 13px;">
                    <thead>
                        <tr style="background-color: #3498db; color: white; text-align: left;">
                            <th style="padding: 12px; border: 1px solid #dcdde1;">Questão Avaliada</th>
                            <th style="padding: 12px; border: 1px solid #dcdde1; text-align: center; width: 120px;">Nota (1 a 5)</th>
                        </tr>
                    </thead>
                    <tbody>
        `;
        
        document.querySelectorAll('.question-block[data-id]').forEach(q => {
            const id = q.getAttribute('data-id');
            const text = q.querySelector('.question-title').innerText;
            const radioSel = document.querySelector(`input[name="${id}"]:checked`);
            const val = radioSel ? radioSel.value : "3";
            
            reportHTML += `
                <tr style="background: #ffffff;">
                    <td style="padding: 12px; border: 1px solid #dcdde1; color: #333;">${text}</td>
                    <td style="padding: 12px; border: 1px solid #dcdde1; text-align: center; font-weight: bold; color: #2980b9; font-size: 15px;">${val}</td>
                </tr>
            `;
        });
        
        const ans1 = document.getElementById('qa1').value || "Não respondido.";
        const ans2 = document.getElementById('qa2').value || "Não respondido.";
        
        reportHTML += `
                    </tbody>
                </table>
                
                <h3 style="color: #2c3e50; border-bottom: 2px solid #bdc3c7; padding-bottom: 5px; margin-bottom: 15px; font-size: 16px;">Percepções Qualitativas</h3>
                <div style="margin-bottom: 20px; background: #fafafa; padding: 15px; border-radius: 6px; border: 1px solid #eee;">
                    <p style="margin: 0 0 8px 0; font-weight: bold; color: #34495e; font-size: 13px;">O que mais bloqueia ou dá medo em você na hora de dar uma ideia ou apontar um erro?</p>
                    <p style="margin: 0; font-style: italic; color: #555; font-size: 13px;">"${ans1}"</p>
                </div>
                <div style="background: #fafafa; padding: 15px; border-radius: 6px; border: 1px solid #eee;">
                    <p style="margin: 0 0 8px 0; font-weight: bold; color: #34495e; font-size: 13px;">Sugestão de mudança imediata no comportamento dos gestores:</p>
                    <p style="margin: 0; font-style: italic; color: #555; font-size: 13px;">"${ans2}"</p>
                </div>
            </div>
        `;
        
        const tempDiv = document.createElement('div');
        tempDiv.innerHTML = reportHTML;
        
        const opt = {
            margin:       0.4,
            filename:     `Relatorio_Seguranca_Psicologica_${name.replace(/\s+/g, '_')}.pdf`,
            image:        { type: 'jpeg', quality: 0.98 },
            html2canvas:  { scale: 2, logging: false },
            jsPDF:        { unit: 'in', format: 'a4', orientation: 'portrait' }
        };
        
        html2pdf().set(opt).from(tempDiv).save();
    }

    function exportExcel() {
        const data = [
            ["DADOS DO ALUNO"],
            ["Nome", document.getElementById('studentName').value || "Não informado"],
            ["Turma", document.getElementById('studentClass').value || "Não informada"],
            ["Data", new Date().toLocaleDateString('pt-BR')],
            [],
            ["Pergunta", "Resposta (1 a 5)", "Invertida?"]
        ];
        document.querySelectorAll('.question-block[data-id]').forEach(q => {
            const id = q.getAttribute('data-id');
            const text = q.querySelector('.question-title').innerText;
            const inverted = q.getAttribute('data-inverted') === 'true' ? "Sim" : "Não";
            const radioSel = document.querySelector(`input[name="${id}"]:checked`);
            const val = radioSel ? radioSel.value : "3";
            data.push([text, val, inverted]);
        });
        data.push([], ["PERCEPÇÕES QUALITATIVAS"]);
        data.push(["Bloqueios/Medos", document.getElementById('qa1').value || "Em branco"]);
        data.push(["Sugestão para Gestores", document.getElementById('qa2').value || "Em branco"]);
        data.push(["PONTUAÇÃO FINAL", finalScore]);

        const ws = XLSX.utils.aoa_to_sheet(data);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Resultados");
        XLSX.writeFile(wb, `Pesquisa_Seguranca_${document.getElementById('studentName').value}.xlsx`);
    }
</script>
</body>
</html>
