/* ============================================================
   TorneioPro - app.js
   All client-side JavaScript (modals, AJAX, bracket enhancements)
   ============================================================ */

document.addEventListener('DOMContentLoaded', () => {
  // ============================================================
  // Modal handling (Bootstrap-like data-bs-* attributes)
  // ============================================================
  document.querySelectorAll('[data-bs-toggle="modal"]').forEach(trigger => {
    trigger.addEventListener('click', e => {
      e.preventDefault();
      const targetId = trigger.dataset.bsTarget;
      if (!targetId) return;
      const modal = document.querySelector(targetId);
      if (modal) {
        modal.classList.add('show');
        modal.style.display = 'flex';
        document.body.style.overflow = 'hidden';
        // Focus first input
        const input = modal.querySelector('input, select, textarea');
        if (input) setTimeout(() => input.focus(), 100);
      }
    });
  });

  document.querySelectorAll('[data-bs-dismiss="modal"]').forEach(btn => {
    btn.addEventListener('click', () => {
      const modal = btn.closest('.modal');
      if (modal) closeModal(modal);
    });
  });

  // Close modal on backdrop click
  document.querySelectorAll('.modal').forEach(modal => {
    modal.addEventListener('click', e => {
      if (e.target === modal) closeModal(modal);
    });
  });

  // Close modal on Escape key
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') {
      document.querySelectorAll('.modal.show').forEach(closeModal);
    }
  });

  function closeModal(modal) {
    modal.classList.remove('show');
    modal.style.display = 'none';
    document.body.style.overflow = '';
  }

  // ============================================================
  // Form confirmation for destructive actions
  // ============================================================
  document.querySelectorAll('form[data-confirm]').forEach(form => {
    form.addEventListener('submit', e => {
      const msg = form.dataset.confirm;
      if (!confirm(msg)) e.preventDefault();
    });
  });

  // ============================================================
  // Flash message auto-dismiss
  // ============================================================
  document.querySelectorAll('.flash').forEach(flash => {
    setTimeout(() => {
      flash.style.opacity = '0';
      flash.style.transform = 'translateX(100%)';
      setTimeout(() => flash.remove(), 300);
    }, 5000);
  });

  // ============================================================
  // Bracket: auto-submit score on Enter key
  // ============================================================
  document.querySelectorAll('.score-input input').forEach(input => {
    input.addEventListener('keydown', e => {
      if (e.key === 'Enter') {
        e.preventDefault();
        const matchId = input.dataset.match;
        submitScore(matchId);
      }
    });
  });

  // ============================================================
  // Team member management (AJAX)
  // ============================================================
  window.addMember = function(event, tournamentId, teamId) {
    event.preventDefault();
    const form = event.target;
    const formData = new FormData(form);
    fetch(`/tournament/${tournamentId}/team/${teamId}/member/add`, {
      method: 'POST',
      body: formData
    })
    .then(r => r.json())
    .then(data => {
      if (data.success) {
        const list = document.getElementById(`membersList${teamId}`);
        if (list) {
          const li = document.createElement('li');
          li.dataset.mid = data.member.id;
          li.innerHTML = `<span>${escapeHtml(data.member.name)} <small class="muted">(${escapeHtml(data.member.role)})</small></span><button class="btn btn-danger btn-sm" onclick="deleteMember(${tournamentId}, ${teamId}, ${data.member.id})">Remover</button>`;
          list.appendChild(li);
          form.reset();
        }
      } else {
        alert(data.error || 'Erro ao adicionar integrante');
      }
    })
    .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  window.deleteMember = function(tournamentId, teamId, memberId) {
    if (!confirm('Remover este integrante?')) return;
    const csrf = document.querySelector('input[name="csrf_token"]')?.value || '';
    const formData = new FormData();
    if (csrf) formData.append('csrf_token', csrf);
    fetch(`/tournament/${tournamentId}/team/${teamId}/member/${memberId}/delete`, { method: 'POST', body: formData })
      .then(r => r.json())
      .then(data => {
        if (data.success) {
          const li = document.querySelector(`#membersList${teamId} [data-mid="${memberId}"]`);
          if (li) li.remove();
        }
      })
      .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  // ============================================================
  // Bracket score submission
  // ============================================================
  window.submitScore = function(matchId) {
    const inputs = document.querySelectorAll(`input[data-match="${matchId}"]`);
    if (inputs.length < 2) return;
    const formData = new FormData();
    inputs.forEach((inp, idx) => {
      formData.append(`score${idx + 1}`, inp.value || 0);
    });
    // Add CSRF token
    const csrf = document.querySelector('input[name="csrf_token"]')?.value || '';
    if (csrf) formData.append('csrf_token', csrf);
    // tournament_id is in the page context - get from URL or data attribute
    const tournamentId = document.body.dataset.tournamentId || window.location.pathname.match(/\/tournament\/(\d+)/)?.[1];
    if (!tournamentId) return;
    fetch(`/tournament/${tournamentId}/match/${matchId}/score`, { method: 'POST', body: formData })
      .then(r => {
        if (r.ok) location.reload();
        else r.text().then(t => alert('Erro: ' + t));
      })
      .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  // ============================================================
  // Utility: escape HTML
  // ============================================================
  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  // ============================================================
  // Bracket visualization enhancements
  // ============================================================
  function enhanceBrackets() {
    // Add connector lines between rounds (CSS-only approach with pseudo-elements)
    // This is handled by CSS, but we can add dynamic classes here if needed
    document.querySelectorAll('.bracket-match.finished .team-slot.winner').forEach(slot => {
      slot.style.borderLeft = '3px solid var(--color-success)';
    });
  }
  enhanceBrackets();

  // ============================================================
  // Auto-focus first input in forms
  // ============================================================
  document.querySelectorAll('form:not([novalidate])').forEach(form => {
    const firstInput = form.querySelector('input:not([type="hidden"]), select, textarea');
    if (firstInput) firstInput.focus();
  });

  // ============================================================
  // Select all text on click for score inputs
  // ============================================================
  document.querySelectorAll('.score-input input').forEach(input => {
    input.addEventListener('click', function() { this.select(); });
  });

  // ============================================================
  // Keyboard navigation for bracket matches
  // ============================================================
  document.querySelectorAll('.bracket-match').forEach(match => {
    match.addEventListener('keydown', e => {
      if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
        e.preventDefault();
        const rounds = Array.from(document.querySelectorAll('.bracket-round'));
        const currentRound = match.closest('.bracket-round');
        const idx = rounds.indexOf(currentRound);
        const targetRound = rounds[idx + (e.key === 'ArrowRight' ? 1 : -1)];
        if (targetRound) {
          const firstMatch = targetRound.querySelector('.bracket-match');
          if (firstMatch) firstMatch.focus();
        }
      }
    });
    // Make focusable
    match.setAttribute('tabindex', '0');
  });
});

// ============================================================
// Image preview for URL inputs
// ============================================================
window.previewImage = function(input, previewId) {
  const img = document.getElementById(previewId);
  if (!img) return;
  if (input.value && input.value.trim()) {
    img.src = input.value.trim();
    img.style.display = 'block';
  } else {
    img.style.display = 'none';
  }
};

// ============================================================
// Global error handler for fetch
// ============================================================
window.addEventListener('unhandledrejection', e => {
  console.error('Unhandled promise rejection:', e.reason);
});