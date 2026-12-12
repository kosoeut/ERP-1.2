import { USE_FIREBASE, auth, firebaseConfig } from '../config/firebase-config.js';
import { initializeApp, deleteApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import {
  getAuth, signInWithEmailAndPassword, createUserWithEmailAndPassword,
  signOut, onAuthStateChanged, sendPasswordResetEmail,
  setPersistence, browserLocalPersistence
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

export const Auth = {
  // Granular Financial Visibility Guards (#10)
  canViewCost() {
    const u = window.ERP?.currentEmployee;
    if (!u) return false;
    return (u.permissions || []).includes('all') || u.viewCostPrice === true;
  },
  canViewPnL() {
    const u = window.ERP?.currentEmployee;
    if (!u) return false;
    return (u.permissions || []).includes('all') || u.viewPnL === true;
  },
  canViewMargin() {
    const u = window.ERP?.currentEmployee;
    if (!u) return false;
    return (u.permissions || []).includes('all') || u.viewGPMargin === true;
  },

  // Create Firebase Auth Login for New Employee WITHOUT signing out Admin (#3)
  async createEmployeeLogin(email, password) {
    if (!email || !password || password.length < 6) {
      throw new Error('Password must be at least 6 characters');
    }
    if (!USE_FIREBASE) {
      return { ok: true, mode: 'demo', message: 'Demo login credentials saved' };
    }
    const secAppName = `SecondaryCreator_${Date.now()}`;
    const secApp = initializeApp(firebaseConfig, secAppName);
    const secAuth = getAuth(secApp);
    try {
      const cred = await createUserWithEmailAndPassword(secAuth, email, password);
      await signOut(secAuth);
      await deleteApp(secApp);
      return { ok: true, uid: cred.user.uid, mode: 'firebase' };
    } catch (err) {
      await deleteApp(secApp).catch(() => {});
      throw err;
    }
  },

  async resolveUserByEmail(email) {
    const users = await DB.getAll('employees');
    const matched = users.find(u => (u.email || '').toLowerCase() === (email || '').toLowerCase());
    if (matched) {
      if (matched.active === false) throw new Error('Account is deactivated by administrator');
      return matched;
    }
    return users[0] || {
      id: 'e_admin', name: email || 'Admin', email, tier: 'Owner / Admin',
      commissionPct: 0, active: true, canEditDelete: true,
      viewCostPrice: true, viewPnL: true, viewGPMargin: true, permissions: ['all']
    };
  },

  async init(onReady) {
    const screen = document.getElementById('auth-screen');
    const form = document.getElementById('login-form');
    const demoBox = document.getElementById('demo-login-hint');
    const resetBtn = document.getElementById('btn-reset-pw');

    if (!USE_FIREBASE && demoBox) demoBox.classList.remove('hidden');

    // Enforce Persistent Local Session to prevent unexpected idle logouts (#14)
    if (USE_FIREBASE && auth) {
      await setPersistence(auth, browserLocalPersistence).catch(() => {});
    }

    let initialized = false;
    const bootUser = (user) => {
      screen.classList.add('hidden');
      if (!initialized) {
        initialized = true;
        onReady(user);
      } else {
        window.ERP.currentEmployee = user;
        window.ERP.reloadHeader?.();
      }
    };

    form.onsubmit = async (e) => {
      e.preventDefault();
      const email = document.getElementById('login-email').value.trim();
      const password = document.getElementById('login-password').value;

      if (USE_FIREBASE) {
        try {
          await setPersistence(auth, browserLocalPersistence);
          const cred = await signInWithEmailAndPassword(auth, email, password);
          const user = await this.resolveUserByEmail(cred.user.email);
          localStorage.setItem('erp_last_uid', cred.user.uid);
          await Audit.log('LOGIN', 'auth', `Signed in as ${user.email}`);
          bootUser(user);
        } catch (err) {
          Utils.toast(`Login failed: ${err.message}`, 'error');
        }
      } else {
        try {
          if (password.length < 4) return Utils.toast('Password must be at least 4 characters', 'error');
          const user = await this.resolveUserByEmail(email);
          if (user.demoPassword && user.demoPassword !== password) {
            return Utils.toast('Invalid password for this user', 'error');
          }
          localStorage.setItem('erp_demo_session', JSON.stringify(user));
          bootUser(user);
        } catch (err) {
          Utils.toast(err.message, 'error');
        }
      }
    };

    if (resetBtn) {
      resetBtn.onclick = async () => {
        const email = document.getElementById('login-email').value.trim();
        if (!email) return Utils.toast('Enter your email first', 'info');
        if (!USE_FIREBASE) return Utils.toast('Demo mode: default password is 123456', 'info');
        try { await sendPasswordResetEmail(auth, email); Utils.toast('Password reset email sent!'); }
        catch (err) { Utils.toast(err.message, 'error'); }
      };
    }

    if (USE_FIREBASE) {
      onAuthStateChanged(auth, async (fbUser) => {
        if (fbUser) {
          try {
            const user = await this.resolveUserByEmail(fbUser.email);
            bootUser(user);
          } catch (err) {
            Utils.toast(err.message, 'error');
            await signOut(auth);
          }
        } else if (!initialized) {
          screen.classList.remove('hidden');
        }
      });
    } else {
      const saved = localStorage.getItem('erp_demo_session');
      if (saved) bootUser(JSON.parse(saved));
      else screen.classList.remove('hidden');
    }
  },

  async logout() {
    await Audit.log('LOGOUT', 'auth', 'User signed out');
    if (USE_FIREBASE) await signOut(auth);
    localStorage.removeItem('erp_demo_session');
    localStorage.removeItem('erp_last_uid');
    document.getElementById('auth-screen').classList.remove('hidden');
    Utils.toast('Signed out');
    window.location.reload();
  }
};