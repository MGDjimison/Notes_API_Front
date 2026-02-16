import React, { useState, useEffect } from 'react';
import { 
  AuthenticatedTemplate, 
  UnauthenticatedTemplate, 
  useMsal, 
  MsalProvider 
} from "@azure/msal-react";
import { loginRequest } from "./authConfig";

// --- COMPOSANT PRINCIPAL ---
const App = () => {
  const { instance, accounts } = useMsal();
  const [notes, setNotes] = useState([]);
  const [title, setTitle] = useState('');
  const [content, setContent] = useState('');
  const [loading, setLoading] = useState(false);

  // 1. Charger les notes depuis Django
  const fetchNotes = async () => {
    try {
      const tokenResponse = await instance.acquireTokenSilent({
        ...loginRequest,
        account: accounts[0]
      });

      const response = await fetch('http://localhost:8000/api/notes/', {
        headers: { 'Authorization': `Bearer ${tokenResponse.accessToken}` }
      });
      const data = await response.json();
      setNotes(Array.isArray(data) ? data : []);
    } catch (e) {
      console.error("Erreur lors du chargement des notes", e);
    }
  };

  // 2. Créer une note (POST)
  const handleSubmit = async (e) => {
    e.preventDefault();
    setLoading(true);
    try {
      const tokenResponse = await instance.acquireTokenSilent({
        ...loginRequest,
        account: accounts[0]
      });

      const response = await fetch('http://localhost:8000/api/notes/', {
        method: 'POST',
        headers: { 
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${tokenResponse.accessToken}`
        },
        body: JSON.stringify({ title, content })
      });

      if (response.ok) {
        setTitle('');
        setContent('');
        fetchNotes(); // Rafraîchir la liste
      }
    } catch (e) {
      console.error("Erreur lors de l'envoi", e);
    } finally {
      setLoading(false);
    }
  };

  // Charger les notes au démarrage si connecté
  useEffect(() => {
    if (accounts.length > 0) {
      fetchNotes();
    }
  }, [accounts]);

  return (
    <div style={styles.container}>
      
      {/* --- CAS : UTILISATEUR CONNECTÉ --- */}
      <AuthenticatedTemplate>
        <div style={styles.profileCard}>
          {/* Header Profil */}
          <div style={styles.userHeader}>
            <div style={styles.avatar}>{accounts[0]?.name ? accounts[0].name[0] : 'U'}</div>
            <div>
              <h3 style={{ margin: 0 }}>{accounts[0]?.name}</h3>
              <small style={{ color: '#888' }}>{accounts[0]?.username}</small>
            </div>
          </div>

          {/* Formulaire Note */}
          <form onSubmit={handleSubmit} style={styles.form}>
            <input 
              style={styles.input} 
              placeholder="Titre de la note" 
              value={title} 
              onChange={(e) => setTitle(e.target.value)} 
              required 
            />
            <textarea 
              style={{ ...styles.input, minHeight: '60px', resize: 'none' }} 
              placeholder="Contenu..." 
              value={content} 
              onChange={(e) => setContent(e.target.value)} 
              required 
            />
            <button type="submit" disabled={loading} style={styles.addBtn}>
              {loading ? 'Envoi...' : 'Ajouter à Django'}
            </button>
          </form>

          {/* Liste des Notes */}
          <div style={styles.listContainer}>
            <h4 style={{ color: '#555', borderBottom: '1px solid #eee', paddingBottom: '10px' }}>Mes Notes</h4>
            {notes.length > 0 ? notes.map(note => (
              <div key={note.id} style={styles.noteItem}>
                <div style={{ fontWeight: 'bold' }}>{note.title}</div>
                <div style={{ fontSize: '14px', color: '#666' }}>{note.content}</div>
                <div style={{ fontSize: '10px', color: '#bbb', marginTop: '5px' }}>
                  {new Date(note.created_at).toLocaleString()}
                </div>
              </div>
            )) : <p style={{ textAlign: 'center', color: '#ccc' }}>Aucune note.</p>}
          </div>

          <button onClick={() => instance.logoutRedirect()} style={styles.logoutBtn}>
            Déconnexion
          </button>
        </div>
      </AuthenticatedTemplate>

      {/* --- CAS : UTILISATEUR NON CONNECTÉ --- */}
      <UnauthenticatedTemplate>
        <div style={styles.loginCard}>
          <div style={styles.logoCircle}>MS</div>
          <h2 style={{ marginBottom: '10px' }}>Connexion</h2>
          <p style={{ color: '#666', marginBottom: '25px' }}>Accédez à votre espace sécurisé</p>
          <button 
            style={styles.loginBtn} 
            onClick={() => instance.loginRedirect(loginRequest)}
          >
            Se connecter avec Azure AD
          </button>
        </div>
      </UnauthenticatedTemplate>

    </div>
  );
};

// --- STYLES ---
const styles = {
  container: { 
    height: '100vh', width: '100vw', display: 'flex', justifyContent: 'center', alignItems: 'center', 
    background: 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)', fontFamily: 'sans-serif' 
  },
  loginCard: { 
    background: 'white', padding: '40px', borderRadius: '16px', textAlign: 'center', boxShadow: '0 10px 25px rgba(0,0,0,0.1)' 
  },
  logoCircle: { 
    width: '50px', height: '50px', background: '#764ba2', color: 'white', borderRadius: '50%', 
    display: 'flex', justifyContent: 'center', alignItems: 'center', margin: '0 auto 15px', fontWeight: 'bold' 
  },
  loginBtn: { 
    width: '100%', padding: '12px', background: '#764ba2', color: 'white', border: 'none', borderRadius: '8px', cursor: 'pointer', fontWeight: 'bold' 
  },
  profileCard: { 
    background: 'white', padding: '25px', borderRadius: '16px', width: '90%', maxWidth: '450px', maxHeight: '90vh', overflowY: 'auto' 
  },
  userHeader: { display: 'flex', alignItems: 'center', gap: '15px', marginBottom: '20px' },
  avatar: { width: '40px', height: '40px', background: '#eee', borderRadius: '50%', display: 'flex', justifyContent: 'center', alignItems: 'center', fontWeight: 'bold', color: '#764ba2' },
  form: { display: 'flex', flexDirection: 'column', gap: '10px' },
  input: { padding: '10px', borderRadius: '6px', border: '1px solid #ddd', fontSize: '14px' },
  addBtn: { padding: '10px', background: '#4CAF50', color: 'white', border: 'none', borderRadius: '6px', cursor: 'pointer', fontWeight: 'bold' },
  listContainer: { marginTop: '20px' },
  noteItem: { padding: '12px', background: '#f9f9f9', borderRadius: '8px', marginBottom: '10px', border: '1px solid #eee' },
  logoutBtn: { width: '100%', marginTop: '15px', background: 'none', border: 'none', color: '#ff4d4d', cursor: 'pointer', fontSize: '12px', fontWeight: 'bold' }
};

export default App;