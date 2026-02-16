// src/authConfig.js
export const msalConfig = {
  auth: {
    clientId: "d965c613-5dc2-4e7d-8576-de7071b7e12f", // Identifiant d'application (client)
    authority: "https://login.microsoftonline.com/678790c3-c7ff-440e-ad68-c3541a5f3526", // Identifiant de l'annuaire (locataire)
    redirectUri: "http://localhost:5173", // Doit correspondre à l'URI configurée sur Azure
  },
  cache: {
    cacheLocation: "sessionStorage", 
    storeAuthStateInCookie: false,
  }
};

// Les permissions que tu demandes (profil de base ici)
export const loginRequest = {
  scopes: ["User.Read"]
};