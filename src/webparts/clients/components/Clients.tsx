import * as React from "react";
import { useState, useEffect } from "react";
import { IClientsProps } from "./IClientsProps";
import { sp } from "../spInit"; // ✅ Utilisation de sp centralisé
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IClient {
  Title: string;
  prix: number;
  cat_x00e9_gorie: string;
}

const Clients: React.FC<IClientsProps> = ({ description, userDisplayName, isDarkTheme }) => {
  const [clients, setClients] = useState<IClient[]>([]);
  const [nom, setNom] = useState("");
  const [prix, setPrix] = useState<number | string>("");
  const [categorie, setCategorie] = useState("");
  const [message, setMessage] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  const loadClients = async () => {
    try {
      const items: IClient[] = await sp.web.lists
        .getByTitle("client")
        .items.select("Title","prix","cat_x00e9_gorie")
        .get();
      setClients(items);
    } catch (error) {
      console.error("Erreur chargement clients :", error);
      setMessage("❌ Impossible de charger les clients.");
    }
  };

  useEffect(() => { loadClients(); }, []);

  const ajouterClient = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!nom || !prix || !categorie) {
      setMessage("⚠️ Tous les champs sont obligatoires !");
      return;
    }
    setLoading(true);
    setMessage(null);

    try {
      await sp.web.lists.getByTitle("client").items.add({
        Title: nom,
        prix: parseFloat(prix as string),
        cat_x00e9_gorie: categorie
      });
      setMessage("✅ Client ajouté avec succès !");
      setNom(""); setPrix(""); setCategorie("");
      loadClients();
    } catch (error) {
      console.error("Erreur ajout client :", error);
      setMessage("❌ Erreur lors de l'ajout du client.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <section style={{
      padding:"20px",
      backgroundColor:isDarkTheme?"#1a1a1a":"#fff",
      color:isDarkTheme?"#fff":"#000",
      borderRadius:"10px"
    }}>
      <h2>{description}</h2>
      <p>Bienvenue <strong>{userDisplayName}</strong> 👋</p>

      <form onSubmit={ajouterClient} style={{ marginBottom:"20px" }}>
        <div>
          <label>Nom :</label>
          <input type="text" value={nom} onChange={e=>setNom(e.target.value)} style={{ margin:"5px", padding:"5px" }} />
        </div>
        <div>
          <label>Prix :</label>
          <input type="number" value={prix} onChange={e=>setPrix(e.target.value)} style={{ margin:"5px", padding:"5px" }} />
        </div>
        <div>
          <label>Catégorie :</label>
          <input type="text" value={categorie} onChange={e=>setCategorie(e.target.value)} style={{ margin:"5px", padding:"5px" }} />
        </div>
        <button type="submit" disabled={loading} style={{
          backgroundColor:"#ffcc00",
          color:"#000",
          padding:"8px 16px",
          marginTop:"10px",
          cursor:"pointer",
          border:"none",
          borderRadius:"5px"
        }}>
          {loading ? "Ajout en cours..." : "Ajouter le client"}
        </button>
      </form>

      {message && <p style={{ fontWeight:"bold" }}>{message}</p>}

      <h3>Liste des clients</h3>
      {clients.length === 0 ? <p>Aucun client pour le moment.</p> :
        <table style={{ width:"100%", borderCollapse:"collapse", marginTop:"10px" }}>
          <thead>
            <tr>
              <th style={{ border:"1px solid #ccc", padding:"8px" }}>Nom</th>
              <th style={{ border:"1px solid #ccc", padding:"8px" }}>Prix</th>
              <th style={{ border:"1px solid #ccc", padding:"8px" }}>Catégorie</th>
            </tr>
          </thead>
          <tbody>
            {clients.map((c,i) =>
              <tr key={i}>
                <td>{c.Title}</td>
                <td>{c.prix}</td>
                <td>{c.cat_x00e9_gorie}</td>
              </tr>
            )}
          </tbody>
        </table>
      }
    </section>
  );
};

export default Clients;
