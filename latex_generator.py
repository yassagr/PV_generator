import os
import subprocess
import tempfile
from datetime import datetime
from utils import resource_path


class LatexGenerator:
    def __init__(self):
        self.template_path = resource_path(os.path.join("templates", "latex_template.tex"))
        
    def int_to_roman(self, num):
        """Convertit un nombre entier en chiffres romains"""
        val = [
            1000, 900, 500, 400,
            100, 90, 50, 40,
            10, 9, 5, 4, 1
        ]
        syb = [
            "M", "CM", "D", "CD",
            "C", "XC", "L", "XL",
            "X", "IX", "V", "IV", "I"
        ]
        roman_num = ''
        i = 0
        while num > 0:
            for _ in range(num // val[i]):
                roman_num += syb[i]
                num -= val[i]
            i += 1
        return roman_num
    
    
    def format_date_fr(self, date_iso):
        """Convertit une date ISO en format français"""
        if date_iso:
            try:
                date_obj = datetime.strptime(date_iso, '%Y-%m-%d')
                return date_obj.strftime('%d/%m/%Y')
            except:
                return date_iso
        return date_iso
    
    def escape_latex(self, text):
        """Échappe les caractères spéciaux LaTeX"""
        if not text:
            return ""
        
        # Caractères spéciaux LaTeX
        replacements = {
            '\\': r'\textbackslash{}',
            '{': r'\{',
            '}': r'\}',
            '$': r'\$',
            '&': r'\&',
            '#': r'\#',
            '^': r'\textasciicircum{}',
            '_': r'\_',
            '~': r'\textasciitilde{}',
            '%': r'\%',
            '<': r'\textless{}',
            '>': r'\textgreater{}',
            '|': r'\textbar{}',
            '"': r"''",
            "'": r"'",
        }
        
        for old, new in replacements.items():
            text = text.replace(old, new)
        
        return text
    
    def generate_products_table(self, produits):
        """Génère le tableau des produits en LaTeX"""
        if not produits:
            return r"\multicolumn{3}{|c|}{Aucun produit} \\"
        
        rows = []
        for produit in produits:
            if produit['nomenclature'].strip():
                nomenclature = self.escape_latex(produit['nomenclature'])
                designation = self.escape_latex(produit['designation'])
                quantite = produit['quantite']
                
                row = f"\\hline {nomenclature} & {designation} & {quantite} \\\\"
                rows.append(row)
        
        return "\n".join(rows)
    
    def generate_receptions_table(self, receptions, execute_du, fournisseur):
        """Génère une ligne de tableau avec les réceptions concaténées, séparées par tirets."""
        if not receptions:
            receptions_str = "Aucune réception"
        else:
            # Concatène les réceptions avec un tiret entouré d'espaces
            receptions_str = " - ".join(self.escape_latex(r) for r in receptions)

        # \rule{0pt}{5mm} ajoute 5mm d’espace vertical en haut (et donc en bas aussi, car ligne s’adapte)
        espace_haut_bas = r"\vspace{1mm}"

        # Construction de la ligne LaTeX avec mise en forme
        return (
            f"\\parbox{{5cm}}{{\\centering {espace_haut_bas}{self.escape_latex(execute_du)}{espace_haut_bas}}} & "
            f"\\parbox{{5cm}}{{\\centering {espace_haut_bas}{receptions_str}{espace_haut_bas}}} & "
            f"\\parbox{{4.2cm}}{{\\centering {espace_haut_bas}{self.escape_latex(fournisseur)}{espace_haut_bas}}} & "
            f"\\parbox{{2.5cm}}{{\\centering {espace_haut_bas}RAS{espace_haut_bas}}} \\\\ \\hline"
        )



    
    def generate_latex_content(self, data):
        """Génère le contenu LaTeX complet"""
        
        # Lecture du template
        with open(self.template_path, 'r', encoding='utf-8') as f:
            template = f.read()
        
        # Préparation des données
        fournisseur = self.escape_latex(data.get('fournisseur', ''))
        bon_livraison = self.escape_latex(data.get('bon_livraison', ''))
        execute_du = self.escape_latex(data.get('execute_du', ''))
        execute_unite = self.escape_latex(data.get('execute_unite', ''))
        date_doc = self.format_date_fr(data.get('date_doc', ''))
        date_bon_livraison = self.format_date_fr(data.get('date_bon_livraison', ''))
        article = data.get('article', '')
        chapitre = self.int_to_roman(int(data.get('chapitre', 1)))
        current_year = str(datetime.now().year)[-2:]
        numero = data.get('numero', '')
        type_document = data.get('type_document', 'definitif')
        nb_articles = data.get('nb_articles', 1)
        produits_latex = self.generate_products_table(data.get('produits', []))
        receptions = data.get('receptions', [])
        receptions_latex = self.generate_receptions_table(receptions, execute_du, fournisseur)

        image_path = resource_path("static/media/image.png").replace("\\", "/")
        
        # Remplacement des variables dans le template
        content = template.replace(r'\image', image_path)
        content = content.replace(r'\fournisseur', fournisseur)
        content = content.replace(r'\bonlivraison', bon_livraison)
        content = content.replace(r'\executedu', execute_du)
        content = content.replace(r'\executeunite', execute_unite)
        content = content.replace(r'\date', date_doc)
        content = content.replace(r'\dat', date_bon_livraison)
        content = content.replace(r'\article', str(article))
        content = content.replace(r'\chapitre', chapitre)
        content = content.replace(r'\currentyear', current_year)
        content = content.replace(r'\numero', str(numero))

        
        # Préparation du texte selon le nombre d'articles
        if nb_articles == 1:
            nbarticlestext = "l'article objet du présent PV a été"
        else:
            nbarticlestext = "les articles objet du présent PV ont été"
        
        content = content.replace(r'\nbarticlestext', nbarticlestext)
        content = content.replace(r'\produits', produits_latex)
        
        content = content.replace(r'\receptions', receptions_latex)
        
        return content
    
    def compile_latex(self, latex_content, output_dir="output"):
        """Compile le contenu LaTeX en PDF"""
        
        print(f"=== DÉBUT COMPILATION LaTeX ===")
        print(f"Dossier de sortie: {output_dir}")
        
        # Création du répertoire de sortie
        os.makedirs(output_dir, exist_ok=True)
        
        # Création d'un fichier temporaire LaTeX
        with tempfile.NamedTemporaryFile(mode='w', suffix='.tex', delete=False, encoding='utf-8') as f:
            f.write(latex_content)
            tex_file = f.name
        
        print(f"Fichier LaTeX temporaire créé: {tex_file}")
        
        try:
            lualatex_path = resource_path(os.path.join('TinyTeX', 'bin', 'windows', 'lualatex.exe'))

            env = os.environ.copy()
            env['PATH'] = os.path.abspath(os.path.join('TinyTeX', 'bin', 'windows')) + os.pathsep + env.get('PATH', '')

            
            # Vérifier si le fichier existe
            if not os.path.exists(lualatex_path):
                print(f"Erreur: lualatex non trouvé à {lualatex_path}")
                return None
            
            print(f"lualatex trouvé: {lualatex_path}")
            
            cmd = [
                lualatex_path,
                '-interaction=nonstopmode',
                '-output-directory=' + output_dir,
                tex_file
            ]
            
            print(f"Commande de compilation: {' '.join(cmd)}")
            
            result = subprocess.run(cmd, env=env, capture_output=True, text=True)
            
            print("Code retour:", result.returncode)
            print("STDOUT:", result.stdout)
            print("STDERR:", result.stderr)
            
            if result.returncode != 0:
                print("Erreur lors de la compilation LaTeX:")
                print("STDOUT:", result.stdout)
                print("STDERR:", result.stderr)
                return None
            
            # Récupération du nom du fichier PDF généré
            pdf_file = os.path.join(output_dir, os.path.basename(tex_file).replace('.tex', '.pdf'))
            
            print(f"Fichier PDF attendu: {pdf_file}")
            
            if os.path.exists(pdf_file):
                abs_path = os.path.abspath(pdf_file)
                print(f"PDF généré avec succès: {abs_path}")
                # Retourner le chemin absolu pour que Flask puisse le trouver
                return abs_path
            else:
                print("Fichier PDF non trouvé après compilation")
                print(f"Contenu du dossier {output_dir}:")
                try:
                    for file in os.listdir(output_dir):
                        print(f"  - {file}")
                except Exception as e:
                    print(f"Erreur lors de la lecture du dossier: {e}")
                return None
                
        finally:
            # Nettoyage du fichier temporaire
            if os.path.exists(tex_file):
                os.unlink(tex_file)
                print(f"Fichier temporaire supprimé: {tex_file}")
    
    def generate_document(self, data):
        """Génère le document complet"""
        
        print(f"=== DÉBUT GÉNÉRATION DOCUMENT ===")
        print(f"Template utilisé: {self.template_path}")
        
        # Vérifier que le template existe
        if not os.path.exists(self.template_path):
            print(f"Erreur: Template non trouvé: {self.template_path}")
            return None
        
        # Génération du contenu LaTeX
        latex_content = self.generate_latex_content(data)
        
        if not latex_content:
            print("Erreur: Contenu LaTeX vide")
            return None
        
        print(f"Contenu LaTeX généré ({len(latex_content)} caractères)")
        
        # Compilation en PDF
        pdf_path = self.compile_latex(latex_content)
        
        if pdf_path:
            print(f"Document généré avec succès: {pdf_path}")
        else:
            print("Échec de la génération du document")
        
        return pdf_path

# Exemple d'utilisation
if __name__ == "__main__":
    # Test avec des données d'exemple
    test_data = {
        'fournisseur': 'Fournisseur Test',
        'bon_livraison': 'BL-2024-001',
        'execute_du': '123456',
        'execute_unite': 'A1',
        'date_doc': '2024-01-15',
        'date_bon_livraison': '2024-01-14',
        'article': '5.2',
        'chapitre': '3',
        'numero': '128',
        'type_document': 'definitif',
        'nb_articles': 2,
        'produits': [
            {'nomenclature': '010025J01', 'designation': 'PROFILE UPN', 'quantite': '10'},
            {'nomenclature': '010026K01', 'designation': 'PROFILE UPN SPECIAL', 'quantite': '5'}
        ]
    }
    
    generator = LatexGenerator()
    pdf_path = generator.generate_document(test_data)
    
    if pdf_path:
        print(f"Document généré avec succès: {pdf_path}")
    else:
        print("Erreur lors de la génération du document")