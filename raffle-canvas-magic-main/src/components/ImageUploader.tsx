import { useState } from "react";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import { Upload, FileImage } from "lucide-react";
import { toast } from "sonner";
import heroImage from "@/assets/hero-raffle.jpg";

interface ImageUploaderProps {
  onImageUpload: (imageUrl: string) => void;
}

export const ImageUploader = ({ onImageUpload }: ImageUploaderProps) => {
  const [dragActive, setDragActive] = useState(false);

  const handleFileChange = (file: File) => {
    if (!file.type.startsWith("image/")) {
      toast.error("Por favor selecciona una imagen válida");
      return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      const imageUrl = e.target?.result as string;
      onImageUpload(imageUrl);
      toast.success("Imagen cargada correctamente");
    };
    reader.readAsDataURL(file);
  };

  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);

    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileChange(e.dataTransfer.files[0]);
    }
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      handleFileChange(e.target.files[0]);
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-background via-secondary to-background">
      {/* Hero Section */}
      <div className="relative overflow-hidden">
        <div className="absolute inset-0 bg-gradient-to-br from-primary/20 to-transparent" />
        <div 
          className="absolute inset-0 opacity-20"
          style={{
            backgroundImage: `url(${heroImage})`,
            backgroundSize: 'cover',
            backgroundPosition: 'center',
          }}
        />
        <div className="relative max-w-7xl mx-auto px-6 py-24 text-center">
          <h1 className="text-5xl md:text-7xl font-bold mb-6 text-primary animate-in fade-in slide-in-from-bottom-4 duration-1000">
            Editor de Rifas Digital
          </h1>
          <p className="text-xl md:text-2xl text-muted-foreground mb-8 animate-in fade-in slide-in-from-bottom-4 duration-1000 delay-150">
            Crea y numera tus rifas de forma automática con nuestro editor profesional
          </p>
        </div>
      </div>

      {/* Upload Section */}
      <div className="max-w-4xl mx-auto px-6 pb-24 -mt-12">
        <Card className="p-8 shadow-2xl backdrop-blur-sm bg-card/95 animate-in fade-in slide-in-from-bottom-4 duration-1000 delay-300">
          <div
            className={`
              border-2 border-dashed rounded-xl p-12 text-center transition-all duration-300
              ${dragActive 
                ? "border-primary bg-primary/5 scale-105" 
                : "border-border hover:border-primary/50 hover:bg-accent/5"
              }
            `}
            onDragEnter={handleDrag}
            onDragLeave={handleDrag}
            onDragOver={handleDrag}
            onDrop={handleDrop}
          >
            <div className="flex flex-col items-center gap-6">
              <div className="w-20 h-20 rounded-full bg-primary/10 flex items-center justify-center">
                {dragActive ? (
                  <FileImage className="h-10 w-10 text-primary animate-bounce" />
                ) : (
                  <Upload className="h-10 w-10 text-primary" />
                )}
              </div>
              
              <div>
                <h3 className="text-2xl font-semibold mb-2">
                  {dragActive ? "¡Suelta tu imagen aquí!" : "Sube tu diseño de rifa"}
                </h3>
                <p className="text-muted-foreground">
                  Arrastra y suelta tu imagen o haz clic para seleccionar
                </p>
              </div>

              <div className="flex flex-col sm:flex-row gap-4">
                <Button
                  size="lg"
                  className="gap-2 shadow-lg hover:shadow-xl transition-shadow"
                  onClick={() => document.getElementById("fileInput")?.click()}
                >
                  <Upload className="h-5 w-5" />
                  Seleccionar Imagen
                </Button>
                <input
                  id="fileInput"
                  type="file"
                  accept="image/*"
                  className="hidden"
                  onChange={handleInputChange}
                />
              </div>

              <div className="flex flex-wrap gap-2 text-sm text-muted-foreground">
                <span className="px-3 py-1 bg-secondary rounded-full">PNG</span>
                <span className="px-3 py-1 bg-secondary rounded-full">JPG</span>
                <span className="px-3 py-1 bg-secondary rounded-full">WEBP</span>
                <span className="px-3 py-1 bg-secondary rounded-full">SVG</span>
              </div>
            </div>
          </div>

          {/* Features */}
          <div className="grid md:grid-cols-3 gap-6 mt-12">
            <div className="text-center p-6 rounded-lg bg-accent/50">
              <div className="w-12 h-12 rounded-full bg-primary/10 flex items-center justify-center mx-auto mb-4">
                <FileImage className="h-6 w-6 text-primary" />
              </div>
              <h4 className="font-semibold mb-2">Edición Tipo Canva</h4>
              <p className="text-sm text-muted-foreground">
                Agrega texto, formas y elementos visuales fácilmente
              </p>
            </div>

            <div className="text-center p-6 rounded-lg bg-accent/50">
              <div className="w-12 h-12 rounded-full bg-primary/10 flex items-center justify-center mx-auto mb-4">
                <span className="text-xl font-bold text-primary">#</span>
              </div>
              <h4 className="font-semibold mb-2">Numeración Automática</h4>
              <p className="text-sm text-muted-foreground">
                Genera números secuenciales de forma automática
              </p>
            </div>

            <div className="text-center p-6 rounded-lg bg-accent/50">
              <div className="w-12 h-12 rounded-full bg-primary/10 flex items-center justify-center mx-auto mb-4">
                <Upload className="h-6 w-6 text-primary" />
              </div>
              <h4 className="font-semibold mb-2">Exporta e Imprime</h4>
              <p className="text-sm text-muted-foreground">
                Descarga en alta calidad lista para imprimir
              </p>
            </div>
          </div>
        </Card>
      </div>
    </div>
  );
};
