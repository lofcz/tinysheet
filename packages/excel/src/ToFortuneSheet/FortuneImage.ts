import { IuploadfileList, IattributeList } from "../common/ICommon";
import { FortuneImageBase } from "./FortuneBase";
import { FromEMF, ToContext2D } from "../common/emf";
import { isWmf, wmfToEmf } from "../common/wmf";

/** Draws a metafile as a picture that browsers show. */
function drawMetafile(file: ArrayBuffer | Uint8Array, suffix: string): string {
  const bytes = isWmf(file, suffix === "wmf") ? wmfToEmf(file) : file;
  const canvas = new ToContext2D(0, 1);
  FromEMF.K = [];
  for (const name in FromEMF.C)
    FromEMF.K[FromEMF.C[name]] = name.slice("EMR_".length);
  FromEMF.Parse(bytes, canvas);
  return canvas.canvas.toDataURL("image/png");
}

export class ImageList {
  private images: IattributeList;
  constructor(files: IuploadfileList) {
    if (files == null) {
      return;
    }
    this.images = {};
    for (let fileKey in files) {
      // let reg = new RegExp("xl/media/image1.png", "g");
      if (fileKey.indexOf("xl/media/") > -1) {
        let fileNameArr = fileKey.split(".");
        let suffix = fileNameArr[fileNameArr.length - 1]?.toLowerCase();
        if (
          suffix in
          {
            png: 1,
            jpeg: 1,
            jpg: 1,
            gif: 1,
            bmp: 1,
            tif: 1,
            webp: 1,
            svg: 1,
            emf: 1,
            wmf: 1,
          }
        ) {
          const file: any = files[fileKey];
          if (suffix == "emf" || suffix == "wmf")
            this.images[fileKey] = drawMetafile(file, suffix);
          else this.images[fileKey] = file;
        }
      }
    }
  }

  getImageByName(pathName: string): Image {
    if (pathName in this.images) {
      let base64 = this.images[pathName];
      return new Image(pathName, base64);
    }
    return null;
  }
}

class Image extends FortuneImageBase {
  fromCol: number;
  fromColOff: number;
  fromRow: number;
  fromRowOff: number;

  toCol: number;
  toColOff: number;
  toRow: number;
  toRowOff: number;

  constructor(pathName: string, base64: string) {
    super();
    this.src = base64;
  }

  setDefault() {}
}
