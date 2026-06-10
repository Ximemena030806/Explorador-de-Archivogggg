using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;

namespace Explorador_de_Archivo.Forms
{
    /// <summary>
    /// Escritor de archivos AVI sin compresion (RGB24) en .NET puro.
    /// No requiere FFmpeg, codecs ni librerias externas.
    /// </summary>
    public class AviVideoWriter : IDisposable
    {
        private readonly BinaryWriter _w;
        private readonly int _width, _height, _framerate;
        private readonly int _frameSize;
        private readonly List<int> _frameOffsets = new();
        private int _frameCount;

        // Offsets para parchear al cerrar
        private long _riffSizePos, _hdrlSizePos, _aviHeaderPos, _strlSizePos, _strhPos;
        private long _moviStartPos, _moviSizePos;

        public AviVideoWriter(string path, int width, int height, int framerate = 15)
        {
            _width     = width;
            _height    = height;
            _framerate = framerate;
            _frameSize = ((width * 3 + 3) & ~3) * height;

            _w = new BinaryWriter(new FileStream(path, FileMode.Create, FileAccess.Write));
            WriteHeaders();
        }

        public void WriteFrame(Bitmap frame)
        {
            if (frame.Width != _width || frame.Height != _height)
            {
                using var resized = new Bitmap(frame, _width, _height);
                WriteFrameInternal(resized);
            }
            else WriteFrameInternal(frame);
        }

        private void WriteFrameInternal(Bitmap frame)
        {
            var offset = (int)(_w.BaseStream.Position - _moviStartPos - 4);
            _frameOffsets.Add(offset);

            _w.Write(BitConverter.GetBytes(0x62643030));  // "00db" chunk id (uncompressed RGB)
            _w.Write(_frameSize);
            WriteFrameBytes(frame);
            _frameCount++;
        }

        private void WriteFrameBytes(Bitmap frame)
        {
            // AVI almacena lineas de abajo hacia arriba, con stride alineado a 4 bytes
            int stride = (_width * 3 + 3) & ~3;
            var rowBuffer = new byte[stride];

            var bmpData = frame.LockBits(
                new Rectangle(0, 0, _width, _height),
                ImageLockMode.ReadOnly,
                PixelFormat.Format24bppRgb);
            try
            {
                int srcStride = Math.Abs(bmpData.Stride);
                var allRows = new byte[srcStride * _height];
                System.Runtime.InteropServices.Marshal.Copy(bmpData.Scan0, allRows, 0, allRows.Length);

                for (int y = _height - 1; y >= 0; y--)
                {
                    Array.Copy(allRows, y * srcStride, rowBuffer, 0, _width * 3);
                    _w.Write(rowBuffer);
                }
            }
            finally { frame.UnlockBits(bmpData); }
        }

        private void WriteHeaders()
        {
            // RIFF header
            _w.Write(BitConverter.GetBytes(0x46464952));  // "RIFF"
            _riffSizePos = _w.BaseStream.Position;
            _w.Write(0);                                  // se llena al cerrar
            _w.Write(BitConverter.GetBytes(0x20495641));  // "AVI "

            // LIST hdrl
            _w.Write(BitConverter.GetBytes(0x5453494C));  // "LIST"
            _hdrlSizePos = _w.BaseStream.Position;
            _w.Write(0);                                  // se llena al cerrar
            _w.Write(BitConverter.GetBytes(0x6C726468));  // "hdrl"

            // avih (main AVI header)
            _w.Write(BitConverter.GetBytes(0x68697661));  // "avih"
            _w.Write(56);                                 // tamaño
            _aviHeaderPos = _w.BaseStream.Position;
            _w.Write(1000000 / _framerate);               // microsegundos por frame
            _w.Write(_frameSize * _framerate);            // bytes/s aprox
            _w.Write(0);                                  // padding
            _w.Write(0x10);                               // flags AVIF_HASINDEX
            _w.Write(0);                                  // frame count (se llena al cerrar)
            _w.Write(0);                                  // initial frames
            _w.Write(1);                                  // streams
            _w.Write(_frameSize);                         // suggested buffer
            _w.Write(_width);
            _w.Write(_height);
            for (int i = 0; i < 4; i++) _w.Write(0);      // reserved

            // LIST strl
            _w.Write(BitConverter.GetBytes(0x5453494C));  // "LIST"
            _strlSizePos = _w.BaseStream.Position;
            _w.Write(0);
            _w.Write(BitConverter.GetBytes(0x6C727473));  // "strl"

            // strh (stream header)
            _w.Write(BitConverter.GetBytes(0x68727473));  // "strh"
            _w.Write(56);
            _strhPos = _w.BaseStream.Position;
            _w.Write(BitConverter.GetBytes(0x73646976));  // "vids"
            _w.Write(BitConverter.GetBytes(0x20424752));  // "RGB " codec uncompressed
            _w.Write(0);                                  // flags
            _w.Write((short)0);                           // priority
            _w.Write((short)0);                           // language
            _w.Write(0);                                  // initial frames
            _w.Write(1);                                  // scale
            _w.Write(_framerate);                         // rate
            _w.Write(0);                                  // start
            _w.Write(0);                                  // length (se llena al cerrar)
            _w.Write(_frameSize);                         // suggested buffer
            _w.Write(-1);                                 // quality
            _w.Write(_frameSize);                         // sample size
            _w.Write((short)0); _w.Write((short)0);       // rcFrame left, top
            _w.Write((short)_width); _w.Write((short)_height);

            // strf (BITMAPINFOHEADER)
            _w.Write(BitConverter.GetBytes(0x66727473));  // "strf"
            _w.Write(40);
            _w.Write(40);                                 // size
            _w.Write(_width);
            _w.Write(_height);
            _w.Write((short)1);                           // planes
            _w.Write((short)24);                          // bits per pixel
            _w.Write(0);                                  // compression
            _w.Write(_frameSize);                         // size image
            _w.Write(0);                                  // x pels per meter
            _w.Write(0);                                  // y pels per meter
            _w.Write(0);                                  // colors used
            _w.Write(0);                                  // important colors

            // LIST movi
            _w.Write(BitConverter.GetBytes(0x5453494C));  // "LIST"
            _moviSizePos = _w.BaseStream.Position;
            _w.Write(0);                                  // se llena al cerrar
            _w.Write(BitConverter.GetBytes(0x69766F6D));  // "movi"
            _moviStartPos = _w.BaseStream.Position;
        }

        private void WriteIndex()
        {
            _w.Write(BitConverter.GetBytes(0x31786469));  // "idx1"
            _w.Write(_frameCount * 16);
            foreach (var offset in _frameOffsets)
            {
                _w.Write(BitConverter.GetBytes(0x62643030));  // "00db"
                _w.Write(0x10);                               // AVIIF_KEYFRAME
                _w.Write(offset);
                _w.Write(_frameSize);
            }
        }

        private void Finalize()
        {
            var moviEndPos = _w.BaseStream.Position;
            WriteIndex();
            var fileEnd = _w.BaseStream.Position;

            // Patch RIFF size
            _w.BaseStream.Position = _riffSizePos;
            _w.Write((int)(fileEnd - _riffSizePos - 4));

            // Patch hdrl LIST size
            _w.BaseStream.Position = _hdrlSizePos;
            _w.Write((int)(_moviSizePos - _hdrlSizePos - 4));

            // Patch avih frame count
            _w.BaseStream.Position = _aviHeaderPos + 16;  // offset al campo TotalFrames
            _w.Write(_frameCount);

            // Patch strl size
            _w.BaseStream.Position = _strlSizePos;
            _w.Write((int)(_moviSizePos - _strlSizePos - 4));

            // Patch strh length
            _w.BaseStream.Position = _strhPos + 32;  // offset al campo Length
            _w.Write(_frameCount);

            // Patch movi LIST size
            _w.BaseStream.Position = _moviSizePos;
            _w.Write((int)(moviEndPos - _moviSizePos - 4));
        }

        public void Dispose()
        {
            try { Finalize(); } catch { }
            _w.Dispose();
        }
    }
}
