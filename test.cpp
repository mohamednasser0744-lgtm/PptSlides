// CI check: render a two-page PDF with an Arabic file name and decode the images.
#include "convert.h"

static std::string MakePdf()
{
	std::vector< std::string > objects = {
		"<< /Type /Catalog /Pages 2 0 R >>",
		"<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
		"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] >>",
		"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] >>" };
	std::string pdf = "%PDF-1.4\n", xref;
	for( size_t i = 0; i < objects.size(); ++i )
	{
		char line[ 32 ];
		snprintf( line, sizeof line, "%010zu 00000 n \n", pdf.size() );
		xref += line;
		pdf += std::to_string( i + 1 ) + " 0 obj\n" + objects[ i ] + "\nendobj\n";
	}
	size_t start = pdf.size();
	pdf += "xref\n0 5\n0000000000 65535 f \n" + xref + "trailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n" + std::to_string( start ) + "\n%%EOF\n";
	return pdf;
}

int main()
{
	wchar_t temp[ MAX_PATH + 1 ] = {};
	GetTempPathW( MAX_PATH, temp );
	std::wstring wide = std::wstring( temp ) + L"\x639\x631\x636 test.pdf";
	FILE* f = nullptr;
	if( _wfopen_s( &f, wide.c_str(), L"wb" ) != 0 )
		return 1;
	std::string pdf = MakePdf();
	fwrite( pdf.data(), 1, pdf.size(), f );
	fclose( f );

	char utf8[ 1024 ] = {};
	WideCharToMultiByte( CP_UTF8, 0, wide.c_str(), -1, utf8, sizeof utf8, nullptr, nullptr );
	std::vector< std::wstring > pages = ConvertFile( utf8, true );
	printf( "pages: %zu\n", pages.size() );
	if( pages.size() != 2 )
		return 2;
	std::vector< unsigned char > px;
	UINT w = 0, h = 0;
	if( !LoadImagePixels( pages[ 0 ], px, w, h ) )
		return 3;
	printf( "size: %u x %u, first pixel %d\n", w, h, px[ 0 ] );
	if( w != 1440 || h != 1080 )
		return 4;
	if( ConvertFile( utf8, false ).size() != 2 ) // cached
		return 5;
	puts( "OK" );
	return 0;
}
