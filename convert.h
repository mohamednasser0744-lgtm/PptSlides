// Turns a PDF or PowerPoint file into one PNG per page. Windows only, no OpenGL here.
#pragma once
#include <windows.h>
#include <objbase.h>
#include <comdef.h>
#include <wincodec.h>
#include <shlwapi.h>
#include <winrt/Windows.Foundation.h>
#include <winrt/Windows.Storage.h>
#include <winrt/Windows.Storage.Streams.h>
#include <winrt/Windows.Data.Pdf.h>
#include <algorithm>
#include <cstdio>
#include <string>
#include <vector>

static std::wstring Widen( const std::string& s )
{
	int n = MultiByteToWideChar( CP_UTF8, 0, s.c_str(), -1, nullptr, 0 );
	if( n <= 1 )
		return L"";
	std::wstring w( n, 0 );
	MultiByteToWideChar( CP_UTF8, 0, s.c_str(), -1, &w[ 0 ], n );
	w.resize( n - 1 );
	return w;
}

static bool Exists( const std::wstring& path )
{
	return GetFileAttributesW( path.c_str() ) != INVALID_FILE_ATTRIBUTES;
}

// PNG files in a folder, sorted like Explorer (Slide2 before Slide10).
static std::vector< std::wstring > ListPng( const std::wstring& dir )
{
	std::vector< std::wstring > files;
	WIN32_FIND_DATAW fd;
	HANDLE h = FindFirstFileW( ( dir + L"\\*.png" ).c_str(), &fd );
	if( h == INVALID_HANDLE_VALUE )
		return files;
	do
		files.push_back( dir + L"\\" + fd.cFileName );
	while( FindNextFileW( h, &fd ) );
	FindClose( h );
	std::sort( files.begin(), files.end(), []( const std::wstring& a, const std::wstring& b ) {
		return StrCmpLogicalW( a.c_str(), b.c_str() ) < 0;
	} );
	return files;
}

static std::wstring CacheRoot()
{
	wchar_t temp[ MAX_PATH + 1 ] = {};
	GetTempPathW( MAX_PATH, temp );
	std::wstring root = std::wstring( temp ) + L"PptSlides";
	CreateDirectoryW( root.c_str(), nullptr );
	return root;
}

// One cache folder per version of a file (path + size + modified time).
static std::wstring CacheDir( const std::wstring& file )
{
	WIN32_FILE_ATTRIBUTE_DATA info = {};
	GetFileAttributesExW( file.c_str(), GetFileExInfoStandard, &info );
	std::wstring key = file + L"|" + std::to_wstring( info.nFileSizeLow ) + L"|" +
		std::to_wstring( info.ftLastWriteTime.dwHighDateTime ) + L"." + std::to_wstring( info.ftLastWriteTime.dwLowDateTime );
	unsigned long long hash = 1469598103934665603ULL;
	for( wchar_t c : key )
		hash = ( hash ^ static_cast< unsigned long long >( c ) ) * 1099511628211ULL;
	std::wstring dir = CacheRoot() + L"\\" + std::to_wstring( hash );
	CreateDirectoryW( dir.c_str(), nullptr );
	return dir;
}

static void WriteError( const std::wstring& message )
{
	FILE* f = nullptr;
	if( _wfopen_s( &f, ( CacheRoot() + L"\\error.txt" ).c_str(), L"w, ccs=UTF-8" ) == 0 && f )
	{
		fputws( message.c_str(), f );
		fclose( f );
	}
}

// Renders every page with the PDF engine built into Windows 10 / 11.
static void ConvertPdf( const std::wstring& file, const std::wstring& dir )
{
	using namespace winrt::Windows::Data::Pdf;
	using namespace winrt::Windows::Storage;
	using namespace winrt::Windows::Storage::Streams;

	StorageFile source = StorageFile::GetFileFromPathAsync( file.c_str() ).get();
	PdfDocument doc    = PdfDocument::LoadFromFileAsync( source ).get();
	for( uint32_t i = 0; i < doc.PageCount(); ++i )
	{
		PdfPage page = doc.GetPage( i );
		auto size    = page.Size();
		double scale = (std::min)( 1920.0 / size.Width, 1080.0 / size.Height );
		PdfPageRenderOptions options;
		options.DestinationWidth( static_cast< uint32_t >( size.Width * scale + 0.5 ) );
		options.DestinationHeight( static_cast< uint32_t >( size.Height * scale + 0.5 ) );

		InMemoryRandomAccessStream stream;
		page.RenderToStreamAsync( stream, options ).get();
		uint32_t bytes = static_cast< uint32_t >( stream.Size() );
		DataReader reader( stream.GetInputStreamAt( 0 ) );
		reader.LoadAsync( bytes ).get();
		std::vector< uint8_t > data( bytes );
		reader.ReadBytes( data );

		wchar_t name[ 32 ];
		swprintf_s( name, L"\\page%04u.png", i + 1 );
		FILE* f = nullptr;
		if( _wfopen_s( &f, ( dir + name ).c_str(), L"wb" ) != 0 || !f )
			throw winrt::hresult_error( E_ACCESSDENIED, L"cannot write the slide image" );
		fwrite( data.data(), 1, data.size(), f );
		fclose( f );
	}
}

// Late-bound call into PowerPoint. Arguments are given in their natural order.
static _variant_t Call( IDispatch* object, const wchar_t* name, std::vector< _variant_t > args = {} )
{
	LPOLESTR member = const_cast< LPOLESTR >( name );
	DISPID id;
	_com_util::CheckError( object->GetIDsOfNames( IID_NULL, &member, 1, LOCALE_USER_DEFAULT, &id ) );
	std::reverse( args.begin(), args.end() );
	DISPPARAMS params = {};
	params.cArgs      = static_cast< UINT >( args.size() );
	params.rgvarg     = args.empty() ? nullptr : &args[ 0 ];
	_variant_t result;
	_com_util::CheckError( object->Invoke( id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD | DISPATCH_PROPERTYGET, &params, &result, nullptr, nullptr ) );
	return result;
}

// Needs Microsoft PowerPoint installed. Exports each slide as an image.
static void ConvertPowerPoint( const std::wstring& file, const std::wstring& dir )
{
	CLSID clsid;
	_com_util::CheckError( CLSIDFromProgID( L"PowerPoint.Application", &clsid ) );
	IDispatchPtr app;
	_com_util::CheckError( app.CreateInstance( clsid, nullptr, CLSCTX_LOCAL_SERVER ) );
	IDispatchPtr presentations( Call( app, L"Presentations" ) );
	// Open( FileName, ReadOnly, Untitled, WithWindow )
	IDispatchPtr deck( Call( presentations, L"Open", { _variant_t( file.c_str() ), _variant_t( -1L ), _variant_t( 0L ), _variant_t( 0L ) } ) );
	IDispatchPtr setup( Call( deck, L"PageSetup" ) );
	double w     = Call( setup, L"SlideWidth" );
	double h     = Call( setup, L"SlideHeight" );
	double scale = (std::min)( 1920.0 / w, 1080.0 / h );
	Call( deck, L"Export", { _variant_t( dir.c_str() ), _variant_t( L"PNG" ), _variant_t( long( w * scale + 0.5 ) ), _variant_t( long( h * scale + 0.5 ) ) } );
	Call( deck, L"Close" );
	if( long( Call( presentations, L"Count" ) ) == 0 ) // don't close the user's own work
		Call( app, L"Quit" );
}

// Returns the slide images for a file. Empty result = failed (see error.txt).
// Run it on its own thread: it blocks while converting.
static std::vector< std::wstring > ConvertFile( const std::string& path, bool force )
{
	std::wstring file = Widen( path );
	std::replace( file.begin(), file.end(), L'/', L'\\' );
	if( !Exists( file ) )
	{
		WriteError( L"File not found: " + file );
		return {};
	}
	std::wstring dir    = CacheDir( file );
	std::wstring marker = dir + L"\\done";
	if( !force && Exists( marker ) )
		return ListPng( dir );
	DeleteFileW( marker.c_str() );
	for( const std::wstring& old : ListPng( dir ) )
		DeleteFileW( old.c_str() );

	bool pdf    = _wcsicmp( PathFindExtensionW( file.c_str() ), L".pdf" ) == 0;
	HRESULT com = CoInitializeEx( nullptr, pdf ? COINIT_MULTITHREADED : COINIT_APARTMENTTHREADED );
	bool ok     = false;
	try
	{
		if( pdf )
			ConvertPdf( file, dir );
		else
			ConvertPowerPoint( file, dir );
		ok = true;
	}
	catch( const winrt::hresult_error& e )
	{
		WriteError( std::wstring( L"PDF: " ) + e.message().c_str() );
	}
	catch( const _com_error& e )
	{
		WriteError( std::wstring( L"PowerPoint: " ) + e.ErrorMessage() + L" " + std::to_wstring( e.Error() ) );
	}
	catch( ... )
	{
		WriteError( L"Unknown conversion error" );
	}
	if( SUCCEEDED( com ) )
		CoUninitialize();
	if( !ok )
		return {};
	FILE* f = nullptr;
	if( _wfopen_s( &f, marker.c_str(), L"w" ) == 0 && f )
		fclose( f );
	return ListPng( dir );
}

// Decode to premultiplied BGRA using the codecs built into Windows.
static bool LoadImagePixels( const std::wstring& path, std::vector< unsigned char >& px, UINT& w, UINT& h )
{
	HRESULT init = CoInitializeEx( nullptr, COINIT_APARTMENTTHREADED );
	IWICImagingFactory* factory   = nullptr;
	IWICBitmapDecoder* decoder    = nullptr;
	IWICBitmapFrameDecode* frame  = nullptr;
	IWICFormatConverter* convert  = nullptr;
	bool ok =
		SUCCEEDED( CoCreateInstance( CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS( &factory ) ) ) &&
		SUCCEEDED( factory->CreateDecoderFromFilename( path.c_str(), nullptr, GENERIC_READ, WICDecodeMetadataCacheOnLoad, &decoder ) ) &&
		SUCCEEDED( decoder->GetFrame( 0, &frame ) ) &&
		SUCCEEDED( factory->CreateFormatConverter( &convert ) ) &&
		SUCCEEDED( convert->Initialize( frame, GUID_WICPixelFormat32bppPBGRA, WICBitmapDitherTypeNone, nullptr, 0.0, WICBitmapPaletteTypeCustom ) ) &&
		SUCCEEDED( convert->GetSize( &w, &h ) ) && w > 0 && h > 0 && w <= 8192 && h <= 8192;
	if( ok )
	{
		px.resize( size_t( w ) * h * 4 );
		ok = SUCCEEDED( convert->CopyPixels( nullptr, w * 4, static_cast< UINT >( px.size() ), px.data() ) );
	}
	if( convert ) convert->Release();
	if( frame ) frame->Release();
	if( decoder ) decoder->Release();
	if( factory ) factory->Release();
	if( SUCCEEDED( init ) ) CoUninitialize();
	return ok;
}
