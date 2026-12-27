// PPT Slides: FFGL source plugin for Resolume Arena (Windows x64).
// Shows the PNG slides exported from PowerPoint, with Next / Previous / First.
// The full Windows headers must come first: the SDK includes a trimmed windows.h.
#ifdef _WIN32
#include <windows.h>
#include <objbase.h>
#include <wincodec.h>
#include <shlwapi.h>
#endif
#include <FFGLSDK.h>
#include <string>
#include <vector>
#include <algorithm>
using namespace ffglex;

enum : unsigned int { PT_FOLDER, PT_NEXT, PT_PREV, PT_FIRST, PT_RELOAD, PT_COUNT };

#ifdef _WIN32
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

// PNG / JPG files in the folder, sorted like Explorer (Slide2 before Slide10).
// If the folder has none, look one level down: PowerPoint exports into a subfolder.
static std::vector< std::wstring > ListIn( const std::wstring& dir, bool goDeeper )
{
	std::vector< std::wstring > files, subfolders;
	WIN32_FIND_DATAW fd;
	HANDLE h = FindFirstFileW( ( dir + L"\\*" ).c_str(), &fd );
	if( h == INVALID_HANDLE_VALUE )
		return files;
	do
	{
		std::wstring name = fd.cFileName;
		if( fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY )
		{
			if( name != L"." && name != L".." )
				subfolders.push_back( dir + L"\\" + name );
			continue;
		}
		const wchar_t* ext = PathFindExtensionW( fd.cFileName );
		if( !_wcsicmp( ext, L".png" ) || !_wcsicmp( ext, L".jpg" ) || !_wcsicmp( ext, L".jpeg" ) )
			files.push_back( dir + L"\\" + name );
	} while( FindNextFileW( h, &fd ) );
	FindClose( h );
	auto natural = []( const std::wstring& a, const std::wstring& b ) { return StrCmpLogicalW( a.c_str(), b.c_str() ) < 0; };
	std::sort( files.begin(), files.end(), natural );
	std::sort( subfolders.begin(), subfolders.end(), natural );
	for( size_t i = 0; goDeeper && files.empty() && i < subfolders.size(); ++i )
		files = ListIn( subfolders[ i ], false );
	return files;
}

static std::vector< std::wstring > ListSlides( const std::string& folder )
{
	return ListIn( Widen( folder ), true );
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
#else
static std::vector< std::wstring > ListSlides( const std::string& ) { return {}; }
static bool LoadImagePixels( const std::wstring&, std::vector< unsigned char >&, unsigned int&, unsigned int& ) { return false; }
#endif

static const char vertexShaderCode[] = R"(#version 410 core
layout( location = 0 ) in vec4 vPosition;
layout( location = 1 ) in vec2 vUV;
out vec2 uv;
void main()
{
	gl_Position = vPosition;
	uv = vUV;
}
)";

// Keeps the slide's aspect ratio inside the composition.
static const char fragmentShaderCode[] = R"(#version 410 core
uniform sampler2D Slide;
uniform vec2 Scale;
uniform vec4 Status; // alpha > 0: show an error colour
in vec2 uv;
out vec4 fragColor;
void main()
{
	if( Status.a > 0.0 )
	{
		fragColor = Status;
		return;
	}
	vec2 p = ( uv - 0.5 ) / Scale + 0.5;
	if( p.x < 0.0 || p.x > 1.0 || p.y < 0.0 || p.y > 1.0 )
		fragColor = vec4( 0.0 );
	else
		fragColor = texture( Slide, vec2( p.x, 1.0 - p.y ) );
}
)";

class PptSlides : public CFFGLPlugin
{
public:
	PptSlides()
	{
		SetMinInputs( 0 );
		SetMaxInputs( 0 );
		SetParamInfo( PT_FOLDER, "Folder", FF_TYPE_TEXT, folder.c_str() );
		SetParamInfof( PT_NEXT, "Next", FF_TYPE_EVENT );
		SetParamInfof( PT_PREV, "Previous", FF_TYPE_EVENT );
		SetParamInfof( PT_FIRST, "First", FF_TYPE_EVENT );
		SetParamInfof( PT_RELOAD, "Reload", FF_TYPE_EVENT );
	}

	FFResult InitGL( const FFGLViewportStruct* vp ) override
	{
		if( !shader.Compile( vertexShaderCode, fragmentShaderCode ) || !quad.Initialise() )
		{
			DeInitGL();
			return FF_FAIL;
		}
		glGenTextures( 1, &texture );
		glBindTexture( GL_TEXTURE_2D, texture );
		glTexParameteri( GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR );
		glTexParameteri( GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR );
		glTexParameteri( GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE );
		glTexParameteri( GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE );
		glBindTexture( GL_TEXTURE_2D, 0 );
		reload = true;
		return CFFGLPlugin::InitGL( vp );
	}

	FFResult ProcessOpenGL( ProcessOpenGLStruct* ) override
	{
		if( reload )
		{
			files = ListSlides( folder );
			reload = false;
			shown  = -1;
			width  = height = 0;
		}
		if( files.empty() )
			return ShowStatus( 0.8f, 0.0f, 0.0f ); // red: no images found
		index = (std::max)( 0, (std::min)( index, int( files.size() ) - 1 ) );
		if( index != shown )
			Upload();
		if( width == 0 )
			return ShowStatus( 0.9f, 0.7f, 0.0f ); // yellow: image could not be opened

		GLint view[ 4 ];
		glGetIntegerv( GL_VIEWPORT, view );
		float ratio = ( float( width ) / height ) / ( float( view[ 2 ] ) / view[ 3 ] );

		ScopedShaderBinding shaderBinding( shader.GetGLID() );
		glActiveTexture( GL_TEXTURE0 );
		glBindTexture( GL_TEXTURE_2D, texture );
		glUniform1i( shader.FindUniform( "Slide" ), 0 );
		glUniform4f( shader.FindUniform( "Status" ), 0.0f, 0.0f, 0.0f, 0.0f );
		glUniform2f( shader.FindUniform( "Scale" ), ratio < 1.0f ? ratio : 1.0f, ratio > 1.0f ? 1.0f / ratio : 1.0f );
		quad.Draw();
		glBindTexture( GL_TEXTURE_2D, 0 );
		return FF_SUCCESS;
	}

	FFResult DeInitGL() override
	{
		shader.FreeGLResources();
		quad.Release();
		if( texture ) glDeleteTextures( 1, &texture );
		texture = 0;
		return FF_SUCCESS;
	}

	FFResult SetFloatParameter( unsigned int param, float value ) override
	{
		if( param >= PT_COUNT || param == PT_FOLDER )
			return FF_FAIL;
		bool pressed = value > 0.5f && !down[ param ];
		down[ param ] = value > 0.5f;
		if( !pressed )
			return FF_SUCCESS;
		if( param == PT_NEXT && index + 1 < int( files.size() ) ) ++index;
		if( param == PT_PREV && index > 0 ) --index;
		if( param == PT_FIRST ) index = 0;
		if( param == PT_RELOAD ) reload = true;
		return FF_SUCCESS;
	}

	float GetFloatParameter( unsigned int param ) override
	{
		return param < PT_COUNT && down[ param ] ? 1.0f : 0.0f;
	}

	FFResult SetTextParameter( unsigned int param, const char* value ) override
	{
		if( param != PT_FOLDER )
			return FF_FAIL;
		std::string next = value ? value : "";
		// "Copy as path" in Explorer adds quotes.
		next.erase( std::remove( next.begin(), next.end(), '"' ), next.end() );
		while( !next.empty() && ( next.back() == '\\' || next.back() == ' ' ) )
			next.pop_back();
		if( !next.empty() && next != folder )
		{
			folder = next;
			index  = 0;
			reload = true;
		}
		return FF_SUCCESS;
	}

	char* GetTextParameter( unsigned int param ) override
	{
		return param == PT_FOLDER ? const_cast< char* >( folder.c_str() ) : nullptr;
	}

private:
	FFResult ShowStatus( float r, float g, float b )
	{
		ScopedShaderBinding shaderBinding( shader.GetGLID() );
		glUniform4f( shader.FindUniform( "Status" ), r, g, b, 1.0f );
		quad.Draw();
		return FF_SUCCESS;
	}

	void Upload()
	{
		std::vector< unsigned char > px;
		unsigned int w = 0, h = 0;
		shown = index;
		if( !LoadImagePixels( files[ index ], px, w, h ) )
		{
			width = height = 0;
			return;
		}
		glBindTexture( GL_TEXTURE_2D, texture );
		glTexImage2D( GL_TEXTURE_2D, 0, GL_RGBA8, w, h, 0, GL_BGRA, GL_UNSIGNED_BYTE, px.data() );
		glBindTexture( GL_TEXTURE_2D, 0 );
		width  = w;
		height = h;
	}

	FFGLShader shader;
	FFGLScreenQuad quad;
	GLuint texture = 0;
	std::string folder = "C:\\Slides";
	std::vector< std::wstring > files;
	int index = 0, shown = -1;
	unsigned int width = 0, height = 0;
	bool reload = true;
	bool down[ PT_COUNT ] = {};
};

static CFFGLPluginInfo PluginInfo(
	PluginFactory< PptSlides >,
	"PPTS",          // unique ID
	"PPT Slides",    // name shown in Sources
	2, 1,            // API version
	1, 0,            // plugin version
	FF_SOURCE,
	"PowerPoint slides exported as PNG",
	"PPT Slides" );
