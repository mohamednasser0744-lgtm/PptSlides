// PPT Slides: FFGL source plugin for Resolume Arena (Windows x64).
// Load a PDF or PowerPoint file, then step through it with Next / Previous / First.
#include "convert.h" // full Windows headers must come before the SDK
#include <FFGLSDK.h>
#include <atomic>
#include <thread>
using namespace ffglex;

enum : unsigned int { PT_FILE, PT_NEXT, PT_PREV, PT_FIRST, PT_RELOAD, PT_COUNT };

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
		SetFileParamInfo( PT_FILE, "File", { "pdf", "pptx", "ppt", "ppsx" }, "" );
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
		shown = -1;
		width = height = 0;
		return CFFGLPlugin::InitGL( vp );
	}

	FFResult ProcessOpenGL( ProcessOpenGLStruct* ) override
	{
		PollConversion();
		if( path.empty() )
			return FF_SUCCESS;
		if( files.empty() )
		{
			if( worker.joinable() || pending )
				return ShowStatus( 0.0f, 0.2f, 0.8f ); // blue: converting
			return ShowStatus( 0.8f, 0.0f, 0.0f );     // red: conversion failed
		}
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
		if( param >= PT_COUNT || param == PT_FILE )
			return FF_FAIL;
		bool pressed = value > 0.5f && !down[ param ];
		down[ param ] = value > 0.5f;
		if( !pressed )
			return FF_SUCCESS;
		if( param == PT_NEXT && index + 1 < int( files.size() ) ) ++index;
		if( param == PT_PREV && index > 0 ) --index;
		if( param == PT_FIRST ) index = 0;
		if( param == PT_RELOAD && !path.empty() ) pending = force = true;
		return FF_SUCCESS;
	}

	float GetFloatParameter( unsigned int param ) override
	{
		return param < PT_COUNT && down[ param ] ? 1.0f : 0.0f;
	}

	FFResult SetTextParameter( unsigned int param, const char* value ) override
	{
		if( param != PT_FILE )
			return FF_FAIL;
		std::string next = value ? value : "";
		if( !next.empty() && next != path )
		{
			path    = next;
			index   = 0;
			pending = true;
			files.clear();
		}
		return FF_SUCCESS;
	}

	char* GetTextParameter( unsigned int param ) override
	{
		return param == PT_FILE ? const_cast< char* >( path.c_str() ) : nullptr;
	}

	~PptSlides()
	{
		if( worker.joinable() )
			worker.join();
	}

private:
	// Conversion runs on a worker thread so Arena never freezes.
	void PollConversion()
	{
		if( worker.joinable() && finished )
		{
			worker.join();
			if( !pending ) // otherwise another file was picked meanwhile
			{
				files = result;
				shown = -1;
				width = height = 0;
			}
		}
		if( pending && !worker.joinable() )
		{
			std::string file = path;
			bool again       = force;
			pending = force = false;
			finished         = false;
			worker           = std::thread( [ this, file, again ] {
				result   = ConvertFile( file, again );
				finished = true;
			} );
		}
	}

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
	std::string path;
	std::thread worker;
	std::atomic< bool > finished{ false };
	std::vector< std::wstring > result;
	bool pending = false, force = false;
	std::vector< std::wstring > files;
	int index = 0, shown = -1;
	unsigned int width = 0, height = 0;
	bool down[ PT_COUNT ] = {};
};

static CFFGLPluginInfo PluginInfo(
	PluginFactory< PptSlides >,
	"PPTS",          // unique ID
	"PPT Slides",    // name shown in Sources
	2, 1,            // API version
	1, 0,            // plugin version
	FF_SOURCE,
	"Shows a PDF or PowerPoint file",
	"PPT Slides" );
